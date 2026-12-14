/**
 * One plugin, running, as the main thread sees it: its own long-lived sandbox worker (the
 * script sandbox, created exactly like a script run's, with network only when the user
 * allowed it), its functions, and the uses of its commands and panels.
 *
 * - Every use of a command or panel is one "invocation": the plugin's workbook calls during
 *   it are carried out in order by the script API host (src/scripts/api.ts), gated by the
 *   plugin's permissions (src/plugins/permissions.ts), as ONE undo step labelled with the
 *   plugin's name. Calls at any other time are refused, so a plugin cannot change a workbook
 *   on its own.
 * - Limits: loading 10 s, an invocation 30 s, a function call 10 s. A plugin that runs past a
 *   limit, throws from its top level or a command or panel handler, or whose worker fails, is
 *   stopped (the worker terminated) and reported; the rest of the app carries on. A function
 *   that throws gives #VALUE!, as a script function does.
 */
import type { FUniver, Injector } from '@univerjs/presets'
import { IUndoRedoService } from '@univerjs/presets'
import type { ScriptHost } from '../scripts/api'
import type { MainToWorker, PluginInvokeKind, ScriptError, UdfInfo, UdfValue, WorkerToMain } from '../scripts/protocol'
import type { WorkerFactory, WorkerLike } from '../scripts/runner'
import { type PluginManifest, qualifiedFunctionName } from './manifest'
import { type PanelEvent, type PanelUi, validatePanelUi } from './panel-schema'
import { bindAccess, opAccess, refuseAccess } from './permissions'

export type StopKind = 'load' | 'error' | 'timeout' | 'crash'

export interface PluginRuntimeOptions {
  manifest: PluginManifest
  network: boolean
  createWorker: WorkerFactory
  api: FUniver
  injector?: Injector
  /** The workbook commands act on (the active one). */
  unitId(): string | null
  loadTimeoutMs?: number
  invokeTimeoutMs?: number
  callTimeoutMs?: number
  /** The plugin sent a (checked) panel description, or one that was refused. */
  onPanel?(panelId: string, result: { ok: true; ui: PanelUi } | { ok: false; error: string }): void
  onConsole?(level: 'log' | 'info' | 'warn' | 'error', text: string): void
  /** The plugin was stopped. */
  onStopped?(kind: StopKind, message: string): void
  /** A function call failed (#VALUE!). */
  onFunctionError?(name: string, message: string): void
}

export type PluginState = 'idle' | 'loading' | 'running' | 'stopped'

export interface LoadOutcome {
  ok: boolean
  functions: UdfInfo[]
  errors: ScriptError[]
  error?: string
}

export type InvokeOutcome = { ok: true } | { ok: false; error: string }

let groupCounter = 0

/** The functions a manifest declares, as the formula engine and the sandbox describe them. */
export function declaredFunctions(manifest: PluginManifest): UdfInfo[] {
  return manifest.contributes.functions.map((f) => ({
    name: qualifiedFunctionName(manifest, f.name),
    functionName: f.name,
    script: manifest.name,
    description: f.description,
    // No parameters declared: it takes any number of values.
    params: f.params.length
      ? f.params.map((p) => ({ name: p.name, description: p.description, optional: p.optional || p.repeat, type: p.repeat ? 'any[]' : 'any' }))
      : [{ name: 'values', description: 'Any values.', optional: true, type: 'any[]' }],
    returns: 'a value',
  }))
}

export class PluginRuntime {
  state: PluginState = 'idle'
  /** Why it stopped (shown in the manager). */
  error: string | null = null
  functions: UdfInfo[] = []
  readonly output: string[] = []
  private worker: WorkerLike | null = null
  private loadRequest = 0
  private loading: Promise<LoadOutcome> | null = null
  private loadResolve: ((outcome: LoadOutcome) => void) | null = null
  private callId = 0
  private readonly calls = new Map<number, { name: string; resolve(value: UdfValue): void; reject(error: Error): void; timer: ReturnType<typeof setTimeout> }>()
  private invokeId = 0
  /** The invocation in progress (one at a time). */
  private current: { id: number; host: Promise<ScriptHost | null>; resolve(outcome: InvokeOutcome): void; timer: ReturnType<typeof setTimeout>; group: { dispose(): void } | null; queue: Promise<void> } | null = null
  private invocations: Promise<unknown> = Promise.resolve()
  private loadTimer: ReturnType<typeof setTimeout> | undefined

  constructor(private readonly options: PluginRuntimeOptions) {}

  get manifest(): PluginManifest {
    return this.options.manifest
  }

  get network(): boolean {
    return this.options.network
  }

  /** Starts the worker and loads the plugin. */
  start(): Promise<LoadOutcome> {
    if (this.loading) return this.loading
    const manifest = this.options.manifest
    this.state = 'loading'
    this.error = null
    const worker = this.options.createWorker({ allowNetwork: this.options.network && manifest.permissions.includes('network') })
    this.worker = worker
    worker.addEventListener('message', (event: MessageEvent<WorkerToMain>) => {
      if (this.worker === worker) this.receive(event.data)
    })
    worker.addEventListener('error', (event: ErrorEvent) => {
      event.preventDefault?.()
      if (this.worker === worker) this.stop('crash', `Its sandbox failed: ${event.message || 'unknown error'}`)
    })
    const requestId = ++this.loadRequest
    this.loading = new Promise<LoadOutcome>((resolve) => {
      this.loadResolve = resolve
    })
    const timeoutMs = this.options.loadTimeoutMs ?? 10_000
    this.loadTimer = setTimeout(() => this.stop('timeout', `It took longer than ${Math.round(timeoutMs / 1000)} s to load.`), timeoutMs)
    const message: MainToWorker = {
      type: 'plugin-load',
      requestId,
      allowNetwork: this.options.network && manifest.permissions.includes('network'),
      plugin: {
        id: manifest.id,
        name: manifest.name,
        version: manifest.version,
        permissions: [...manifest.permissions],
        source: manifest.source,
        functions: declaredFunctions(manifest),
        commands: manifest.contributes.commands.map((c) => c.id),
        panels: manifest.contributes.panels.map((p) => p.id),
      },
    }
    worker.postMessage(message)
    return this.loading
  }

  private finishLoad(outcome: LoadOutcome): void {
    clearTimeout(this.loadTimer)
    const resolve = this.loadResolve
    this.loadResolve = null
    resolve?.(outcome)
  }

  private receive(message: WorkerToMain): void {
    switch (message.type) {
      case 'plugin-loaded': {
        if (message.requestId !== this.loadRequest || this.state !== 'loading') return
        if (message.failed) {
          const where = message.failed.line ? ` (line ${message.failed.line})` : ''
          this.stop('load', `It failed to load${where}: ${message.failed.message}`)
          return
        }
        this.state = 'running'
        this.functions = message.functions
        for (const error of message.errors) this.print('warn', error.message)
        this.finishLoad({ ok: true, functions: message.functions, errors: message.errors })
        return
      }
      case 'udf-result': {
        const entry = this.calls.get(message.callId)
        if (!entry) return
        this.calls.delete(message.callId)
        clearTimeout(entry.timer)
        if (message.ok) entry.resolve(message.value)
        else {
          this.options.onFunctionError?.(entry.name, message.error)
          entry.reject(new Error(message.error))
        }
        return
      }
      case 'bind': {
        const current = this.current
        if (!current) return
        const refused = refuseAccess(bindAccess(message.spec), this.manifest.permissions, this.manifest.name)
        // A refused handle is never bound: any call on it then fails as an unknown range.
        if (refused) return
        current.queue = current.queue.then(async () => (await current.host)?.bind(message.token, message.spec))
        return
      }
      case 'call': {
        const worker = this.worker
        const current = this.current
        const reply = (ok: boolean, value: unknown) => {
          if (this.worker !== worker || !worker) return
          worker.postMessage(ok ? { type: 'result', id: message.id, ok: true, value: value === undefined ? null : value } : { type: 'result', id: message.id, ok: false, error: String(value) })
        }
        if (!current) {
          reply(false, `The plugin "${this.manifest.name}" can only use the workbook while one of its commands or panels is in use.`)
          return
        }
        const refused = refuseAccess(opAccess(message.op), this.manifest.permissions, this.manifest.name)
        current.queue = current.queue.then(async () => {
          if (this.current !== current) return reply(false, 'The command has finished.')
          if (refused) return reply(false, refused)
          try {
            const host = await current.host
            if (!host) return reply(false, 'The script API could not be loaded.')
            reply(true, await host.call(message.op, message.target, message.args))
          } catch (error) {
            reply(false, error instanceof Error ? error.message : String(error))
          }
        })
        return
      }
      case 'plugin-panel': {
        if (!this.current || !this.manifest.permissions.includes('ui') || !this.manifest.contributes.panels.some((p) => p.id === message.panelId)) return
        this.options.onPanel?.(message.panelId, validatePanelUi(message.ui))
        return
      }
      case 'plugin-done': {
        const current = this.current
        if (!current || current.id !== message.invokeId) return
        void current.queue.then(() => {
          if (this.current !== current) return
          if (message.ok) this.endInvocation({ ok: true })
          else {
            const where = message.error.line ? ` (line ${message.error.line})` : ''
            this.stop('error', `It failed${where}: ${message.error.message}`)
          }
        })
        return
      }
      case 'console':
        this.print(message.level, message.text)
        return
      default:
        return
    }
  }

  private print(level: string, text: string): void {
    this.output.push(`${level}: ${text}`.slice(0, 2000))
    if (this.output.length > 200) this.output.splice(0, this.output.length - 200)
    this.options.onConsole?.(level as never, text)
  }

  /** Calls one of its functions (`name` is the spreadsheet name, PREFIX.NAME). */
  async callFunction(name: string, args: UdfValue[]): Promise<UdfValue> {
    if (this.state === 'loading') await this.loading
    const worker = this.worker
    if (this.state !== 'running' || !worker) throw new Error(`The plugin "${this.manifest.name}" is stopped${this.error ? `: ${this.error}` : ''}.`)
    const timeoutMs = this.options.callTimeoutMs ?? 10_000
    return new Promise<UdfValue>((resolve, reject) => {
      const callId = ++this.callId
      const timer = setTimeout(() => {
        this.calls.delete(callId)
        const message = `${name} took longer than ${Math.round(timeoutMs / 1000)} s.`
        reject(new Error(message))
        this.stop('timeout', message)
      }, timeoutMs)
      this.calls.set(callId, { name, resolve, reject, timer })
      worker.postMessage({ type: 'udf-call', callId, name, args } satisfies MainToWorker)
    })
  }

  /** Runs a command or a panel's open/event handler. Uses queue: one at a time. */
  invoke(kind: PluginInvokeKind, target: string, event?: PanelEvent): Promise<InvokeOutcome> {
    const next = this.invocations.then(() => this.invokeNow(kind, target, event))
    this.invocations = next.catch(() => undefined)
    return next
  }

  private async invokeNow(kind: PluginInvokeKind, target: string, event?: PanelEvent): Promise<InvokeOutcome> {
    if (this.state === 'loading') await this.loading
    const worker = this.worker
    if (this.state !== 'running' || !worker) return { ok: false, error: `The plugin "${this.manifest.name}" is stopped${this.error ? `: ${this.error}` : ''}.` }
    const unitId = this.options.unitId()
    const touchesWorkbook = this.manifest.permissions.includes('read-workbook') || this.manifest.permissions.includes('write-workbook')
    const host: Promise<ScriptHost | null> = unitId && touchesWorkbook
      ? import('../scripts/api').then(({ ScriptHost }) => new ScriptHost(this.options.api, unitId), () => null)
      : Promise.resolve(null)
    let group: { dispose(): void } | null = null
    if (unitId && this.manifest.permissions.includes('write-workbook')) {
      try {
        const injector = this.options.injector ?? (this.options.api as unknown as { _injector: Injector })._injector
        // The plugin's changes in this use are one undo step, labelled with its name.
        group = injector.get(IUndoRedoService).beginUndoRedoGroup(unitId, `plugin:${this.manifest.name}#${++groupCounter}`, 'append')
      } catch {
        group = null
      }
    }
    const id = ++this.invokeId
    const timeoutMs = this.options.invokeTimeoutMs ?? 30_000
    return new Promise<InvokeOutcome>((resolve) => {
      const timer = setTimeout(() => this.stop('timeout', `It ran longer than ${Math.round(timeoutMs / 1000)} s (the time limit) and was stopped.`), timeoutMs)
      this.current = { id, host, resolve, timer, group, queue: Promise.resolve() }
      worker.postMessage({ type: 'plugin-invoke', invokeId: id, kind, target, ...(event ? { event } : {}) } satisfies MainToWorker)
    })
  }

  private endInvocation(outcome: InvokeOutcome): void {
    const current = this.current
    if (!current) return
    this.current = null
    clearTimeout(current.timer)
    current.group?.dispose()
    current.resolve(outcome)
  }

  /** Stops the plugin: terminates its worker; pending calls fail. Reported through `onStopped` unless `kind` is null (a deliberate stop). */
  stop(kind: StopKind | null = null, message = 'Stopped.'): void {
    if (this.state === 'stopped' && !this.worker) return
    const wasLoading = this.state === 'loading'
    this.worker?.terminate()
    this.worker = null
    this.state = 'stopped'
    this.error = kind ? message : null
    for (const [id, entry] of this.calls) {
      clearTimeout(entry.timer)
      entry.reject(new Error(`The plugin "${this.manifest.name}" was stopped.`))
      this.calls.delete(id)
    }
    // Changes made before a stop stay, as one undo step (like a stopped script).
    this.endInvocation({ ok: false, error: message })
    if (wasLoading || this.loadResolve) this.finishLoad({ ok: false, functions: [], errors: [], error: message })
    this.loading = null
    if (kind) this.options.onStopped?.(kind, message)
  }
}
