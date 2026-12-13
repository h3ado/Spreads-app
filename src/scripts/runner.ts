/**
 * Runs one script in a fresh sandbox worker and carries out its workbook calls
 * (src/scripts/api.ts), in order, as ONE undo step: Univer's undo service merges
 * everything pushed while a group is open ('append' mode), as the AI assistant
 * does for an approved proposal (src/ai/tools/write.ts).
 *
 * A run ends when the script finishes, fails, is stopped, or times out; the
 * last two terminate the worker, so a script stuck in a loop cannot hold the
 * page. Changes made before a stop or timeout stay, as one undo step.
 */
import type { FUniver, Injector } from '@univerjs/presets'
import { IUndoRedoService } from '@univerjs/presets'
import type { ScriptHost } from './api'
import type { MainToWorker, ScriptError, WorkerToMain } from './protocol'

export interface WorkerLike {
  postMessage(message: MainToWorker): void
  addEventListener(type: 'message', listener: (event: MessageEvent<WorkerToMain>) => void): void
  addEventListener(type: 'error', listener: (event: ErrorEvent) => void): void
  terminate(): void
}

export type WorkerFactory = (options: { allowNetwork: boolean }) => WorkerLike

export interface RunOptions {
  unitId: string
  name: string
  source: string
  allowNetwork?: boolean
  /** Default 30 000 ms. */
  timeoutMs?: number
  onConsole?: (level: 'log' | 'info' | 'warn' | 'error', text: string) => void
}

export type RunOutcome =
  | { ok: true; result?: string; ms: number }
  | { ok: false; error: ScriptError; ms: number; stopped?: boolean; timedOut?: boolean }

export interface RunHandle {
  readonly done: Promise<RunOutcome>
  stop(): void
}

let groupCounter = 0

export class ScriptRunner {
  private current: RunHandle | null = null

  constructor(private readonly api: FUniver, private readonly createWorker: WorkerFactory, private readonly injector?: Injector) {}

  get running(): boolean {
    return this.current !== null
  }

  stop(): void {
    this.current?.stop()
  }

  run(options: RunOptions): RunHandle {
    if (this.current) {
      const done = Promise.resolve<RunOutcome>({ ok: false, error: { message: 'A script is already running. Stop it first.' }, ms: 0 })
      return { done, stop() {} }
    }
    const started = Date.now()
    const injector = this.injector ?? (this.api as unknown as { _injector: Injector })._injector
    const undo = injector.get(IUndoRedoService)
    let group: { dispose(): void } | null = null
    try {
      group = undo.beginUndoRedoGroup(options.unitId, `script-run-${++groupCounter}`, 'append')
    } catch {
      // Another feature is grouping changes right now: this run's changes are then separate steps.
      group = null
    }
    // The workbook API (and the AI tools it shares code with) is its own chunk, loaded by the first run.
    const hostReady: Promise<ScriptHost> = import('./api').then(({ ScriptHost }) => new ScriptHost(this.api, options.unitId))
    const worker = this.createWorker({ allowNetwork: options.allowNetwork === true })
    let finished = false
    let resolveDone!: (outcome: RunOutcome) => void
    const done = new Promise<RunOutcome>((resolve) => {
      resolveDone = resolve
    })
    // Calls are carried out one at a time, in the order the script made them.
    let queue: Promise<void> = hostReady.then(
      () => undefined,
      (error: unknown) => finish({ ok: false, error: { message: `The script API could not be loaded: ${error instanceof Error ? error.message : String(error)}` } }, true),
    )

    type Outcome = { ok: true; result?: string } | { ok: false; error: ScriptError; stopped?: boolean; timedOut?: boolean }
    const finish = (outcome: Outcome, terminate: boolean) => {
      if (finished) return
      finished = true
      clearTimeout(timer)
      if (terminate) worker.terminate()
      void queue.then(() => {
        group?.dispose()
        group = null
        if (!terminate) worker.terminate()
        this.current = null
        resolveDone({ ...outcome, ms: Date.now() - started } as RunOutcome)
      })
    }

    const timeoutMs = options.timeoutMs ?? 30_000
    const timer = setTimeout(() => finish({ ok: false, timedOut: true, error: { message: `The script was stopped after ${Math.round(timeoutMs / 1000)} s (the time limit for a run).` } }, true), timeoutMs)

    worker.addEventListener('message', (event: MessageEvent<WorkerToMain>) => {
      if (finished) return
      const message = event.data
      switch (message.type) {
        case 'bind':
          queue = queue.then(async () => (await hostReady).bind(message.token, message.spec))
          break
        case 'call':
          queue = queue.then(async () => {
            if (finished) return
            try {
              const value = await (await hostReady).call(message.op, message.target, message.args)
              if (!finished) worker.postMessage({ type: 'result', id: message.id, ok: true, value: value === undefined ? null : value })
            } catch (error) {
              if (!finished) worker.postMessage({ type: 'result', id: message.id, ok: false, error: error instanceof Error ? error.message : String(error) })
            }
          })
          break
        case 'console':
          options.onConsole?.(message.level, message.text)
          break
        case 'done':
          finish(message.ok ? { ok: true, result: message.result } : { ok: false, error: message.error }, false)
          break
        default:
          break
      }
    })
    worker.addEventListener('error', (event: ErrorEvent) => {
      event.preventDefault?.()
      finish({ ok: false, error: { message: `The script sandbox failed to start: ${event.message || 'unknown error'}` } }, true)
    })
    worker.postMessage({ type: 'run', runId: groupCounter, name: options.name, source: options.source, allowNetwork: options.allowNetwork === true })
    const handle: RunHandle = {
      done,
      stop: () => finish({ ok: false, stopped: true, error: { message: 'Stopped.' } }, true),
    }
    this.current = handle
    return handle
  }
}
