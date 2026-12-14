/**
 * Scripts of the open workbook on the UI thread: the list (stored in the
 * workbook), running them, custom functions, the macro recorder, button
 * actions, and the state the script editor panel shows.
 */
import { IDescriptionService } from '@univerjs/engine-formula'
import type { FUniver, IDisposable, Injector } from '@univerjs/presets'
import { IConfigService, IResourceManagerService, UniverInstanceType } from '@univerjs/presets'
import { describe, FunctionType } from '../functions/helpers'
import type { ObjectsController } from '../objects/controller'
import { onObjectsController } from '../objects/current'
import { DEFAULT_TIMEOUT_SECONDS, NEW_SCRIPT_SOURCE, newScriptId, type ScriptEntry, type ScriptsState, uniqueName, validScriptName } from './model'
import type { ScriptError, UdfInfo } from './protocol'
import { MacroRecorder } from './recorder'
import { type RunOutcome, ScriptRunner, type WorkerFactory } from './runner'
import { ScriptsStore } from './store'
import { ScriptTrust, scriptsFingerprint } from './trust'
import { authoredHere, describeProvenance, provenanceOf } from '../security/provenance'
import { hideNotice, showNotice } from '../security/notice'
import { parseCustomFunctions } from './udf-parse'
import { attachScriptFunctionWorker, defineScriptFunctions, setScriptFunctionCaller } from './udf-engine'
import { UdfHost } from './udf-host'
import type { VbaProject } from './vba/project'

export interface OutputLine {
  level: 'log' | 'info' | 'warn' | 'error' | 'system'
  text: string
  time: number
}

export interface FunctionsState {
  functions: UdfInfo[]
  errors: ScriptError[]
  clashes: string[]
}

const MAX_OUTPUT = 2000
const NOTICE = 'scripts'

export class ScriptsController {
  readonly store: ScriptsStore
  readonly runner: ScriptRunner
  readonly udfs: UdfHost
  readonly recorder: MacroRecorder
  /** What the user allowed each workbook's scripts to do this session (never saved). */
  readonly trust = new ScriptTrust((unitId) => authoredHere(unitId))
  output: OutputLine[] = []
  selectedId: string | null = null
  panelOpen = false
  /** Which script is running (by id), with when it started. */
  running: { id: string; name: string; started: number } | null = null
  lastOutcome: (RunOutcome & { script: string }) | null = null
  functionsState: FunctionsState = { functions: [], errors: [], clashes: [] }
  private version = 0
  private readonly listeners = new Set<() => void>()
  private readonly disposables: IDisposable[] = []
  private readonly actionDisposables: IDisposable[] = []
  private objects: ObjectsController | null = null
  private udfTimer: ReturnType<typeof setTimeout> | undefined
  private udfKey = ''
  private bridge: ReturnType<typeof attachScriptFunctionWorker> | null = null
  private readonly lastToast = new Map<string, number>()
  private vbaCache: { unitId: string; data: string; project: VbaProject | null; error: string | null } | null = null

  constructor(readonly univerAPI: FUniver, readonly injector: Injector, createWorker: WorkerFactory) {
    this.store = new ScriptsStore(injector)
    this.runner = new ScriptRunner(univerAPI, createWorker, injector)
    this.recorder = new MacroRecorder(injector)
    this.udfs = new UdfHost(createWorker, {
      onError: (name, message) => {
        this.print('error', `=${name}(): ${message}`)
        const now = Date.now()
        if (now - (this.lastToast.get(name) ?? 0) > 4000) {
          this.lastToast.set(name, now)
          univerAPI.showMessage({ content: `=${name}() returned #VALUE!: ${message}`, type: 'error' as never, duration: 6000 })
        }
      },
    })

    // Custom functions: the UI thread calls the sandbox directly; the formula worker through a port.
    setScriptFunctionCaller((name, args) => this.udfs.call(name, args))
    const worker = (injector.get(IConfigService).getConfig('rpc.main-thread.config') as { workerURL?: unknown } | undefined)?.workerURL
    if (typeof Worker !== 'undefined' && worker instanceof Worker) this.bridge = attachScriptFunctionWorker(worker, (name, args) => this.udfs.call(name, args))

    this.disposables.push(
      { dispose: this.store.subscribe((event) => this.onStoreEvent(event.unitId, event.type, event.remote)) },
      univerAPI.addEvent(univerAPI.Event.WorkbookCreated, () => {
        hideNotice(NOTICE)
        this.scheduleFunctions(0)
      }),
      { dispose: this.recorder.subscribe(() => this.bump()) },
      { dispose: onObjectsController((controller) => this.attachObjects(controller)) },
    )
  }

  dispose(): void {
    clearTimeout(this.udfTimer)
    this.runner.stop()
    this.recorder.dispose()
    this.udfs.dispose()
    this.bridge?.dispose()
    setScriptFunctionCaller(null)
    hideNotice(NOTICE)
    defineScriptFunctions(this.univerAPI, [])
    this.actionDisposables.forEach((d) => d.dispose())
    this.disposables.forEach((d) => d.dispose())
    this.store.dispose()
    this.listeners.clear()
  }

  // ------------------------------------------------------------------ change notification

  subscribe = (listener: () => void): (() => void) => {
    this.listeners.add(listener)
    return () => this.listeners.delete(listener)
  }

  getVersion = (): number => this.version

  bump(): void {
    this.version++
    for (const listener of [...this.listeners]) listener()
  }

  // ------------------------------------------------------------------ the list

  unitId(): string | null {
    return this.univerAPI.getActiveWorkbook()?.getId() ?? null
  }

  state(): ScriptsState {
    const unitId = this.unitId()
    return unitId ? this.store.get(unitId) : { version: 1, scripts: [] }
  }

  scripts(): ScriptEntry[] {
    return this.state().scripts
  }

  find(idOrName: string): ScriptEntry | undefined {
    const list = this.scripts()
    return list.find((s) => s.id === idOrName) ?? list.find((s) => s.name.toLowerCase() === idOrName.toLowerCase())
  }

  private change(update: (state: ScriptsState) => ScriptsState): boolean {
    const unitId = this.unitId()
    return unitId ? this.store.update(unitId, update) : false
  }

  create(name?: string, source = NEW_SCRIPT_SOURCE): ScriptEntry | null {
    const entry: ScriptEntry = { id: newScriptId(), name: uniqueName(name ?? 'Script1', this.scripts().map((s) => s.name)), language: 'javascript', source, modified: Date.now() }
    if (!this.change((state) => ({ ...state, scripts: [...state.scripts, entry] }))) return null
    this.select(entry.id)
    return entry
  }

  /** Returns an error message, or null when renamed. */
  rename(id: string, name: string): string | null {
    const problem = validScriptName(name)
    if (problem) return problem
    const trimmed = name.trim()
    if (this.scripts().some((s) => s.id !== id && s.name.toLowerCase() === trimmed.toLowerCase())) return `A script named "${trimmed}" already exists.`
    this.change((state) => ({ ...state, scripts: state.scripts.map((s) => (s.id === id ? { ...s, name: trimmed, modified: Date.now() } : s)) }))
    return null
  }

  remove(id: string): void {
    this.change((state) => ({ ...state, scripts: state.scripts.filter((s) => s.id !== id) }))
    if (this.selectedId === id) this.select(this.scripts()[0]?.id ?? null)
  }

  duplicate(id: string): ScriptEntry | null {
    const original = this.find(id)
    if (!original) return null
    return this.create(`${original.name}_copy`, original.source)
  }

  setSource(id: string, source: string): void {
    this.change((state) => ({ ...state, scripts: state.scripts.map((s) => (s.id === id && s.source !== source ? { ...s, source, modified: Date.now() } : s)) }))
  }

  // ------------------------------------------------------------------ permissions (this session only)

  /** Whether the active workbook's scripts may use the network (the user's choice this session, off by default). */
  networkAllowed(unitId = this.unitId()): boolean {
    return !!unitId && this.trust.networkAllowed(unitId, scriptsFingerprint(this.store.get(unitId)))
  }

  setAllowNetwork(allow: boolean): void {
    const unitId = this.unitId()
    if (!unitId) return
    this.trust.setNetwork(unitId, scriptsFingerprint(this.store.get(unitId)), allow)
    this.scheduleFunctions(0)
    this.bump()
  }

  /** Whether the workbook's custom functions and script buttons may run (started here, or enabled by the user). */
  scriptsEnabled(unitId = this.unitId()): boolean {
    return !!unitId && this.trust.scriptsEnabled(unitId, scriptsFingerprint(this.store.get(unitId)))
  }

  /** "Enable scripts": runs this workbook's custom functions from now on, for its current scripts. */
  enableScripts(unitId = this.unitId()): void {
    if (!unitId) return
    this.trust.enableScripts(unitId, scriptsFingerprint(this.store.get(unitId)))
    hideNotice(NOTICE)
    this.print('system', 'Scripts enabled for this workbook (until the app is closed or its scripts change).')
    void this.loadFunctions(true)
    this.bump()
  }

  /** The number of custom functions the workbook's scripts declare. */
  private countFunctions(state: ScriptsState): number {
    let count = 0
    for (const script of state.scripts) {
      if (script.language === 'javascript' && script.source.includes('@customfunction')) count += parseCustomFunctions(script.source, script.name).functions.length
    }
    return count
  }

  /** Asks (once per set of scripts) before a workbook not started here runs its scripts. */
  private askToEnable(unitId: string, force = false): void {
    if (unitId !== this.unitId() || typeof document === 'undefined') return
    const state = this.store.get(unitId)
    const fingerprint = scriptsFingerprint(state)
    if (this.trust.scriptsEnabled(unitId, fingerprint)) return
    if (!force && this.trust.wasDismissed(unitId, fingerprint)) return
    const count = this.countFunctions(state)
    if (!count && !force) return
    const what = count ? `scripts with ${count} custom function${count === 1 ? '' : 's'}` : 'scripts'
    showNotice({
      key: NOTICE,
      message: `This workbook (${describeProvenance(provenanceOf(unitId))}) contains ${what}. They stay off (formulas using them show #NAME?) until you enable them. Enable only if you trust where it came from.`,
      enableLabel: 'Enable scripts',
      onEnable: () => this.enableScripts(unitId),
      onLater: () => this.trust.dismiss(unitId, fingerprint),
    })
  }

  setTimeoutSeconds(seconds: number): void {
    const value = Math.round(seconds)
    this.change((state) => ({ ...state, timeoutSeconds: value > 0 && value !== DEFAULT_TIMEOUT_SECONDS ? Math.min(3600, value) : undefined }))
  }

  select(id: string | null): void {
    this.selectedId = id
    this.bump()
  }

  // ------------------------------------------------------------------ output

  print(level: OutputLine['level'], text: string): void {
    this.output.push({ level, text, time: Date.now() })
    if (this.output.length > MAX_OUTPUT) this.output.splice(0, this.output.length - MAX_OUTPUT)
    this.bump()
  }

  clearOutput(): void {
    this.output = []
    this.bump()
  }

  // ------------------------------------------------------------------ running

  async run(idOrName: string): Promise<RunOutcome> {
    const script = this.find(idOrName)
    const unitId = this.unitId()
    if (!script || !unitId) {
      const outcome: RunOutcome = { ok: false, error: { message: `There is no script named "${idOrName}".` }, ms: 0 }
      this.print('error', outcome.error.message)
      return outcome
    }
    if (script.language !== 'javascript') {
      const outcome: RunOutcome = { ok: false, error: { message: `${script.language} scripts cannot run yet.` }, ms: 0 }
      this.print('error', outcome.error.message)
      return outcome
    }
    const state = this.store.get(unitId)
    this.print('system', `▶ ${script.name}`)
    this.running = { id: script.id, name: script.name, started: Date.now() }
    this.bump()
    const handle = this.runner.run({
      unitId,
      name: script.name,
      source: script.source,
      allowNetwork: this.networkAllowed(unitId),
      timeoutMs: (state.timeoutSeconds ?? DEFAULT_TIMEOUT_SECONDS) * 1000,
      onConsole: (level, text) => this.print(level, text),
    })
    const outcome = await handle.done
    this.running = null
    this.lastOutcome = { ...outcome, script: script.name }
    if (outcome.ok) this.print('system', `✓ ${script.name} finished in ${outcome.ms} ms${outcome.result !== undefined ? ` → ${outcome.result}` : ''}`)
    else this.print('error', `✗ ${script.name}${outcome.error.line ? ` (line ${outcome.error.line}${outcome.error.column ? `:${outcome.error.column}` : ''})` : ''}: ${outcome.error.message}`)
    this.bump()
    return outcome
  }

  stop(): void {
    this.runner.stop()
  }

  // ------------------------------------------------------------------ recorder

  startRecording(relative: boolean): boolean {
    const ok = this.recorder.begin({ relative })
    if (ok) this.univerAPI.showMessage({ content: 'Recording a macro. Developer > Stop Recording when you are done.', type: 'info' as never, duration: 4000 })
    this.bump()
    return ok
  }

  stopRecording(): ScriptEntry | null {
    const name = uniqueName('Macro1', this.scripts().map((s) => s.name))
    const code = this.recorder.end(name)
    this.bump()
    if (code === null) return null
    const entry = this.create(name, code)
    if (entry) {
      this.openPanel()
      this.print('system', `Recorded ${entry.name}.`)
    }
    return entry
  }

  // ------------------------------------------------------------------ panel

  openPanel(): void {
    this.panelOpen = true
    if (!this.selectedId || !this.find(this.selectedId)) this.selectedId = this.scripts()[0]?.id ?? null
    this.bump()
  }

  closePanel(): void {
    this.panelOpen = false
    this.bump()
  }

  togglePanel(): void {
    if (this.panelOpen) this.closePanel()
    else this.openPanel()
  }

  // ------------------------------------------------------------------ VBA (read-only)

  /** The imported VBA project of the active workbook, parsed on first request. */
  async vba(): Promise<{ project: VbaProject | null; error: string | null }> {
    const unitId = this.unitId()
    const data = unitId ? this.vbaData(unitId) : null
    if (!unitId || !data) return { project: null, error: null }
    if (this.vbaCache?.unitId === unitId && this.vbaCache.data === data) return this.vbaCache
    const [{ readVbaProject }, { unbase64 }] = await Promise.all([import('./vba/project'), import('../io/xlsx/scripts')])
    try {
      this.vbaCache = { unitId, data, project: readVbaProject(unbase64(data)), error: null }
    } catch (error) {
      this.vbaCache = { unitId, data, project: null, error: error instanceof Error ? error.message : String(error) }
    }
    return this.vbaCache
  }

  /** The kept vbaProject.bin (base64) of a workbook, from the live extras resource. */
  private vbaData(unitId: string): string | null {
    try {
      const resources = this.injector.get(IResourceManagerService).getResourcesByType(unitId, UniverInstanceType.UNIVER_SHEET)
      const extras = resources.find((r) => r.name === 'SHEET_XLSX_EXTRAS_PLUGIN')?.data
      return extras ? (JSON.parse(extras) as { workbook?: { vbaProject?: string } }).workbook?.vbaProject ?? null : null
    } catch {
      return null
    }
  }

  // ------------------------------------------------------------------ store events, functions, buttons

  private onStoreEvent(unitId: string, type: 'changed' | 'loaded' | 'unloaded', remote = false): void {
    if (type !== 'unloaded') this.trust.observe(unitId, scriptsFingerprint(this.store.get(unitId)), type === 'changed' && !remote)
    if (unitId !== this.unitId() && type !== 'unloaded') return
    if (this.selectedId && !this.find(this.selectedId)) this.selectedId = this.scripts()[0]?.id ?? null
    this.syncActions()
    this.scheduleFunctions(type === 'changed' ? 400 : 0)
    this.bump()
  }

  private attachObjects(controller: ObjectsController | null): void {
    this.objects = controller
    this.syncActions()
  }

  /** Every script is a button action under its name (a form-control Button's macro). */
  private syncActions(): void {
    this.actionDisposables.forEach((d) => d.dispose())
    this.actionDisposables.length = 0
    const objects = this.objects
    if (!objects) return
    for (const script of this.scripts()) {
      const name = script.name
      this.actionDisposables.push(objects.registerAction(name, () => {
        // A button in a workbook the user did not start here waits for "Enable scripts", like Excel's macros.
        const unitId = this.unitId()
        if (unitId && !this.scriptsEnabled(unitId)) {
          this.askToEnable(unitId, true)
          this.univerAPI.showMessage({ content: `${name} did not run: this workbook's scripts are not enabled.`, type: 'warning' as never, duration: 5000 })
          return
        }
        if (this.runner.running) {
          this.univerAPI.showMessage({ content: `A script is already running; ${name} did not start.`, type: 'warning' as never, duration: 4000 })
          return
        }
        void this.run(name).then((outcome) => {
          if (!outcome.ok && !outcome.stopped) this.univerAPI.showMessage({ content: `${name}: ${outcome.error.message}`, type: 'error' as never, duration: 6000 })
        })
      }))
    }
  }

  private scheduleFunctions(delay: number): void {
    clearTimeout(this.udfTimer)
    this.udfTimer = setTimeout(() => void this.loadFunctions(), delay)
  }

  /** Loads the active workbook's @customfunction declarations into the sandbox and both engines. */
  async loadFunctions(force = false): Promise<FunctionsState> {
    const unitId = this.unitId()
    const state = unitId ? this.store.get(unitId) : null
    const declared = (state?.scripts ?? []).filter((s) => s.language === 'javascript' && s.source.includes('@customfunction')).map((s) => ({ name: s.name, source: s.source }))
    // Custom functions run by themselves on recalculation: only for workbooks started here or enabled by the user.
    const enabled = !!unitId && this.scriptsEnabled(unitId)
    const scripts = enabled ? declared : []
    const network = !!unitId && enabled && this.networkAllowed(unitId)
    if (unitId && !enabled && declared.length) this.askToEnable(unitId)
    const key = JSON.stringify([unitId, scripts, network])
    if (!force && key === this.udfKey) return this.functionsState
    this.udfKey = key
    const loaded = await this.udfs.load(scripts, network)
    if (key !== this.udfKey) return this.functionsState
    const descriptions = this.injector.get(IDescriptionService)
    const local = defineScriptFunctions(this.univerAPI, loaded.functions, (info) => descriptions.registerDescriptions([describeUdf(info)]))
    const remote = this.bridge ? await this.bridge.define(loaded.functions) : local
    this.functionsState = { functions: loaded.functions.filter((f) => !local.clashes.includes(f.name)), errors: loaded.errors, clashes: [...new Set([...local.clashes, ...remote.clashes])] }
    for (const error of loaded.errors) this.print('error', `${error.script ? `${error.script}: ` : ''}${error.message}${error.line ? ` (line ${error.line})` : ''}`)
    for (const clash of this.functionsState.clashes) this.print('warn', `=${clash}() is a built-in function name; the script's function was not registered. Pick another name with @customfunction NAME.`)
    if (scripts.length || loaded.functions.length) this.univerAPI.getFormula().executeCalculation()
    this.bump()
    return this.functionsState
  }
}

/** Autocomplete help for a script function, from its JSDoc. */
export function describeUdf(info: UdfInfo) {
  return describe(
    info.name,
    FunctionType.User,
    info.description || `Custom function from the script "${info.script}".`,
    info.params.map((p) => [p.name, p.description || p.type, p.type === 'number' ? '1' : p.type.includes('[]') ? 'A1:B2' : '"text"', p.type === 'any[]' ? 'optional repeat' : p.optional ? 'optional' : undefined] as [string, string, string, ('optional' | 'repeat' | 'optional repeat')?]),
    `${info.description || 'Custom function.'} Defined in the script "${info.script}" (JavaScript, runs in the script sandbox). Returns ${info.returns}.`,
  )
}
