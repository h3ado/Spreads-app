/**
 * The background integrity check behind the Finance tab's "Check Model" chip: after edits
 * (debounced, then in idle time) the integrity rules run in the formula worker over at
 * most 50,000 formula cells, and the chip shows the error and warning counts. The Model
 * Check panel shows the same result.
 *
 * Eager and small: the state, the timers and the edit listener. The check itself
 * (./check.ts, which reaches the worker) loads on the first run.
 */
import type { FUniver, IDisposable, Injector, Univer } from '@univerjs/presets'
import { CommandType, ICommandService } from '@univerjs/presets'
import type { IntegrityStore } from './store'
import type { IntegrityResult } from './types'

/** Quiet time after the last edit before the check runs. */
export const DEBOUNCE_MS = 1_200

export interface IntegrityStatusState {
  unitId: string | null
  running: boolean
  /** The last result (ignored findings included, marked by the caller); null before the first run. */
  result: IntegrityResult | null
  error: string | null
  /** Edits since the last run started. */
  stale: boolean
}

type Engine = { univer: Univer; univerAPI: FUniver }

/** Mutations that never change what the checks read (selection, view, our own settings). */
const QUIET = /^(sheet\.mutation\.(set-selections|set-worksheet-active|set-zoom-ratio|set-frozen|scroll|set-worksheet-row-auto-height|set-row-height|set-col-width|set-worksheet-col-width|set-worksheet-row-height|set-tab-color|set-gridlines)|finance\.mutation\.set-integrity-settings)/

export class IntegrityStatus {
  private readonly listeners = new Set<() => void>()
  private readonly disposables: IDisposable[] = []
  private timer = 0
  private idle = 0
  private runId = 0
  private dirty = true
  private editedSinceCalculation = false
  private disposed = false
  state: IntegrityStatusState = { unitId: null, running: false, result: null, error: null, stale: true }

  constructor(private readonly engine: Engine, private readonly store: IntegrityStore) {
    const api = engine.univerAPI
    const injector = engine.univer.__getInjector()
    this.disposables.push(
      injector.get(ICommandService).onCommandExecuted((command) => {
        if (command.type !== CommandType.MUTATION || QUIET.test(command.id)) return
        if (!/^(sheet\.mutation\.|formula\.mutation\.(set|remove)-defined-name|timeline\.mutation\.|sheets?\.mutation\.)/.test(command.id)) return
        this.dirty = true
        this.editedSinceCalculation = true
        if (!this.state.stale) this.setState({ stale: true })
        this.schedule()
      }),
      // Values settle when the recalculation an edit started ends: check (again) after that.
      api.getFormula().calculationEnd(() => {
        if (!this.editedSinceCalculation && !this.dirty) return
        this.editedSinceCalculation = false
        this.dirty = true
        this.schedule()
      }),
      api.addEvent(api.Event.WorkbookCreated, () => {
        this.dirty = true
        this.setState({ result: null, error: null, stale: true })
        this.schedule()
      }),
      api.addEvent(api.Event.WorkbookDisposed, () => this.setState({ result: null, unitId: null })),
      { dispose: store.subscribe(() => this.schedule(0)) },
    )
    this.schedule()
  }

  readonly subscribe = (listener: () => void): (() => void) => {
    this.listeners.add(listener)
    return () => this.listeners.delete(listener)
  }

  readonly getSnapshot = (): IntegrityStatusState => this.state

  /** The workbook's integrity settings (rules, severities, ignored cells). */
  settings(unitId: string) {
    return this.store.get(unitId)
  }

  private setState(change: Partial<IntegrityStatusState>): void {
    this.state = { ...this.state, ...change }
    for (const listener of [...this.listeners]) listener()
  }

  /** Runs after `delay` ms of quiet, in idle time. */
  schedule(delay = DEBOUNCE_MS): void {
    if (this.disposed) return
    clearTimeout(this.timer)
    cancelIdle(this.idle)
    this.timer = window.setTimeout(() => {
      this.idle = requestIdle(() => void this.run())
    }, delay)
  }

  /** Runs the check now (the panel's Check Again, tests). */
  async run(): Promise<IntegrityResult | null> {
    if (this.disposed) return null
    clearTimeout(this.timer)
    cancelIdle(this.idle)
    const unitId = this.engine.univerAPI.getActiveWorkbook()?.getId()
    if (!unitId) return null
    const run = ++this.runId
    this.dirty = false
    this.setState({ running: true, unitId, stale: false })
    try {
      const { checkIntegrity } = await import('./check')
      const result = await checkIntegrity(this.engine.univer.__getInjector() as Injector, this.engine.univerAPI, unitId, this.store.get(unitId))
      if (run !== this.runId || this.disposed) return result
      this.setState({ running: false, result, error: null })
      return result
    } catch (error) {
      if (run === this.runId) this.setState({ running: false, error: error instanceof Error ? error.message : String(error) })
      return null
    }
  }

  dispose(): void {
    this.disposed = true
    clearTimeout(this.timer)
    cancelIdle(this.idle)
    this.disposables.forEach((d) => d.dispose())
    this.listeners.clear()
  }
}

type IdleWindow = { requestIdleCallback?: (cb: () => void, options?: { timeout: number }) => number; cancelIdleCallback?: (id: number) => void }

function requestIdle(callback: () => void): number {
  const w = window as unknown as IdleWindow
  return w.requestIdleCallback ? w.requestIdleCallback(callback, { timeout: 2_000 }) : window.setTimeout(callback, 0)
}

function cancelIdle(id: number): void {
  if (!id) return
  const w = window as unknown as IdleWindow
  if (w.cancelIdleCallback) w.cancelIdleCallback(id)
  else clearTimeout(id)
}

let current: IntegrityStatus | null = null
export const integrityStatus = (): IntegrityStatus | null => current
export function setIntegrityStatus(status: IntegrityStatus | null): void {
  current = status
}

/** "2 errors · 3 warnings", "No problems", "Checking…". */
export function statusText(state: IntegrityStatusState): string {
  if (!state.result) return state.running ? 'Checking the model…' : 'Model not checked yet'
  const { error, warning } = state.result.counts
  if (!error && !warning) return 'No model problems found'
  return [error ? `${error} error${error === 1 ? '' : 's'}` : '', warning ? `${warning} warning${warning === 1 ? '' : 's'}` : ''].filter(Boolean).join(', ')
}
