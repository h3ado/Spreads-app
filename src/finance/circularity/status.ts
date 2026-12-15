/**
 * The live circularity state on the UI thread: re-read (./read.ts) after every calculation the
 * engine reports, and after edits that can change it (the breaker cell, names, the iteration
 * settings). Drives the file-bar chip (./current.ts) and the Circularity panel. When a loop
 * starts diverging or ends in an error it says so once, suggesting the breaker; it never
 * flips the breaker itself.
 *
 * Eager and small: no React, no panel.
 */
import type { FUniver, IDisposable, Injector, Univer } from '@univerjs/presets'
import { CommandType, ICommandService } from '@univerjs/presets'
import { setCircularityChip } from './current'
import { type CircularityState, circularityState } from './model'
import { DEFAULT_SETTINGS, readCircularity } from './read'

type Engine = { univer: Univer; univerAPI: FUniver }

/** Mutations after which the state is read again (the report of a calculation is one of them). */
const RELEVANT = /^(formula\.mutation\.set-formula-calculation-notification|sheet\.mutation\.set-range-values|formula\.mutation\.(set|remove)-defined-name|sheet\.mutation\.(set-workbook-calculation|insert-sheet|remove-sheet)|.*calculation-settings)/

export const DIVERGING_MESSAGE = 'Model is diverging — break the circularity? Open Circularity (the chip in the file bar, or Finance › Circularity) to set the circuit breaker to 0.'

export class CircularityStatus {
  private readonly listeners = new Set<() => void>()
  private readonly disposables: IDisposable[] = []
  private timer = 0
  private disposed = false
  /** Loops already warned about as diverging (by group ids), so the suggestion shows once per episode. */
  private warned = ''
  state: CircularityState = circularityState([], DEFAULT_SETTINGS, null)

  constructor(private readonly engine: Engine) {
    const api = engine.univerAPI
    const injector = engine.univer.__getInjector() as Injector
    this.disposables.push(
      injector.get(ICommandService).onCommandExecuted((command) => {
        if (command.type !== CommandType.MUTATION || !RELEVANT.test(command.id)) return
        this.schedule()
      }),
      api.getFormula().calculationEnd(() => this.schedule()),
      api.addEvent(api.Event.WorkbookCreated, () => {
        this.warned = ''
        this.schedule()
      }),
      api.addEvent(api.Event.WorkbookDisposed, () => this.schedule()),
      api.addEvent(api.Event.ActiveSheetChanged, () => this.schedule()),
    )
    this.schedule()
  }

  readonly subscribe = (listener: () => void): (() => void) => {
    this.listeners.add(listener)
    return () => this.listeners.delete(listener)
  }

  readonly getSnapshot = (): CircularityState => this.state

  schedule(delay = 40): void {
    if (this.disposed) return
    clearTimeout(this.timer)
    this.timer = window.setTimeout(() => this.refresh(), delay)
  }

  /** Reads the state now. */
  refresh(): CircularityState {
    if (this.disposed) return this.state
    clearTimeout(this.timer)
    let next: CircularityState
    try {
      next = readCircularity(this.engine.univer.__getInjector() as Injector, this.engine.univerAPI)
    } catch {
      next = circularityState([], DEFAULT_SETTINGS, null)
    }
    const changed = JSON.stringify(next) !== JSON.stringify(this.state)
    this.state = next
    setCircularityChip(next.none ? null : { text: next.chip, tone: next.tone, suggestBreak: next.suggestBreak && next.breaker?.value !== 0 })
    this.suggest(next)
    if (changed) for (const listener of [...this.listeners]) listener()
    return next
  }

  private suggest(state: CircularityState): void {
    const bad = state.suggestBreak && state.breaker?.value !== 0
      ? state.loops.filter((l) => l.status === 'diverging' || l.status === 'error').map((l) => l.id).join(';')
      : ''
    if (bad && bad !== this.warned) {
      this.engine.univerAPI.showMessage({ content: DIVERGING_MESSAGE, type: 'warning' as never, duration: 10_000 })
    }
    this.warned = bad
  }

  dispose(): void {
    this.disposed = true
    clearTimeout(this.timer)
    this.disposables.forEach((d) => d.dispose())
    this.listeners.clear()
    setCircularityChip(null)
  }
}
