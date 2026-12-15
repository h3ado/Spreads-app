/**
 * Calculation options on the UI thread: Automatic/Manual with Calculate Now and
 * Calculate Sheet, the "Calculate" note while results are stale, iterative
 * calculation settings, and circular references (warning, list, jump).
 *
 * Iteration and the detection of circular references are the engine's own
 * (workbook calculation settings; the list it reports after each run). This
 * file only stores the mode, drives the gate and shows what the engine says.
 */
import type { IDisposable } from '@univerjs/presets'
import { ICommandService } from '@univerjs/presets'
import { FormulaDataModel } from '@univerjs/engine-formula'
import type { BehaviorSubject } from 'rxjs'
import type { DialogHost } from '../dialogs'
import type { GraphCell } from '../graph'
import { cellLabel, type Engine, goTo, injectorOf, notify } from '../sheet'
import { type AuditStore, type CalculationMode, SET_OPTIONS_MUTATION } from '../store'
import { CalculationGate } from './gate'

export interface IterationSettings {
  iterativeCalculation: boolean
  maxIterations: number
  maxChange: number
}

export const CIRCULAR_WARNING = 'There are one or more circular references where a formula refers to its own cell either directly or indirectly. '
  + 'This might cause them to calculate incorrectly. Try removing or changing these references, or moving the formulas to different cells.'

export class CalcController {
  private readonly disposables: IDisposable[] = []
  private readonly gate: CalculationGate | null
  private readonly status = document.createElement('div')
  private readonly listeners = new Set<() => void>()
  /** Loops already warned about, so the warning shows once per appearance, as in Excel. */
  private warned = false
  private circularText = ''

  constructor(private readonly engine: Engine, private readonly store: AuditStore, private readonly dialogs: DialogHost, private readonly flag: BehaviorSubject<boolean>) {
    const api = engine.univerAPI
    let gate: CalculationGate | null = null
    try {
      gate = new CalculationGate(injectorOf(engine), () => this.mode() === 'manual', () => this.render())
    } catch (error) {
      // Without the gate everything still calculates automatically; say so rather than fail the other tools.
      console.warn('[audit] Manual calculation is unavailable:', error)
    }
    this.gate = gate
    this.status.className = 'au-status'
    this.status.setAttribute('role', 'status')
    this.status.addEventListener('click', (event) => {
      const action = (event.target as HTMLElement).closest('button')?.dataset.action
      if (action === 'calculate') this.calculateNow()
      else if (action === 'circular') this.openCircular()
    })
    // Clicking a note must not take the keyboard focus away from the grid for good.
    this.status.addEventListener('mousedown', (event) => event.preventDefault())
    this.disposables.push(
      { dispose: store.subscribe((event) => {
        if (event.type === 'options' || event.type === 'loaded') {
          this.gate?.modeChanged()
          this.render()
        }
      }) },
      // A workbook saved in manual mode still calculates once when opened: spilled results are not stored in the file.
      api.addEvent(api.Event.WorkbookCreated, () => {
        this.gate?.permitNext()
        this.warned = false
        this.render()
      }),
      api.addEvent(api.Event.WorkbookDisposed, () => {
        this.warned = false
        this.render()
      }),
      api.getFormula().calculationEnd(() => this.afterCalculation()),
    )
    this.render()
  }

  dispose(): void {
    this.gate?.dispose()
    this.disposables.forEach((d) => d.dispose())
    this.disposables.length = 0
    this.status.remove()
    this.listeners.clear()
  }

  private unitId(): string | null {
    return this.engine.univerAPI.getActiveWorkbook()?.getId() ?? null
  }

  mode(): CalculationMode {
    const unitId = this.unitId()
    return unitId ? this.store.get(unitId).calculation : 'auto'
  }

  /** Changes the mode of the workbook. Saved with it, so it counts as an edit. */
  setMode(mode: CalculationMode): void {
    const unitId = this.unitId()
    if (!unitId || this.mode() === mode) return
    if (mode === 'manual' && !this.gate) {
      notify(this.engine, 'Manual calculation is not available with this version of the formula engine.', 'error')
      return
    }
    injectorOf(this.engine).get(ICommandService).syncExecuteCommand(SET_OPTIONS_MUTATION, { unitId, calculation: mode })
  }

  isStale(): boolean {
    return this.gate?.isStale() ?? false
  }

  calculateNow(): void {
    if (this.gate) this.gate.calculateNow()
    else this.engine.univerAPI.getFormula().executeCalculation()
  }

  calculateSheet(): void {
    const fWorkbook = this.engine.univerAPI.getActiveWorkbook()
    const fSheet = fWorkbook?.getActiveSheet()
    if (!fWorkbook || !fSheet) return
    if (this.gate) this.gate.calculateSheet(fWorkbook.getId(), fSheet.getSheetId())
    else this.engine.univerAPI.getFormula().executeCalculation()
  }

  // ------------------------------------------------------ iteration, circular

  iteration(): IterationSettings {
    const settings = this.engine.univerAPI.getActiveWorkbook()?.getWorkbook().getCalculationSettings()
    return { iterativeCalculation: settings?.iterativeCalculation ?? false, maxIterations: settings?.maxIterations ?? 100, maxChange: settings?.maxChange ?? 0.001 }
  }

  /** Stores the settings in the workbook (Univer's own, undoable command); the engine recalculates with them. */
  setIteration(settings: IterationSettings): boolean {
    const fWorkbook = this.engine.univerAPI.getActiveWorkbook() as unknown as { setCalculationSettings?: (settings: IterationSettings) => boolean } | null
    if (!fWorkbook?.setCalculationSettings) return false
    const ok = fWorkbook.setCalculationSettings(settings)
    this.warned = false
    return ok
  }

  /** Cells in circular references, as the engine reported them after the last calculation. */
  circular(): Array<GraphCell & { groupId: string; iterations: number; converged?: boolean }> {
    const unitId = this.unitId()
    if (!unitId) return []
    // Loops cut by a circuit breaker (src/finance/circularity/hook.ts) calculated without iterating: not circular.
    return injectorOf(this.engine).get(FormulaDataModel).getCircularReferences(unitId)
      .filter((cell) => !(cell as { broken?: boolean }).broken)
      .map(({ sheetId, row, column, groupId, iterations, converged }) => ({ sheetId, row, column, groupId, iterations, converged }))
  }

  private afterCalculation(): void {
    const cells = this.circular()
    const iterating = this.iteration().iterativeCalculation
    if (!cells.length || iterating) {
      // Gone (or allowed): the next loop the user creates warns again.
      this.warned = false
    } else if (!this.warned) {
      this.warned = true
      // Longer than an ordinary note: this is the one warning the user gets for the loop.
      this.engine.univerAPI.showMessage({ content: CIRCULAR_WARNING, type: 'warning' as never, duration: 10_000 })
    }
    this.render()
    for (const listener of [...this.listeners]) listener()
  }

  openCircular(): void {
    if (!this.circular().length) {
      notify(this.engine, 'There are no circular references in this workbook.', 'info')
      return
    }
    this.dialogs.open('circular')
  }

  openOptions(): void {
    this.dialogs.open('calc-options')
  }

  goTo(cell: GraphCell): void {
    goTo(this.engine, cell)
  }

  label(cell: GraphCell): string {
    return cellLabel(this.engine, cell, undefined, false)
  }

  readonly subscribe = (listener: () => void): (() => void) => {
    this.listeners.add(listener)
    return () => this.listeners.delete(listener)
  }

  // --------------------------------------------------------------- the notes

  /** "Calculate" and "Circular References: B2", at the foot of the grid like Excel's status bar. */
  private render(): void {
    const fWorkbook = this.engine.univerAPI.getActiveWorkbook()
    const manual = this.mode() === 'manual'
    this.flag.next(manual)
    const canvas = fWorkbook ? document.getElementById(`univer-sheet-main-canvas_${fWorkbook.getId()}`) : null
    const host = canvas?.parentElement?.parentElement
    const circular = fWorkbook && !this.iteration().iterativeCalculation ? this.circular() : []
    const stale = manual && this.isStale()
    const here = fWorkbook?.getActiveSheet()?.getSheetId()
    const first = circular.find((cell) => cell.sheetId === here) ?? circular[0]
    const circularText = first ? `Circular References: ${cellLabel(this.engine, first, here)}` : ''
    if (!host || (!stale && !circularText)) {
      this.status.remove()
      this.circularText = ''
      return
    }
    if (this.status.parentElement !== host) host.appendChild(this.status)
    this.circularText = circularText
    this.status.innerHTML = (stale ? '<button type="button" data-action="calculate" title="Results are out of date. Click or press F9 to calculate.">Calculate</button>' : '')
      + (circularText ? `<button type="button" data-action="circular" title="Show the cells in the loop">${circularText.replace(/[&<>]/g, (ch) => `&#${ch.charCodeAt(0)};`)}</button>` : '')
  }

  /** What the notes currently say, for tests and the console. */
  statusText(): { calculate: boolean; circular: string } {
    return { calculate: this.mode() === 'manual' && this.isStale() && this.status.isConnected, circular: this.status.isConnected ? this.circularText : '' }
  }
}
