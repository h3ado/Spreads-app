/**
 * The circularity tools, loaded on first use: the Circularity side panel, the Interest on
 * Average Balance dialog, and their actions (add a breaker through the integrity rule's quick
 * fix, flip the breaker, switch iteration). Every change is one undo step.
 */
import type { FUniver, IDisposable, Injector, Univer } from '@univerjs/presets'
import { createRoot, type Root } from 'react-dom/client'
import { cellLabel, focusGrid, goTo, notify } from '../../audit/sheet'
import { applyIntegrityFix } from '../../finance/integrity/apply'
import { emptyIntegritySettings } from '../../finance/integrity/types'
import { applyInterestPlan, type ApplyInterestOptions, type ApplyInterestResult } from './apply'
import { findBreaker, mergeBreakerFixes, setBreaker } from './breaker'
import { readsBreaker } from './hook'
import type { InterestPlan } from './interest'
import type { CircularityStatus } from './status'
import { CircularityPanel } from './ui/CircularityPanel'
import { InterestDialog } from './ui/InterestDialog'
import './ui/circularity.css'

export const CIRCULARITY_COMPONENT = 'finance-circularity-panel'
const SIDEBAR_ID = 'finance-circularity'

type Engine = { univer: Univer; univerAPI: FUniver }

export interface CellRef { sheetId: string; row: number; column: number }

export class CircularityController {
  private readonly disposables: IDisposable[] = []
  private sidebar: IDisposable | null = null
  private dialogRoot: Root | null = null
  private dialogElement: HTMLElement | null = null
  private dialogOpen = false
  private dialogSession = 0
  private returnFocus: HTMLElement | null = null
  private readonly listeners = new Set<() => void>()
  private version = 0
  busy = false
  message: { kind: 'info' | 'error'; text: string } | null = null

  constructor(readonly engine: Engine, readonly status: CircularityStatus) {
    const api = engine.univerAPI
    this.disposables.push(
      api.registerComponent(CIRCULARITY_COMPONENT, () => <CircularityPanel controller={this} />),
      api.addEvent(api.Event.WorkbookDisposed, () => this.close()),
    )
  }

  get injector(): Injector {
    return this.engine.univer.__getInjector() as Injector
  }

  readonly subscribe = (listener: () => void): (() => void) => {
    this.listeners.add(listener)
    return () => this.listeners.delete(listener)
  }

  readonly getVersion = (): number => this.version

  private emit(): void {
    this.version++
    for (const listener of [...this.listeners]) listener()
  }

  async guard<T>(action: () => T | Promise<T>): Promise<T | undefined> {
    try {
      return await action()
    } catch (error) {
      notify(this.engine, error instanceof Error ? error.message : String(error), 'error')
      return undefined
    }
  }

  private say(kind: 'info' | 'error', text: string): void {
    this.message = { kind, text }
    this.emit()
  }

  // ------------------------------------------------------------------ panel

  open(): void {
    if (!this.sidebar) {
      if (!this.engine.univerAPI.getActiveWorkbook()) return
      this.sidebar = this.engine.univerAPI.openSidebar({
        id: SIDEBAR_ID,
        header: { title: 'Circularity' },
        children: { label: CIRCULARITY_COMPONENT },
        width: 400,
        onClose: () => {
          this.sidebar = null
        },
      })
    }
    this.message = null
    this.status.refresh()
    this.emit()
  }

  close(): void {
    const sidebar = this.sidebar
    this.sidebar = null
    sidebar?.dispose()
  }

  isOpen(): boolean {
    return !!this.sidebar
  }

  label(cell: CellRef): string {
    return cellLabel(this.engine, cell, this.engine.univerAPI.getActiveWorkbook()?.getActiveSheet()?.getSheetId(), false)
  }

  /** The text label of a row: the first text cell left of `beforeColumn`. */
  rowLabel(sheetId: string, row: number, beforeColumn: number): string | null {
    const sheet = this.engine.univerAPI.getActiveWorkbook()?.getSheetBySheetId(sheetId)
    if (!sheet) return null
    for (let column = 0; column < Math.min(beforeColumn, 8); column++) {
      const value = sheet.getRange(row, column).getValue()
      if (typeof value === 'string' && value.trim() && !value.startsWith('=')) return value.trim()
    }
    return null
  }

  /** Whether some formula of the loop reads the breaker (so setting it to 0 cuts this loop). */
  loopReadsBreaker(cells: CellRef[]): boolean {
    const workbook = this.engine.univerAPI.getActiveWorkbook()
    return cells.slice(0, 500).some((cell) => readsBreaker(workbook?.getSheetBySheetId(cell.sheetId)?.getRange(cell.row, cell.column).getFormula() ?? ''))
  }

  sheetName(sheetId: string): string {
    return this.engine.univerAPI.getActiveWorkbook()?.getSheetBySheetId(sheetId)?.getSheetName() ?? ''
  }

  goTo(cell: CellRef): void {
    goTo(this.engine, cell)
  }

  // ---------------------------------------------------------------- actions

  /** The integrity rule's quick fix for the loops without a breaker, merged into ONE undo step. */
  async addBreaker(): Promise<boolean> {
    const workbook = this.engine.univerAPI.getActiveWorkbook()
    if (!workbook) return false
    this.busy = true
    this.emit()
    try {
      const { checkIntegrity } = await import('../integrity/check')
      const result = await checkIntegrity(this.injector, this.engine.univerAPI, workbook.getId(), emptyIntegritySettings(), { rules: ['circular-no-breaker'] })
      const findings = result.findings.filter((f) => f.rule === 'circular-no-breaker')
      const fix = mergeBreakerFixes(findings.flatMap((f) => (f.fix ? [f.fix] : [])))
      if (!fix) {
        this.say('error', findings.length
          ? 'The loop\'s interest cells could not be told by their row label ("Interest…"). Add a 0/1 cell named CircBreaker and wrap the interest formulas in IF(CircBreaker=1, …, 0) yourself.'
          : 'Every loop already reads a circuit breaker.')
        return false
      }
      applyIntegrityFix(this.injector, this.engine.univerAPI, fix)
      const wrapped = fix.edits.filter((e) => typeof e.value === 'string' && e.value.startsWith('=')).length
      this.say('info', `Added ${fix.names?.[0]?.name ?? 'the breaker'} and wrapped ${wrapped} interest formula${wrapped === 1 ? '' : 's'} in IF(…=1, …, 0) (one undo step).`)
      this.status.schedule(200)
      return true
    } finally {
      this.busy = false
      this.emit()
    }
  }

  /** Sets the breaker to 0 (break) or 1 (live). Never called by the app on its own. */
  setBreaker(value: 0 | 1): boolean {
    const ok = setBreaker(this.injector, this.engine.univerAPI, value)
    if (!ok) this.say('error', 'This workbook has no circuit breaker yet. Use Add circuit breaker first.')
    else {
      this.message = null
      this.status.schedule(200)
      this.emit()
    }
    return ok
  }

  toggleBreaker(): boolean {
    const breaker = findBreaker(this.engine.univerAPI.getActiveWorkbook())
    if (!breaker) {
      notify(this.engine, 'This workbook has no circuit breaker. Open Finance › Circularity and add one.', 'info')
      return false
    }
    const ok = this.setBreaker(breaker.value === 0 ? 1 : 0)
    if (ok) notify(this.engine, breaker.value === 0 ? `${breaker.name} = 1: the loop is live again.` : `${breaker.name} = 0: the circularity is broken.`, 'info')
    return ok
  }

  /** Turns iterative calculation on or off, keeping the workbook's limits (Univer's own undoable command). */
  setIteration(on: boolean, limits?: { maxIterations: number; maxChange: number }): boolean {
    const fWorkbook = this.engine.univerAPI.getActiveWorkbook() as unknown as { setCalculationSettings?: (s: { iterativeCalculation: boolean; maxIterations: number; maxChange: number }) => boolean } | null
    if (!fWorkbook?.setCalculationSettings) return false
    const current = this.status.state.settings
    const ok = fWorkbook.setCalculationSettings({ iterativeCalculation: on, maxIterations: limits?.maxIterations ?? current.maxIterations, maxChange: limits?.maxChange ?? current.maxChange })
    this.status.schedule(200)
    return ok
  }

  // ----------------------------------------------------------- the dialog

  openInterest(): void {
    if (!this.engine.univerAPI.getActiveWorkbook()) return
    if (!this.dialogRoot) {
      this.dialogElement = document.createElement('div')
      document.body.appendChild(this.dialogElement)
      this.dialogRoot = createRoot(this.dialogElement)
    }
    if (!this.dialogOpen) this.returnFocus = document.activeElement instanceof HTMLElement ? document.activeElement : null
    this.dialogOpen = true
    this.dialogSession++
    this.renderDialog()
  }

  closeInterest(): void {
    if (!this.dialogOpen) return
    this.dialogOpen = false
    this.renderDialog()
    if (this.returnFocus?.isConnected) this.returnFocus.focus()
    else focusGrid(this.engine)
    this.returnFocus = null
  }

  private renderDialog(): void {
    this.dialogRoot?.render(this.dialogOpen ? <InterestDialog key={this.dialogSession} controller={this} /> : null)
  }

  applyInterest(plan: InterestPlan, options: ApplyInterestOptions = {}): ApplyInterestResult {
    const result = applyInterestPlan(this.injector, this.engine.univerAPI, plan, options)
    this.status.schedule(300)
    notify(this.engine, `Wrote ${result.cells} cell${result.cells === 1 ? '' : 's'}${result.createdBreaker ? ` and the ${result.createdBreaker} switch` : ''}${result.iterationTurnedOn ? '; iterative calculation is on' : ''} (one undo step).`, 'success')
    return result
  }

  // --------------------------------------------------------------- dev API

  readonly api = {
    open: () => this.open(),
    close: () => this.close(),
    isOpen: () => this.isOpen(),
    openInterest: () => this.openInterest(),
    closeInterest: () => this.closeInterest(),
    addBreaker: () => this.addBreaker(),
    setBreaker: (value: 0 | 1) => this.setBreaker(value),
    toggleBreaker: () => this.toggleBreaker(),
    setIteration: (on: boolean) => this.setIteration(on),
    applyInterest: (plan: InterestPlan, options?: ApplyInterestOptions) => this.applyInterest(plan, options),
    breaker: () => findBreaker(this.engine.univerAPI.getActiveWorkbook()),
  }

  dispose(): void {
    this.close()
    const root = this.dialogRoot
    this.dialogRoot = null
    if (root) queueMicrotask(() => root.unmount())
    this.dialogElement?.remove()
    this.disposables.forEach((d) => d.dispose())
    this.listeners.clear()
  }
}

export function startCircularity(engine: Engine, status: CircularityStatus): CircularityController {
  return new CircularityController(engine, status)
}
