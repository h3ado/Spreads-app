/**
 * Evaluate Formula on the UI thread: which cell is being stepped through, the
 * stack of formulas entered with Step In, and the calls to the audit engine
 * that produce each value. The stepping itself is stepper.ts.
 */
import type { DialogHost } from '../dialogs'
import type { AuditEngine, EvalValue } from '../engine'
import type { GraphCell } from '../graph'
import { activeCell, cellLabel, type Engine, formulaOf, notify, sheetsOf } from '../sheet'
import { Signal } from '../ui/common'
import { formatValue, type Segment, Stepper } from './stepper'

export interface EvaluateFrame {
  cell: GraphCell
  /** `Sheet1!$B$2`, as Excel labels each box. */
  label: string
  formula: string
  stepper: Stepper
}

export class EvaluateController {
  readonly changed = new Signal()
  private frames: EvaluateFrame[] = []
  private unitId: string | null = null
  private busy = false

  constructor(private readonly engine: Engine, private readonly audit: AuditEngine, private readonly dialogs: DialogHost) {
    dialogs.onClose((name) => {
      if (name === 'evaluate') this.frames = []
    })
  }

  /** Opens the dialog on a cell (the active one by default). False if it holds no formula. */
  open(cell: GraphCell | null = activeCell(this.engine)): boolean {
    const unitId = this.engine.univerAPI.getActiveWorkbook()?.getId()
    const formula = cell && formulaOf(this.engine, cell)
    if (!cell || !unitId || !formula) {
      notify(this.engine, 'Evaluate Formula needs the active cell to contain a formula.', 'warning')
      return false
    }
    this.unitId = unitId
    this.frames = [this.frame({ sheetId: cell.sheetId, row: cell.row, column: cell.column }, formula)]
    if (this.dialogs.isOpen('evaluate')) this.changed.emit()
    else this.dialogs.open('evaluate')
    return true
  }

  close(): void {
    this.dialogs.close('evaluate')
  }

  private frame(cell: GraphCell, formula: string): EvaluateFrame {
    const unitId = this.unitId!
    return {
      cell,
      label: cellLabel(this.engine, cell, undefined, true),
      formula,
      stepper: new Stepper(formula, (expressions) => this.audit.evaluate({ unitId, cell, expressions })),
    }
  }

  // ------------------------------------------------------------------- state

  stack(): Array<{ label: string; segments: Segment[]; done: boolean }> {
    return this.frames.map(({ label, stepper }) => ({ label, segments: stepper.display(), done: stepper.done }))
  }

  private top(): EvaluateFrame | undefined {
    return this.frames[this.frames.length - 1]
  }

  /** The whole formula has been evaluated; the button then reads Restart. */
  finished(): boolean {
    return this.frames.length === 1 && this.frames[0].stepper.done
  }

  isBusy(): boolean {
    return this.busy
  }

  /** The cell Step In would open: the underlined reference, when it is a single cell holding a formula. */
  private stepInTarget(): { cell: GraphCell; formula: string } | null {
    const frame = this.top()
    const reference = frame?.stepper.pendingReference()
    if (!frame || !reference) return null
    const sheetId = reference.sheet === undefined
      ? frame.cell.sheetId
      : sheetsOf(this.engine, this.unitId ?? undefined).find((sheet) => sheet.name.toLowerCase() === reference.sheet!.toLowerCase())?.id
    if (!sheetId) return null
    const cell = { sheetId, row: reference.row, column: reference.column }
    const formula = formulaOf(this.engine, cell, this.unitId ?? undefined)
    return formula ? { cell, formula } : null
  }

  canStepIn(): boolean {
    return !this.busy && this.stepInTarget() !== null
  }

  canStepOut(): boolean {
    return !this.busy && this.frames.length > 1
  }

  // ------------------------------------------------------------------ actions

  private async run(action: () => Promise<void>): Promise<void> {
    if (this.busy) return
    this.busy = true
    this.changed.emit()
    try {
      await action()
    } finally {
      this.busy = false
      this.changed.emit()
    }
  }

  /** Evaluates the underlined part. In a nested formula that is already a value, returns to the caller instead. */
  evaluate(): Promise<void> {
    return this.run(async () => {
      const frame = this.top()
      if (!frame) return
      if (this.finished()) {
        this.frames = [this.frame(frame.cell, frame.formula)]
        return
      }
      if (frame.stepper.done && this.frames.length > 1) {
        await this.leave()
        return
      }
      await frame.stepper.step()
    })
  }

  stepIn(): Promise<void> {
    return this.run(async () => {
      const target = this.stepInTarget()
      if (target) this.frames.push(this.frame(target.cell, target.formula))
    })
  }

  stepOut(): Promise<void> {
    return this.run(() => this.leave())
  }

  /** Closes the innermost formula and puts its value in place of the reference that led to it. */
  private async leave(): Promise<void> {
    if (this.frames.length < 2) return
    this.frames.pop()
    await this.top()!.stepper.step()
  }

  restart(): Promise<void> {
    return this.run(async () => {
      const first = this.frames[0]
      if (first) this.frames = [this.frame(first.cell, first.formula)]
    })
  }

  // ------------------------------------------------------- programmatic entry

  /** Every display of a cell's formula from start to value, the pending part between « and ». */
  async steps(cell: GraphCell): Promise<{ steps: string[]; value: EvalValue | null; text: string }> {
    const unitId = this.engine.univerAPI.getActiveWorkbook()?.getId()
    const formula = formulaOf(this.engine, cell)
    if (!unitId || !formula) return { steps: [], value: null, text: '' }
    const stepper = new Stepper(formula, (expressions) => this.audit.evaluate({ unitId, cell, expressions }))
    const steps = [stepper.displayText()]
    for (let i = 0; i < 1000 && !stepper.done; i++) {
      await stepper.step()
      steps.push(stepper.displayText())
    }
    return { steps, value: stepper.result, text: stepper.result ? formatValue(stepper.result) : '' }
  }
}
