/**
 * Solver on a workbook, without any user interface: checks a model against
 * the sheet the way Excel's dialog does, turns it into a numeric problem whose
 * every evaluation is a batch of trial points for the scratch evaluator (so
 * the workbook, grid and undo stack never see a trial value), runs the chosen
 * method, and keeps the answer as one undoable edit. The dialogs, the
 * `window.__analysis` handle and the tests all call this.
 */
import type { ICellData, IObjectMatrixPrimitiveType, Nullable } from '@univerjs/presets'
import { IUndoRedoService } from '@univerjs/presets'
import { SetRangeValuesMutation, SetRangeValuesUndoMutationFactory } from '@univerjs/sheets'
import { createEvaluator, type Evaluator } from '../../whatif/evaluator'
import { cellKey, cellName, cellOfValue, type CellRef, type CellValue, parseRef, rangeText } from '../../whatif/refs'
import type { ScratchEngine } from '../../whatif/scratch'
import { connectScratchEngine } from '../../whatif/worker'
import { SET_SOLVER_MODEL_MUTATION, type SetSolverModelParams, type SolverStore } from '../store'
import { AnalysisError, WorkbookAccess } from '../workbook'
import { computeLimits } from './limits'
import {
  absolute, brokenFields, constraintText, emptyModel, readSavedModel, savedModelCells, type SolverConstraint, type SolverModel, splitRefs,
} from './model'
import {
  type Control, type Evaluation, isSuccess, type Problem, type RowKind, type SolveResult, SolverStatus, STATUS_MESSAGES, statusDetail,
} from './problem'
import {
  answerReport, type AnswerData, limitsReport, type ReportHeader, sensitivityReport,
} from './reports'
import { DIF_MESSAGE, solveProblem } from './solve'

type CellMatrix = IObjectMatrixPrimitiveType<Nullable<ICellData>>

export type ReportKind = 'answer' | 'sensitivity' | 'limits'

/** One row of a constraint as the reports list it. */
interface ConstraintEntry {
  cell: CellRef
  relation: SolverConstraint['relation']
  /** The right side: a cell, a constant, or nothing (int/bin/dif). */
  right: { cell: CellRef } | { value: number } | null
  /** Row index in the problem, or -1 when the entry is a bound or an integer/binary/alldifferent mark. */
  row: number
}

export interface Prepared {
  unitId: string
  sheetId: string
  model: SolverModel
  objective: CellRef
  variables: CellRef[]
  constraints: ConstraintEntry[]
  /** Cells read for every evaluation: the objective, then the sides of the general rows. */
  targets: CellRef[]
  rows: Array<{ kind: RowKind; left: number; right: { target: number } | { value: number } }>
  lower: number[]
  upper: number[]
  integer: boolean[]
  binary: boolean[]
  groups: number[][]
  start: number[]
}

export interface SolveOutcome {
  prepared: Prepared
  result: SolveResult
  message: string
  detail: string
  /** Seconds. */
  time: number
  original: { objective: number | null; variables: number[] }
  /** Values of every target cell at the solution (keyed by cellKey), from the scratch evaluator. */
  final: Map<string, CellValue>
  /** Whether reports make sense for this outcome, and which. */
  reports: ReportKind[]
}

const asNumber = (value: CellValue): number | null => (typeof value === 'number' && Number.isFinite(value) ? value : null)

export class SolverService {
  readonly access: WorkbookAccess
  private engine: ScratchEngine | null = null
  private reportCount = 0

  constructor(readonly api: ConstructorParameters<typeof WorkbookAccess>[0], readonly store: SolverStore) {
    this.access = new WorkbookAccess(api)
  }

  evaluator(unitId: string): Evaluator {
    this.engine ??= connectScratchEngine(this.access.injector)
    return createEvaluator(this.engine, unitId)
  }

  /** The sheet's stored model, or an empty one. */
  model(sheetId?: string, unitId = this.access.activeUnitId()): SolverModel {
    return this.store.model(unitId, sheetId ?? this.access.activeSheetId(unitId)) ?? emptyModel()
  }

  saveModel(model: SolverModel, sheetId?: string, unitId = this.access.activeUnitId()): boolean {
    return this.store.setModel(unitId, sheetId ?? this.access.activeSheetId(unitId), model)
  }

  /** Waits until pending edits have been calculated, so a solve starts from settled values. */
  async settled(): Promise<void> {
    try {
      await this.api.getFormula().onCalculationResultApplied(60_000)
    } catch {
      // A calculation that never finishes is the engine's to report; solve with what there is.
    }
  }

  // -------------------------------------------------------------- checking

  private cells(text: string, unitId: string, sheetId: string, what: string): CellRef[] {
    const out: CellRef[] = []
    for (const part of splitRefs(text)) {
      const range = this.access.range(part, unitId, sheetId, what)
      if (range.sheetId !== sheetId) throw new AnalysisError(`${what}: cell references must be on the active sheet.`)
      for (let row = range.startRow; row <= range.endRow; row++) {
        for (let column = range.startColumn; column <= range.endColumn; column++) out.push({ sheetId, row, column })
      }
    }
    return out
  }

  /** Checks a model against its sheet and turns it into what the solving methods need. Throws Excel-worded problems. */
  prepare(model: SolverModel, sheetId?: string, unitId = this.access.activeUnitId()): Prepared {
    const sheet = sheetId ?? this.access.activeSheetId(unitId)
    const broken = brokenFields(model)
    if (broken.length) {
      throw new AnalysisError(`The model refers to deleted cells (#REF!) in ${broken.join(', ')}: rows or columns it used were deleted. Enter those references again before solving.`)
    }
    if (!model.objective.trim() && model.goal !== 'value') throw new AnalysisError('Set Objective: enter the cell to maximize, minimize or set to a value.')
    const objectiveCells = model.objective.trim() ? this.cells(model.objective, unitId, sheet, 'Set Objective') : []
    if (objectiveCells.length !== 1) throw new AnalysisError('Objective Cell must be a single cell on the active sheet.')
    const objective = objectiveCells[0]
    if (!this.access.hasFormula(unitId, objective)) throw new AnalysisError('Objective Cell must contain a formula.')
    if (!model.variables.trim()) throw new AnalysisError('By Changing Variable Cells: enter the cells Solver may change.')
    const variables: CellRef[] = []
    const index = new Map<string, number>()
    for (const cell of this.cells(model.variables, unitId, sheet, 'By Changing Variable Cells')) {
      if (index.has(cellKey(cell))) continue
      if (this.access.hasFormula(unitId, cell)) throw new AnalysisError(`Variable Cells must not contain formulas: ${cellName(cell, true)} does.`)
      const value = this.access.value(unitId, cell)
      if (value !== null && typeof value !== 'number') throw new AnalysisError(`Variable Cells must contain numbers: ${cellName(cell, true)} does not.`)
      index.set(cellKey(cell), variables.length)
      variables.push(cell)
    }
    if (variables.length > 2000) throw new AnalysisError(STATUS_MESSAGES[SolverStatus.TooLarge])
    if (index.has(cellKey(objective))) throw new AnalysisError('The Objective Cell cannot also be a Variable Cell.')
    const n = variables.length
    const lower = new Array<number>(n).fill(-Infinity)
    const upper = new Array<number>(n).fill(Infinity)
    const hasLower = new Array<boolean>(n).fill(false)
    const integer = new Array<boolean>(n).fill(false)
    const binary = new Array<boolean>(n).fill(false)
    const groups: number[][] = []
    const targets: CellRef[] = [objective]
    const targetIndex = new Map<string, number>([[cellKey(objective), 0]])
    const target = (cell: CellRef) => {
      const key = cellKey(cell)
      if (!targetIndex.has(key)) {
        targetIndex.set(key, targets.length)
        targets.push(cell)
      }
      return targetIndex.get(key)!
    }
    const rows: Prepared['rows'] = []
    const constraints: ConstraintEntry[] = []
    model.constraints.forEach((constraint, c) => {
      const what = `Constraint ${c + 1} (${constraintText(constraint)})`
      const left = this.cells(constraint.left, unitId, sheet, what)
      if (constraint.relation === 'int' || constraint.relation === 'bin' || constraint.relation === 'dif') {
        const positions = left.map((cell) => index.get(cellKey(cell)))
        if (positions.some((j) => j === undefined)) {
          throw new AnalysisError('Integer, binary and alldifferent constraints can only be placed on Variable Cells.')
        }
        if (constraint.relation === 'dif') groups.push(positions as number[])
        for (const j of positions as number[]) {
          integer[j] = true
          if (constraint.relation === 'bin') {
            binary[j] = true
            lower[j] = Math.max(lower[j], 0)
            upper[j] = Math.min(upper[j], 1)
            hasLower[j] = true
          }
          if (constraint.relation === 'dif') hasLower[j] = true
        }
        left.forEach((cell) => constraints.push({ cell, relation: constraint.relation, right: null, row: -1 }))
        return
      }
      const rightText = constraint.right.trim().replace(/^=/, '')
      if (!rightText) throw new AnalysisError(`${what}: enter a Constraint (a number or a cell reference).`)
      let rightCells: CellRef[] | null = null
      let constant: number | null = null
      if (/^[-+]?(\d+\.?\d*|\.\d+)([eE][-+]?\d+)?$/.test(rightText)) constant = Number(rightText)
      else if (parseRef(rightText, this.access.sheets(unitId), sheet)) rightCells = this.cells(rightText, unitId, sheet, what)
      else throw new AnalysisError(`${what}: the Constraint must be a number, a cell or a range of cells.`)
      if (rightCells && rightCells.length !== 1 && rightCells.length !== left.length) {
        throw new AnalysisError(`${what}: the right side must be one cell or a range the same size as the left side.`)
      }
      const kind: RowKind = constraint.relation === '<=' ? 'le' : constraint.relation === '>=' ? 'ge' : 'eq'
      left.forEach((cell, k) => {
        const rightCell = rightCells ? rightCells[rightCells.length === 1 ? 0 : k] : null
        const j = index.get(cellKey(cell))
        // A variable compared with a constant is a bound, as in Excel.
        let bound: number | null = constant
        if (rightCell && !this.access.hasFormula(unitId, rightCell) && !index.has(cellKey(rightCell))) {
          const value = this.access.value(unitId, rightCell)
          bound = typeof value === 'number' ? value : value === null ? 0 : null
        } else if (rightCell) bound = null
        if (j !== undefined && bound !== null) {
          if (kind !== 'ge') upper[j] = Math.min(upper[j], bound)
          if (kind !== 'le') {
            lower[j] = Math.max(lower[j], bound)
            hasLower[j] = true
          }
          constraints.push({ cell, relation: constraint.relation, right: rightCell ? { cell: rightCell } : { value: bound }, row: -1 })
          return
        }
        rows.push({ kind, left: target(cell), right: rightCell ? { target: target(rightCell) } : { value: constant as number } })
        constraints.push({ cell, relation: constraint.relation, right: rightCell ? { cell: rightCell } : { value: constant as number }, row: rows.length - 1 })
      })
    })
    if (model.nonNegative) hasLower.forEach((has, j) => { if (!has) lower[j] = Math.max(lower[j], 0) })
    const start = variables.map((cell) => asNumber(this.access.value(unitId, cell)) ?? 0)
    return { unitId, sheetId: sheet, model, objective, variables, constraints, targets, rows, lower, upper, integer, binary, groups, start }
  }

  /** The numeric problem for a prepared model: every evaluation one batch through the scratch evaluator. */
  problem(prepared: Prepared, evaluator = this.evaluator(prepared.unitId), onEvaluate?: (count: number) => void): Problem & { values(points: number[][]): Promise<CellValue[][]> } {
    const { model, targets, rows } = prepared
    const rowValue = (values: CellValue[], i: number): number | null => {
      const row = rows[i]
      const left = asNumber(values[row.left])
      const right = 'target' in row.right ? asNumber(values[row.right.target]) : row.right.value
      return left === null || right === null ? null : left - right
    }
    const values = async (points: number[][]) => {
      onEvaluate?.(points.length)
      const { values: out, cancelled } = await evaluator.evaluateBatch(prepared.variables, points, targets)
      if (cancelled) throw new AnalysisError('The calculation was stopped.')
      return out
    }
    // Scale of each row: the size of its two sides at the start.
    const scale = rows.map(() => 1)
    return {
      n: prepared.variables.length,
      start: prepared.start,
      lower: prepared.lower,
      upper: prepared.upper,
      integer: prepared.integer,
      groups: prepared.groups,
      sense: model.goal,
      target: model.value,
      rows: rows.map((row) => row.kind),
      rowScale: scale,
      values,
      async evaluate(points: number[][]): Promise<Array<Evaluation | null>> {
        const all = await values(points)
        return all.map((line) => {
          const objective = asNumber(line[0])
          if (objective === null) return null
          const out: number[] = []
          for (let i = 0; i < rows.length; i++) {
            const value = rowValue(line, i)
            if (value === null) return null
            out.push(value)
          }
          return { objective, rows: out }
        })
      },
    }
  }

  // --------------------------------------------------------------- solving

  /** Solves a model. Nothing in the workbook changes; `keep` writes the answer. */
  async solve(model: SolverModel, control: Control = { stopped: () => false }, sheetId?: string, unitId = this.access.activeUnitId()): Promise<SolveOutcome> {
    await this.settled()
    const prepared = this.prepare(model, sheetId, unitId)
    if (prepared.groups.length && model.method !== 'evolutionary') throw new AnalysisError(DIF_MESSAGE[model.method])
    const problem = this.problem(prepared)
    // Typical row sizes, for scaling: one evaluation at the start.
    const [base] = await problem.values([prepared.start])
    prepared.rows.forEach((row, i) => {
      const left = asNumber(base[row.left]) ?? 0
      const right = 'target' in row.right ? asNumber(base[row.right.target]) ?? 0 : row.right.value
      problem.rowScale![i] = model.options.scaling ? Math.max(1, Math.abs(left), Math.abs(right)) : 1
    })
    const started = performance.now()
    const result = await solveProblem(problem, model.method, model.options, control)
    const time = (performance.now() - started) / 1000
    const final = new Map<string, CellValue>()
    if (result.x.every(Number.isFinite)) {
      const [line] = await problem.values([result.x])
      prepared.targets.forEach((cell, i) => final.set(cellKey(cell), line[i]))
    }
    const success = isSuccess(result.status)
    const integerModel = prepared.integer.some(Boolean) && !model.options.ignoreIntegers
    const reports: ReportKind[] = success
      ? ['answer', ...(integerModel ? [] : ['sensitivity', 'limits'] as ReportKind[])]
      : result.status === SolverStatus.Infeasible || result.status === SolverStatus.Unbounded ? [] : result.feasible ? ['answer'] : []
    if (result.sensitivity === undefined) {
      const index = reports.indexOf('sensitivity')
      if (index >= 0) reports.splice(index, 1)
    }
    return {
      prepared,
      result,
      message: STATUS_MESSAGES[result.status],
      detail: statusDetail(result.status, model.method),
      time,
      original: { objective: asNumber(this.access.value(unitId, prepared.objective)), variables: prepared.start.slice() },
      final,
      reports,
    }
  }

  /**
   * Writes the solution into the variable cells and stores the model: one undo step. Like Excel,
   * the closest point found is kept even when Solver did not finish.
   */
  keep(outcome: SolveOutcome): boolean {
    const { prepared, result } = outcome
    if (!result.x.every(Number.isFinite)) return false
    const { unitId, sheetId } = prepared
    const cellValue: CellMatrix = {}
    prepared.variables.forEach((cell, j) => {
      const value = prepared.integer[j] ? Math.round(result.x[j]) : result.x[j]
      ;(cellValue[cell.row] ??= {})[cell.column] = { ...cellOfValue(value), f: null, si: null }
    })
    const params = { unitId, subUnitId: sheetId, cellValue }
    const restore = this.access.injector.invoke(SetRangeValuesUndoMutationFactory, params)
    const before = this.store.model(unitId, sheetId)
    const redo = [
      { id: SetRangeValuesMutation.id, params },
      { id: SET_SOLVER_MODEL_MUTATION, params: { unitId, subUnitId: sheetId, model: prepared.model } satisfies SetSolverModelParams },
    ]
    const undo = [
      { id: SET_SOLVER_MODEL_MUTATION, params: { unitId, subUnitId: sheetId, model: before } satisfies SetSolverModelParams },
      { id: SetRangeValuesMutation.id, params: restore },
    ]
    for (const { id, params: p } of redo) this.access.commands.syncExecuteCommand(id, p)
    this.access.injector.get(IUndoRedoService).pushUndoRedo({ unitID: unitId, undoMutations: undo, redoMutations: redo })
    return true
  }

  // --------------------------------------------------------------- reports

  /** Creates the report sheets in front of the model's sheet, as Excel does. Returns their ids. */
  async reports(outcome: SolveOutcome, kinds: ReportKind[]): Promise<string[]> {
    const { prepared, result } = outcome
    const { unitId, sheetId } = prepared
    const sheets = this.access.sheets(unitId)
    const header: ReportHeader = {
      workbookName: this.access.workbook(unitId).getWorkbook().name || 'Book1',
      sheetName: this.access.sheetName(unitId, sheetId),
      created: new Date(),
      message: outcome.message,
      model: prepared.model,
      seconds: outcome.time,
      iterations: result.iterations,
      subproblems: result.subproblems,
    }
    const address = (cell: CellRef) => cellName(cell, true)
    const name = (cell: CellRef) => this.access.label(unitId, cell)
    const finalOf = (cell: CellRef) => asNumber(outcome.final.get(cellKey(cell)) ?? null)
    const variableFinal = (j: number) => (prepared.integer[j] ? Math.round(result.x[j]) : result.x[j])
    const created: string[] = []
    const n = ++this.reportCount
    const at = () => Math.max(0, this.access.sheets(unitId).findIndex((sheet) => sheet.id === sheetId))
    void sheets
    for (const kind of kinds) {
      let grid
      if (kind === 'answer') grid = answerReport(header, this.answerData(outcome, address, name, finalOf, variableFinal))
      else if (kind === 'sensitivity') {
        if (!result.sensitivity) continue
        const general = prepared.constraints.filter((entry) => entry.row >= 0)
        grid = sensitivityReport(header, {
          variables: prepared.variables.map((cell, j) => ({ address: address(cell), name: name(cell), final: variableFinal(j) })),
          constraints: general.map((entry) => ({
            address: address(entry.cell), name: name(entry.cell), final: finalOf(entry.cell),
            rhs: entry.right && 'cell' in entry.right ? finalOf(entry.right.cell) ?? asNumber(this.access.value(unitId, entry.right.cell)) : entry.right?.value ?? null,
          })),
          sensitivity: result.sensitivity,
        })
      } else {
        const problem = this.problem(prepared)
        const limits = await computeLimits(problem, result)
        grid = limitsReport(header, {
          objective: { address: address(prepared.objective), name: name(prepared.objective), value: finalOf(prepared.objective) },
          variables: prepared.variables.map((cell, j) => ({ address: address(cell), name: name(cell), value: variableFinal(j), ...limits[j] })),
        })
      }
      const title = `${kind === 'answer' ? 'Answer' : kind === 'sensitivity' ? 'Sensitivity' : 'Limits'} Report ${n}`
      created.push(this.access.insertSheet(unitId, title, grid, { index: at(), widths: [24, 70, 170, 110, 110, 110, 110, 110] }))
    }
    return created
  }

  private answerData(
    outcome: SolveOutcome,
    address: (cell: CellRef) => string,
    name: (cell: CellRef) => string,
    finalOf: (cell: CellRef) => number | null,
    variableFinal: (j: number) => number,
  ): AnswerData {
    const { prepared } = outcome
    const { unitId } = prepared
    const index = new Map(prepared.variables.map((cell, j) => [cellKey(cell), j]))
    const valueAt = (cell: CellRef) => {
      const j = index.get(cellKey(cell))
      return j !== undefined ? variableFinal(j) : finalOf(cell) ?? asNumber(this.access.value(unitId, cell))
    }
    const precision = prepared.model.options.precision
    return {
      objective: { address: address(prepared.objective), name: name(prepared.objective), original: outcome.original.objective, final: finalOf(prepared.objective) },
      variables: prepared.variables.map((cell, j) => ({
        address: address(cell), name: name(cell), original: outcome.original.variables[j], final: variableFinal(j),
        integer: prepared.groups.some((group) => group.includes(j)) ? 'AllDiff' : prepared.binary[j] ? 'Binary' : prepared.integer[j] ? 'Integer' : 'Contin',
      })),
      constraints: prepared.constraints.map((entry) => {
        const value = valueAt(entry.cell)
        const left = address(entry.cell)
        if (!entry.right) {
          const word = entry.relation === 'int' ? 'Integer' : entry.relation === 'bin' ? 'Binary' : 'AllDifferent'
          return { address: left, name: name(entry.cell), value, formula: `${left}=${word}`, status: 'Binding' as const, slack: 0 }
        }
        const right = 'cell' in entry.right ? valueAt(entry.right.cell) : entry.right.value
        const rightText = 'cell' in entry.right ? address(entry.right.cell) : String(entry.right.value)
        const slack = value === null || right === null ? null : Math.abs(value - right)
        const binding = slack !== null && slack <= precision * Math.max(1, Math.abs(right ?? 0)) * 10
        return {
          address: left, name: name(entry.cell), value, formula: `${left}${entry.relation}${rightText}`,
          status: binding ? 'Binding' as const : 'Not Binding' as const, slack: binding ? 0 : slack,
        }
      }),
    }
  }

  // ------------------------------------------------------ save / load model

  /** Writes the model into a column of cells starting at `at` (Excel's Save Model). One undo step. Returns the range used. */
  saveModelToRange(model: SolverModel, at: string, sheetId?: string, unitId = this.access.activeUnitId()): string {
    const sheet = sheetId ?? this.access.activeSheetId(unitId)
    const range = this.access.range(at, unitId, sheet, 'Save Model')
    const cells = savedModelCells({ ...model, objective: absolute(model.objective) })
    const isSingle = range.startRow === range.endRow && range.startColumn === range.endColumn
    if (!isSingle && range.endRow - range.startRow + 1 < cells.length) {
      throw new AnalysisError(`Select a range of ${cells.length} cells or a single cell for the model.`)
    }
    this.access.writeCells(unitId, range.sheetId, cells.map((value, i) => ({ row: range.startRow + i, column: range.startColumn, value: value as CellValue })))
    return rangeText({ startRow: range.startRow, endRow: range.startRow + cells.length - 1, startColumn: range.startColumn, endColumn: range.startColumn }, true)
  }

  /** Reads a model written by Save Model (Excel's Load Model). */
  loadModelFromRange(text: string, sheetId?: string, unitId = this.access.activeUnitId()): SolverModel {
    const sheet = sheetId ?? this.access.activeSheetId(unitId)
    const range = this.access.range(text, unitId, sheet, 'Load Model')
    const formulas: Array<string | null> = []
    const values: Array<CellValue> = []
    const isSingle = range.startRow === range.endRow
    const end = isSingle ? range.startRow + 200 : range.endRow
    for (let row = range.startRow; row <= end; row++) {
      const cell = { sheetId: range.sheetId, row, column: range.startColumn }
      formulas.push(this.access.formula(unitId, cell))
      values.push(this.access.value(unitId, cell))
    }
    const model = readSavedModel(formulas, values)
    if (!model) throw new AnalysisError('The selected range does not contain a valid Solver model.')
    return model
  }
}

export { isSuccess }
