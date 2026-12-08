/**
 * The Univer side of the data tools: reading raw cells, finding the range a
 * tool should work on, and applying changes so that one undo reverts a whole
 * operation.
 */
import {
  SetColHiddenMutation, SetColVisibleMutation, SetRangeValuesMutation, SetRangeValuesUndoMutationFactory, SetRowHiddenMutation,
  SetRowVisibleMutation, SetSelectionsOperation,
} from '@univerjs/preset-sheets-core'
import type { FUniver, ICellData, IMutationInfo, Injector, IObjectMatrixPrimitiveType, IRange, Nullable, Univer, Workbook, Worksheet } from '@univerjs/presets'
import { ICommandService, IUndoRedoService } from '@univerjs/presets'
import { detectHeaders, expandRegion, type Grid, type Raw, type Rect } from './cells'

export interface Engine {
  univer: Univer
  univerAPI: FUniver
}

/** A worksheet and the ids that every command and mutation needs. */
export interface Target {
  workbook: Workbook
  sheet: Worksheet
  unitId: string
  subUnitId: string
}

export type CellMatrix = IObjectMatrixPrimitiveType<Nullable<ICellData>>

export function injectorOf(engine: Engine): Injector {
  return engine.univer.__getInjector()
}

/** The sheet in view. Looked up on every use: workbooks are replaced when a file is opened. */
export function activeTarget(engine: Engine): Target | null {
  const workbook = engine.univerAPI.getActiveWorkbook()?.getWorkbook()
  const sheet = workbook?.getActiveSheet()
  if (!workbook || !sheet) return null
  return { workbook, sheet, unitId: workbook.getUnitId(), subUnitId: sheet.getSheetId() }
}

export function targetOf(engine: Engine, sheetName?: string): Target | null {
  const active = activeTarget(engine)
  if (!active || sheetName === undefined) return active
  const sheet = active.workbook.getSheets().find((s) => s.getName().toLowerCase() === sheetName.toLowerCase())
  return sheet ? { ...active, sheet, subUnitId: sheet.getSheetId() } : null
}

export function selectionOf(engine: Engine): Rect | null {
  const range = engine.univerAPI.getActiveWorkbook()?.getActiveRange()?.getRange()
  if (!range) return null
  return { startRow: range.startRow, endRow: range.endRow, startColumn: range.startColumn, endColumn: range.endColumn }
}

/**
 * The raw value of a cell as stored in the model, at full precision. The
 * facade's `getValue` rounds numbers for display, which would corrupt values
 * that are compared or copied. Booleans are stored as 0/1 with type 3, and
 * rich-text cells keep their text in a document body.
 */
export function rawOf(cell: Nullable<ICellData>): Raw {
  if (!cell) return null
  if (cell.p?.body?.dataStream) return cell.p.body.dataStream.replace(/\r\n$/, '')
  const value = cell.v
  if (value === null || value === undefined || value === '') return null
  if (cell.t === 3) return value === 1 || value === true || value === '1' || value === 'TRUE'
  if (typeof value === 'boolean') return value
  return value as string | number
}

export function clampRect(sheet: Worksheet, rect: Rect): Rect | null {
  const clamped = {
    startRow: Math.max(0, rect.startRow),
    startColumn: Math.max(0, rect.startColumn),
    endRow: Math.min(rect.endRow, sheet.getRowCount() - 1),
    endColumn: Math.min(rect.endColumn, sheet.getColumnCount() - 1),
  }
  return clamped.endRow < clamped.startRow || clamped.endColumn < clamped.startColumn ? null : clamped
}

export function readGrid(sheet: Worksheet, rect: Rect): Grid {
  const grid: Grid = []
  for (let r = rect.startRow; r <= rect.endRow; r++) {
    const line: Raw[] = []
    for (let c = rect.startColumn; c <= rect.endColumn; c++) line.push(rawOf(sheet.getCellRaw(r, c)))
    grid.push(line)
  }
  return grid
}

/** Copies of the stored cells (value, formula, style id…), for moving cells around with their formatting. */
export function readCells(sheet: Worksheet, rect: Rect): Nullable<ICellData>[][] {
  const cells: Nullable<ICellData>[][] = []
  for (let r = rect.startRow; r <= rect.endRow; r++) {
    const line: Nullable<ICellData>[] = []
    for (let c = rect.startColumn; c <= rect.endColumn; c++) {
      const cell = sheet.getCellRaw(r, c)
      line.push(cell ? { ...cell } : null)
    }
    cells.push(line)
  }
  return cells
}

/** Formula text per cell. Cells that share a formula store only an id, so the facade resolves those. */
export function readFormulas(engine: Engine, target: Target, rect: Rect): (string | null)[][] {
  const fSheet = engine.univerAPI.getActiveWorkbook()?.getSheetBySheetId(target.subUnitId)
  const formulas: (string | null)[][] = []
  for (let r = rect.startRow; r <= rect.endRow; r++) {
    const line: (string | null)[] = []
    for (let c = rect.startColumn; c <= rect.endColumn; c++) {
      const cell = target.sheet.getCellRaw(r, c)
      if (cell?.f) line.push(cell.f)
      else if (cell?.si) line.push(fSheet?.getRange(r, c).getFormula() || null)
      else line.push(null)
    }
    formulas.push(line)
  }
  return formulas
}

function hasValue(sheet: Worksheet, row: number, column: number): boolean {
  const cell = sheet.getCellRaw(row, column)
  return !!cell && ((cell.v !== null && cell.v !== undefined && cell.v !== '') || !!cell.f || !!cell.si || !!cell.p)
}

/** The last row and column that hold anything, so whole-column selections do not read a million empty cells. */
export function usedBounds(sheet: Worksheet): { endRow: number; endColumn: number } {
  const range = sheet.getCellMatrix().getDataRange()
  return { endRow: Math.max(0, range.endRow), endColumn: Math.max(0, range.endColumn) }
}

/**
 * The range a tool starts from: a single selected cell grows to the block of
 * data around it, and a selection of whole rows or columns is cut back to the used part of the sheet.
 */
export function dataRegion(target: Target, selection: Rect): Rect {
  const { sheet } = target
  const single = selection.startRow === selection.endRow && selection.startColumn === selection.endColumn
  if (single) return expandRegion((r, c) => hasValue(sheet, r, c), selection, sheet.getRowCount(), sheet.getColumnCount())
  const used = usedBounds(sheet)
  return {
    startRow: selection.startRow,
    startColumn: selection.startColumn,
    endRow: Math.max(selection.startRow, Math.min(selection.endRow, used.endRow)),
    endColumn: Math.max(selection.startColumn, Math.min(selection.endColumn, used.endColumn)),
  }
}

function isBold(target: Target, row: number, column: number): boolean {
  return target.workbook.getStyles().getStyleByCell(target.sheet.getCellRaw(row, column))?.bl === 1
}

/** Excel's guess for "My data has headers", using the values and whether the first row alone is bold. */
export function guessHeaders(target: Target, rect: Rect): boolean {
  if (rect.endRow <= rect.startRow) return false
  const sample: Rect = { ...rect, endRow: Math.min(rect.endRow, rect.startRow + 200) }
  let firstBold = true
  let secondBold = true
  for (let c = rect.startColumn; c <= rect.endColumn; c++) {
    if (hasValue(target.sheet, rect.startRow, c) && !isBold(target, rect.startRow, c)) firstBold = false
    if (hasValue(target.sheet, rect.startRow + 1, c) && !isBold(target, rect.startRow + 1, c)) secondBold = false
  }
  return detectHeaders(readGrid(target.sheet, sample), { firstRowBold: firstBold, secondRowBold: secondBold })
}

// ------------------------------------------------------------------- writing

let transactionCount = 0

/**
 * Runs `work` so that everything it changes becomes one entry on the undo
 * stack. Univer's undo service merges the items pushed while a group is open
 * (prepending each step's undo mutations, so they replay in reverse), which
 * covers both the mutations applied here and whole Univer commands such as
 * inserting rows, with whatever their interceptors add.
 */
export async function transaction<T>(engine: Engine, unitId: string, work: () => T | Promise<T>): Promise<T> {
  const undoRedo = injectorOf(engine).get(IUndoRedoService)
  const group = undoRedo.beginUndoRedoGroup(unitId, `sheet-tools-${++transactionCount}`, 'append')
  try {
    return await work()
  } finally {
    group.dispose()
  }
}

/** Applies one mutation and records how to undo it. Must run inside `transaction` to merge with its neighbours. */
export function mutate(engine: Engine, unitId: string, redo: IMutationInfo, undo: IMutationInfo): boolean {
  const injector = injectorOf(engine)
  const ok = injector.get(ICommandService).syncExecuteCommand(redo.id, redo.params)
  if (ok) injector.get(IUndoRedoService).pushUndoRedo({ unitID: unitId, undoMutations: [undo], redoMutations: [redo] })
  return !!ok
}

/** Runs one of Univer's own commands (they push their own undo entries, which the open transaction merges). */
export async function runCommand(engine: Engine, id: string, params: object): Promise<boolean> {
  return injectorOf(engine).get(ICommandService).executeCommand(id, params)
}

/**
 * Writes cells. A `null` entry deletes the cell; with `replace`, an entry
 * replaces the cell's style as well as its content instead of merging into it.
 */
export function setCells(engine: Engine, target: Target, cells: CellMatrix, replace = false): boolean {
  if (!Object.keys(cells).length) return true
  const params = { unitId: target.unitId, subUnitId: target.subUnitId, cellValue: cells, ...(replace ? { isOverrideStyle: true } : {}) }
  const undo = injectorOf(engine).invoke((accessor) => SetRangeValuesUndoMutationFactory(accessor, params))
  return mutate(engine, target.unitId, { id: SetRangeValuesMutation.id, params }, { id: SetRangeValuesMutation.id, params: undo })
}

/** A stored cell as a complete replacement: every field is named so nothing of the old cell survives. */
export function wholeCell(cell: Nullable<ICellData>): ICellData | null {
  if (!cell) return null
  const copy: ICellData = { v: cell.v ?? null, t: cell.t ?? null, f: cell.f ?? null, si: cell.si ?? null, p: cell.p ?? null, s: cell.s ?? null }
  if (cell.custom !== undefined) copy.custom = cell.custom
  return copy
}

/** The cell for a plain value. The type is spelled out so text such as "007" is not turned into a number. */
export function valueCell(value: Raw, options: { text?: boolean; format?: string; bold?: boolean } = {}): ICellData | null {
  if (value === null || value === '') return null
  const cell: ICellData = typeof value === 'number'
    ? { v: value, t: 2 }
    : typeof value === 'boolean' ? { v: value ? 1 : 0, t: 3 } : { v: value, t: 1 }
  if (options.text && typeof value !== 'string') (cell.v = String(value), cell.t = 1)
  if (options.format || options.bold) cell.s = { ...(options.format ? { n: { pattern: options.format } } : {}), ...(options.bold ? { bl: 1 } : {}) }
  return cell
}

export function formulaCell(formula: string): ICellData {
  return { f: formula, v: null, t: null }
}

function spansToRanges(sheet: Worksheet, axis: 'row' | 'column', spans: Array<[number, number]>): IRange[] {
  return spans.map(([start, end]) => (axis === 'row'
    ? { startRow: start, endRow: end, startColumn: 0, endColumn: sheet.getColumnCount() - 1 }
    : { startRow: 0, endRow: sheet.getRowCount() - 1, startColumn: start, endColumn: end }))
}

/**
 * Hides or shows whole rows or columns through Univer's hidden state. The undo
 * is the opposite mutation on the same spans, so callers must pass only spans
 * that really change state (visible ones to hide, hidden ones to show).
 */
export function setHidden(engine: Engine, target: Target, axis: 'row' | 'column', spans: Array<[number, number]>, hidden: boolean): boolean {
  if (!spans.length) return true
  const params = { unitId: target.unitId, subUnitId: target.subUnitId, ranges: spansToRanges(target.sheet, axis, spans) }
  const hide = axis === 'row' ? SetRowHiddenMutation : SetColHiddenMutation
  const show = axis === 'row' ? SetRowVisibleMutation : SetColVisibleMutation
  const [redo, undo] = hidden ? [hide, show] : [show, hide]
  return mutate(engine, target.unitId, { id: redo.id, params }, { id: undo.id, params })
}

/** Whether a row or column is hidden by its own hidden flag (not by a filter). */
export function isRawHidden(sheet: Worksheet, axis: 'row' | 'column', index: number): boolean {
  return axis === 'row' ? !sheet.getRowRawVisible(index) : !sheet.getColVisible(index)
}

export function select(engine: Engine, target: Target, rect: Rect): void {
  const range = { ...rect, rangeType: 0 }
  void injectorOf(engine).get(ICommandService).executeCommand(SetSelectionsOperation.id, {
    unitId: target.unitId,
    subUnitId: target.subUnitId,
    selections: [{ range, primary: { ...range, actualRow: rect.startRow, actualColumn: rect.startColumn, isMerged: false, isMergedMainCell: false }, style: null }],
  })
}

export function notify(engine: Engine, text: string, kind: 'success' | 'info' | 'warning' | 'error' = 'info'): void {
  // The message types are an enum whose values are these strings.
  engine.univerAPI.showMessage({ content: text, type: kind as never, duration: kind === 'error' ? 6000 : 4000 })
}

/** Thrown for problems the user can fix; the message is shown as is. */
export class ToolError extends Error {}

export function fail(message: string): never {
  throw new ToolError(message)
}
