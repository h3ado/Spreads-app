/**
 * What the audit tools need from the live workbook on the UI thread: where the
 * user is, what a cell holds, selecting and jumping. Everything here follows
 * the active workbook at the moment of the call; nothing is captured.
 */
import { SetSelectionsOperation } from '@univerjs/preset-sheets-core'
import type { FUniver, ICellData, Injector, Nullable, Univer, Workbook, Worksheet } from '@univerjs/presets'
import { ICommandService } from '@univerjs/presets'
import { FormulaDataModel } from '@univerjs/engine-formula'
import { formatRef, type RangeRef, type SheetInfo } from '../whatif/refs'
import type { GraphCell, GraphRange } from './graph'

export interface Engine {
  univer: Univer
  univerAPI: FUniver
}

export interface ActiveCell extends GraphCell {
  unitId: string
}

export type Value = string | number | boolean | null

const ERRORS = new Set(['#NULL!', '#DIV/0!', '#VALUE!', '#REF!', '#NAME?', '#NUM!', '#N/A', '#SPILL!', '#CALC!', '#GETTING_DATA', '#CYCLE!', '#CONNECT!', '#BLOCKED!', '#FIELD!', '#UNKNOWN!', '#ERROR!'])
/** Univer's cell types. */
export const CELL_TEXT = 1
export const CELL_NUMBER = 2
export const CELL_BOOLEAN = 3
export const CELL_FORCE_TEXT = 4

export const isErrorText = (value: unknown): value is string => typeof value === 'string' && value.startsWith('#') && ERRORS.has(value.toUpperCase())

export function workbookOf(engine: Engine, unitId?: string): Workbook | null {
  const fWorkbook = unitId ? engine.univerAPI.getWorkbook(unitId) : engine.univerAPI.getActiveWorkbook()
  return fWorkbook?.getWorkbook() ?? null
}

export function sheetsOf(engine: Engine, unitId?: string): SheetInfo[] {
  return workbookOf(engine, unitId)?.getSheets().map((sheet) => ({ id: sheet.getSheetId(), name: sheet.getName() })) ?? []
}

export function sheetName(engine: Engine, sheetId: string, unitId?: string): string {
  return workbookOf(engine, unitId)?.getSheetBySheetId(sheetId)?.getName() ?? ''
}

/** The cell with the cursor, on the sheet in view. */
export function activeCell(engine: Engine): ActiveCell | null {
  const fWorkbook = engine.univerAPI.getActiveWorkbook()
  const fSheet = fWorkbook?.getActiveSheet()
  if (!fWorkbook || !fSheet) return null
  const selection = fSheet.getSelection()
  const cell = selection?.getCurrentCell()
  const range = fWorkbook.getActiveRange()?.getRange()
  const row = cell?.actualRow ?? range?.startRow
  const column = cell?.actualColumn ?? range?.startColumn
  if (row === undefined || column === undefined) return null
  return { unitId: fWorkbook.getId(), sheetId: fSheet.getSheetId(), row, column }
}

/** Every selected range on the sheet in view. */
export function selectedRanges(engine: Engine): GraphRange[] {
  const fSheet = engine.univerAPI.getActiveWorkbook()?.getActiveSheet()
  if (!fSheet) return []
  const sheetId = fSheet.getSheetId()
  const ranges = fSheet.getSelection()?.getActiveRangeList() ?? []
  return ranges.map((fRange) => {
    const { startRow, endRow, startColumn, endColumn } = fRange.getRange()
    return { sheetId, startRow, endRow, startColumn, endColumn }
  })
}

export function worksheetOf(engine: Engine, sheetId: string, unitId?: string): Worksheet | null {
  return workbookOf(engine, unitId)?.getSheetBySheetId(sheetId) ?? null
}

/** The stored cell, as saved: value, formula, type. Never the display text. */
export function rawCell(engine: Engine, cell: GraphCell, unitId?: string): Nullable<ICellData> {
  return worksheetOf(engine, cell.sheetId, unitId)?.getCellRaw(cell.row, cell.column)
}

type SpillCells = Record<string, Record<string, Record<number, Record<number, Nullable<ICellData>>> | undefined> | undefined>

export function injectorOf(engine: Engine): Injector {
  return engine.univer.__getInjector()
}

/**
 * The calculated value at full precision. A cell inside a spill holds nothing itself; its value
 * lives with the array formula in the engine. Booleans come back as booleans, empty as null.
 */
export function valueOf(engine: Engine, cell: GraphCell, unitId = engine.univerAPI.getActiveWorkbook()?.getId()): Value {
  let data = rawCell(engine, cell, unitId)
  if ((data?.v === undefined || data.v === null || data.v === '') && unitId) {
    const spilled = (injectorOf(engine).get(FormulaDataModel).getArrayFormulaCellData() as SpillCells)[unitId]?.[cell.sheetId]?.[cell.row]?.[cell.column]
    if (spilled) data = spilled
  }
  const v = data?.v
  if (v === undefined || v === null || v === '') return null
  if (data?.t === CELL_BOOLEAN) return v === 1 || v === true || v === 'TRUE'
  return v as Value
}

/** The formula text of a cell, also when it shares a filled formula; null for a constant. */
export function formulaOf(engine: Engine, cell: GraphCell, unitId?: string): string | null {
  const data = rawCell(engine, cell, unitId)
  if (!data) return null
  if (typeof data.f === 'string' && data.f.startsWith('=')) return data.f
  if (data.si == null) return null
  const fWorkbook = unitId ? engine.univerAPI.getWorkbook(unitId) : engine.univerAPI.getActiveWorkbook()
  const formula = fWorkbook?.getSheetBySheetId(cell.sheetId)?.getRange(cell.row, cell.column).getFormula()
  return formula && formula.startsWith('=') ? formula : null
}

/** `B3`, or `Sheet2!B3` when it is not on `currentSheetId`. */
export function cellLabel(engine: Engine, cell: GraphCell, currentSheetId?: string, absolute = false): string {
  return rangeLabel(engine, { sheetId: cell.sheetId, startRow: cell.row, endRow: cell.row, startColumn: cell.column, endColumn: cell.column }, currentSheetId, absolute)
}

export function rangeLabel(engine: Engine, range: GraphRange | RangeRef, currentSheetId?: string, absolute = false): string {
  return formatRef(range, sheetsOf(engine), currentSheetId, absolute)
}

/**
 * Selects ranges (the first one holds the active cell), switching sheet if they are elsewhere,
 * and scrolls the first into view. Selection is view state: an operation, not a mutation.
 */
export function selectRanges(engine: Engine, ranges: GraphRange[], options: { scroll?: boolean; active?: GraphCell } = {}): boolean {
  const fWorkbook = engine.univerAPI.getActiveWorkbook()
  if (!fWorkbook || !ranges.length) return false
  const sheetId = ranges[0].sheetId
  const fSheet = fWorkbook.getSheetBySheetId(sheetId)
  if (!fSheet) return false
  if (fWorkbook.getActiveSheet()?.getSheetId() !== sheetId) fWorkbook.setActiveSheet(fSheet)
  const sheet = fSheet.getSheet()
  const selections = ranges.filter((range) => range.sheetId === sheetId).map((range, index) => {
    const box = {
      startRow: range.startRow,
      endRow: Math.min(range.endRow, sheet.getRowCount() - 1),
      startColumn: range.startColumn,
      endColumn: Math.min(range.endColumn, sheet.getColumnCount() - 1),
      rangeType: 0,
    }
    // The active cell: the one asked for when it is inside the first range, else the range's top-left cell.
    const { active } = options
    const inside = index === 0 && !!active && active.sheetId === sheetId && active.row >= box.startRow && active.row <= box.endRow && active.column >= box.startColumn && active.column <= box.endColumn
    const row = inside ? active.row : box.startRow
    const column = inside ? active.column : box.startColumn
    return {
      range: box,
      // Univer wants a primary cell on every selection; only the last one in the list is the active cell.
      primary: { ...box, startRow: row, endRow: row, startColumn: column, endColumn: column, actualRow: row, actualColumn: column, isMerged: false, isMergedMainCell: false },
      style: null,
      index,
    }
  })
  // The active cell is the primary of the last selection; put the first range last so it is the one.
  selections.push(selections.shift()!)
  injectorOf(engine).get(ICommandService).syncExecuteCommand(SetSelectionsOperation.id, {
    unitId: fWorkbook.getId(),
    subUnitId: sheetId,
    selections: selections.map(({ range, primary, style }) => ({ range, primary, style })),
  })
  if (options.scroll !== false) scrollIntoView(engine, ranges[0])
  return true
}

/** Scrolls so the top-left cell of a range is visible, unless it already is. */
export function scrollIntoView(engine: Engine, range: GraphRange): void {
  const fSheet = engine.univerAPI.getActiveWorkbook()?.getActiveSheet()
  if (!fSheet || fSheet.getSheetId() !== range.sheetId) return
  const visible = fSheet.getVisibleRange()
  const freeze = fSheet.getFreeze()
  const frozen = (freeze.ySplit > 0 && range.startRow < freeze.startRow) || (freeze.xSplit > 0 && range.startColumn < freeze.startColumn)
  // The last visible row and column are usually cut off, so they do not count as in view.
  const inView = visible && range.startRow >= visible.startRow && range.startRow < visible.endRow
    && range.startColumn >= visible.startColumn && range.startColumn < visible.endColumn
  if (inView || frozen) return
  fSheet.scrollToCell(Math.max(0, range.startRow - 3), Math.max(0, range.startColumn - 1))
}

export function goTo(engine: Engine, cell: GraphCell): boolean {
  return selectRanges(engine, [{ sheetId: cell.sheetId, startRow: cell.row, endRow: cell.row, startColumn: cell.column, endColumn: cell.column }])
}

export function notify(engine: Engine, text: string, kind: 'success' | 'info' | 'warning' | 'error' = 'info'): void {
  // The message types are an enum whose values are these strings.
  engine.univerAPI.showMessage({ content: text, type: kind as never, duration: kind === 'error' ? 6000 : 4000 })
}

/** Hands keyboard focus back to the grid, e.g. after a dialog closes. */
export function focusGrid(engine: Engine): void {
  try {
    engine.univerAPI.getActiveWorkbook()?.getActiveRange()?.activate()
  } catch {
    // Nothing selected: there is nothing to return focus to.
  }
}

/** How a value reads in a list: numbers without binary noise, booleans and errors as Excel shows them. */
export function displayValue(value: Value): string {
  if (value === null) return ''
  if (typeof value === 'boolean') return value ? 'TRUE' : 'FALSE'
  if (typeof value === 'number') {
    if (!Number.isFinite(value)) return String(value)
    const rounded = Number(value.toPrecision(15))
    return Math.abs(rounded) >= 1e15 || (Math.abs(rounded) < 1e-9 && rounded !== 0) ? rounded.toExponential(9).replace(/\.?0+e/, 'e') : String(rounded)
  }
  return value
}
