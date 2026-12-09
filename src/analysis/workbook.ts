/**
 * Workbook access shared by Solver and the ToolPak: reading ranges at full
 * precision, finding the labels Excel uses in report "Name" columns, and
 * writing a tool's grid into a range or a new sheet as one undoable step.
 * No UI; works the same against the headless engine in tests.
 */
import type { FUniver, ICellData, Injector, IObjectMatrixPrimitiveType, Nullable } from '@univerjs/presets'
import { ICommandService } from '@univerjs/presets'
import { InsertSheetCommand, SetRangeValuesCommand } from '@univerjs/sheets'
import { readSpills } from '../functions/spills'
import { cellOfValue, type CellRange, type CellRef, type CellValue, parseRef, type RangeRef, type SheetInfo, valueOfCell } from '../whatif/refs'
import type { Grid, Style } from './toolpak/grid'

/** A problem the user can fix: shown as is, never logged as a failure. */
export class AnalysisError extends Error {}

type CellMatrix = IObjectMatrixPrimitiveType<Nullable<ICellData>>

const ERROR_FORMULAS: Record<string, string> = { '#N/A': '=NA()', '#DIV/0!': '=1/0', '#NUM!': '=SQRT(-1)' }

export class WorkbookAccess {
  readonly injector: Injector
  readonly commands: ICommandService

  constructor(readonly api: FUniver) {
    this.injector = (api as unknown as { _injector: Injector })._injector
    this.commands = this.injector.get(ICommandService)
  }

  activeUnitId(): string {
    const id = this.api.getActiveWorkbook()?.getId()
    if (!id) throw new AnalysisError('No workbook is open.')
    return id
  }

  workbook(unitId: string) {
    const workbook = this.api.getWorkbook(unitId)
    if (!workbook) throw new AnalysisError('The workbook is no longer open.')
    return workbook
  }

  sheet(unitId: string, sheetId: string) {
    const sheet = this.workbook(unitId).getWorkbook().getSheetBySheetId(sheetId)
    if (!sheet) throw new AnalysisError('The sheet no longer exists.')
    return sheet
  }

  sheets(unitId = this.activeUnitId()): SheetInfo[] {
    return this.workbook(unitId).getWorkbook().getSheets().map((sheet) => ({ id: sheet.getSheetId(), name: sheet.getName() }))
  }

  activeSheetId(unitId = this.activeUnitId()): string {
    return this.workbook(unitId).getActiveSheet().getSheetId()
  }

  sheetName(unitId: string, sheetId: string): string {
    return this.sheets(unitId).find((sheet) => sheet.id === sheetId)?.name ?? ''
  }

  raw(unitId: string, cell: CellRef): Nullable<ICellData> {
    return this.sheet(unitId, cell.sheetId).getCellRaw(cell.row, cell.column)
  }

  /** The cell's value at full precision; cells a dynamic array spills into included. */
  value(unitId: string, cell: CellRef): CellValue {
    const stored = valueOfCell(this.raw(unitId, cell))
    if (stored !== null) return stored
    return valueOfCell(readSpills(this.api, unitId)[cell.sheetId]?.cells[cell.row]?.[cell.column])
  }

  hasFormula(unitId: string, cell: CellRef): boolean {
    const stored = this.raw(unitId, cell)
    return !!(stored?.f || stored?.si)
  }

  formula(unitId: string, cell: CellRef): string | null {
    const stored = this.raw(unitId, cell)
    return typeof stored?.f === 'string' && stored.f ? stored.f : null
  }

  /** Parses reference text; `what` names the field in the message when it is not a reference. */
  range(text: string, unitId: string, sheetId: string, what: string): RangeRef {
    const range = parseRef(text, this.sheets(unitId), sheetId)
    if (!range) throw new AnalysisError(`${what}: "${text}" is not a valid reference.`)
    const sheet = this.sheet(unitId, range.sheetId)
    if (range.endRow >= sheet.getRowCount() || range.endColumn >= sheet.getColumnCount()) throw new AnalysisError(`${what}: the reference is outside the sheet.`)
    return range
  }

  /** Values of a range, row by row. */
  read(unitId: string, range: RangeRef): CellValue[][] {
    const rows: CellValue[][] = []
    for (let row = range.startRow; row <= range.endRow; row++) {
      const line: CellValue[] = []
      for (let column = range.startColumn; column <= range.endColumn; column++) line.push(this.value(unitId, { sheetId: range.sheetId, row, column }))
      rows.push(line)
    }
    return rows
  }

  /** Whether any cell of the range holds something. */
  occupied(unitId: string, range: RangeRef): boolean {
    const sheet = this.sheet(unitId, range.sheetId)
    for (let row = range.startRow; row <= range.endRow; row++) {
      for (let column = range.startColumn; column <= range.endColumn; column++) {
        const cell = sheet.getCellRaw(row, column)
        if (cell && (valueOfCell(cell) !== null || cell.f || cell.si)) return true
      }
    }
    return false
  }

  /**
   * The label Excel shows in a report's Name column: the nearest text to the left of the cell
   * in its row, followed by the nearest text above it in its column.
   */
  label(unitId: string, cell: CellRef): string {
    const sheet = this.sheet(unitId, cell.sheetId)
    const text = (row: number, column: number) => {
      const value = valueOfCell(sheet.getCellRaw(row, column))
      return typeof value === 'string' && value.trim() ? value.trim() : null
    }
    let left: string | null = null
    for (let column = cell.column - 1; column >= 0 && !left; column--) left = text(cell.row, column)
    let above: string | null = null
    for (let row = cell.row - 1; row >= 0 && !above; row--) above = text(row, cell.column)
    return [left, above].filter(Boolean).join(' ')
  }

  /** Writes values into cells as one undoable edit. `cells` may be scattered. */
  writeValues(unitId: string, sheetId: string, cells: Array<{ row: number; column: number; value: CellValue }>): boolean {
    if (!cells.length) return true
    const value: CellMatrix = {}
    for (const { row, column, value: v } of cells) (value[row] ??= {})[column] = { ...cellOfValue(v), f: null, si: null }
    return this.commands.syncExecuteCommand(SetRangeValuesCommand.id, { unitId, subUnitId: sheetId, range: bounds(cells), value })
  }

  /** Writes formulas or values (text starting with "=" is a formula) into cells as one undoable edit. */
  writeCells(unitId: string, sheetId: string, cells: Array<{ row: number; column: number; value: CellValue }>): boolean {
    const value: CellMatrix = {}
    for (const { row, column, value: v } of cells) {
      ;(value[row] ??= {})[column] = typeof v === 'string' && v.startsWith('=') ? { f: v, v: null } : { ...cellOfValue(v), f: null, si: null }
    }
    return this.commands.syncExecuteCommand(SetRangeValuesCommand.id, { unitId, subUnitId: sheetId, range: bounds(cells), value })
  }

  /** Writes a grid with its top-left cell at `at`: one undoable edit. */
  writeGrid(unitId: string, sheetId: string, at: { row: number; column: number }, grid: Grid): boolean {
    const value = gridCells(grid, at)
    const sheet = this.sheet(unitId, sheetId)
    if (at.row + grid.rows > sheet.getRowCount() || at.column + grid.columns > sheet.getColumnCount()) {
      throw new AnalysisError('The output does not fit on the sheet from that cell.')
    }
    const range = { startRow: at.row, endRow: at.row + Math.max(grid.rows, 1) - 1, startColumn: at.column, endColumn: at.column + Math.max(grid.columns, 1) - 1 }
    return this.commands.syncExecuteCommand(SetRangeValuesCommand.id, { unitId, subUnitId: sheetId, range, value })
  }

  /** Adds a sheet holding `grid` (from A1) as one undoable step and returns its id. Placed after `afterIndex` (default: last). */
  insertSheet(unitId: string, baseName: string, grid: Grid, options: { index?: number; widths?: number[]; origin?: { row: number; column: number } } = {}): string {
    const names = new Set(this.sheets(unitId).map((sheet) => sheet.name.toLowerCase()))
    let name = baseName.slice(0, 31)
    for (let n = 2; names.has(name.toLowerCase()); n++) name = `${baseName.slice(0, 27)} ${n}`
    const id = `sheet-${Date.now().toString(36)}${Math.random().toString(36).slice(2, 8)}`
    const origin = options.origin ?? { row: 0, column: 0 }
    const cellData = gridCells(grid, origin)
    const columnData: Record<number, { w: number }> = {}
    ;(options.widths ?? defaultWidths(grid, origin.column)).forEach((w, i) => { if (w) columnData[i] = { w } })
    const done = this.commands.syncExecuteCommand(InsertSheetCommand.id, {
      unitId,
      index: options.index ?? this.sheets(unitId).length,
      sheet: {
        id, name, cellData, columnData,
        rowCount: Math.max(origin.row + grid.rows + 50, 1000),
        columnCount: Math.max(origin.column + grid.columns + 6, 26),
      },
    })
    if (!done) throw new AnalysisError('The sheet could not be created.')
    return id
  }
}

function bounds(cells: Array<{ row: number; column: number }>): CellRange {
  return {
    startRow: Math.min(...cells.map((c) => c.row)),
    endRow: Math.max(...cells.map((c) => c.row)),
    startColumn: Math.min(...cells.map((c) => c.column)),
    endColumn: Math.max(...cells.map((c) => c.column)),
  }
}

/** Column widths that fit the text of a grid (pixels), after `offset` columns of default width. */
function defaultWidths(grid: Grid, offset: number): number[] {
  const widths: number[] = new Array(offset).fill(0)
  for (let c = 0; c < grid.columns; c++) {
    let longest = 6
    for (let r = 0; r < grid.rows; r++) {
      const cell = grid.get(r, c)
      const value = cell?.error ?? cell?.value
      if (value === null || value === undefined) continue
      // Long titles (one cell spanning across) should not widen their column.
      const text = typeof value === 'number' ? String(Number(value.toPrecision(10))) : String(value)
      if (text.length <= 40) longest = Math.max(longest, text.length)
    }
    widths.push(Math.min(260, Math.max(72, Math.round(longest * 7.2 + 14))))
  }
  return widths
}

const THIN = { s: 1, cl: { rgb: '#000000' } }

function styleOf(style: Style | undefined): ICellData['s'] | undefined {
  if (!style) return undefined
  const s: Record<string, unknown> = {}
  if (style.italic) s.it = 1
  if (style.bold) s.bl = 1
  if (style.center) s.ht = 2
  if (style.format) s.n = { pattern: style.format }
  if (style.top || style.bottom) s.bd = { ...(style.top ? { t: THIN } : {}), ...(style.bottom ? { b: THIN } : {}) }
  return Object.keys(s).length ? (s as ICellData['s']) : undefined
}

/** A grid as Univer cell data, its top-left at `at`. */
export function gridCells(grid: Grid, at: { row: number; column: number }): CellMatrix {
  const out: CellMatrix = {}
  for (let r = 0; r < grid.rows; r++) {
    for (let c = 0; c < grid.columns; c++) {
      const cell = grid.get(r, c)
      const target: ICellData = cell?.error
        ? { f: ERROR_FORMULAS[cell.error] ?? '=NA()', v: null }
        : { ...cellOfValue(cell?.value ?? null), f: null, si: null }
      const s = styleOf(cell?.style)
      if (s) target.s = s
      ;(out[at.row + r] ??= {})[at.column + c] = target
    }
  }
  return out
}
