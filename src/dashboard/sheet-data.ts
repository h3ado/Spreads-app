/**
 * Reading slicer data from the grid: the rows and headers of a Univer table, of a
 * sheet's AutoFilter range or of a plain range, and one column of it as
 * `ColumnCell`s (src/dashboard/keys.ts). Works on Univer's models directly so it
 * runs headless in tests.
 */
import type { ICellData, Injector, Nullable, Workbook, Worksheet } from '@univerjs/presets'
import { IUniverInstanceService, UniverInstanceType } from '@univerjs/presets'
import { SheetsFilterService } from '@univerjs/sheets-filter'
import { TableManager } from '@univerjs/sheets-table'
import { formatValue, isDatePattern } from '../charts/format'
import type { CellRange } from '../data/pivot/model'
import type { SlicerSource, SlicerTarget } from '../data/pivot/slicers'
import type { ColumnCell } from './keys'
import { findColumn } from './keys'

/** A block of rows with a header row: what a slicer reads and what a target filters. */
export interface Dataset {
  sheetId: string
  /** The header row. */
  headerRow: number
  startColumn: number
  endColumn: number
  /** Data rows, inclusive. `endRow < startRow` when there are none. */
  startRow: number
  endRow: number
  headers: string[]
}

/** Optional services: a headless engine may run without tables or filters. */
function service<T>(injector: Injector, token: unknown): T | null {
  try {
    return injector.get(token as never) as T
  } catch {
    return null
  }
}

export function workbookOf(injector: Injector, unitId: string): Workbook | null {
  return injector.get(IUniverInstanceService).getUnit<Workbook>(unitId, UniverInstanceType.UNIVER_SHEET) ?? null
}

/** The plain text of a cell as Univer's filters compare it (core's extractPureTextFromCell). */
export function cellText(cell: Nullable<ICellData>): string {
  if (!cell) return ''
  const rich = cell.p?.body?.dataStream
  if (rich) return rich.replace(/\r?\n$/, '').replace(/[\r\n]/g, '')
  const v = cell.v
  if (typeof v === 'string') return cell.t === 3 ? v.toUpperCase() : v.replace(/[\r\n]/g, '')
  if (typeof v === 'number') return cell.t === 3 ? (v ? 'TRUE' : 'FALSE') : String(v)
  if (typeof v === 'boolean') return v ? 'TRUE' : 'FALSE'
  return ''
}

export function headerText(cell: Nullable<ICellData>): string {
  return cellText(cell).trim()
}

/** One cell as a slicer sees it. */
export function readCell(sheet: Worksheet, workbook: Workbook, row: number, column: number): ColumnCell {
  // The raw cell holds the value; the cell as shown (after Univer's interceptors, e.g. number formats) is what
  // Univer's own table and AutoFilter filters compare, so its text is the filter text.
  const raw = sheet.getCellRaw(row, column)
  const shown = sheet.getCell(row, column) ?? raw
  const text = cellText(shown)
  const rich = raw?.p?.body?.dataStream
  let value: ColumnCell['value'] = null
  if (rich) value = cellText(raw)
  else if (raw && raw.v !== undefined && raw.v !== null && raw.v !== '') {
    if (raw.t === 3) value = raw.v === true || raw.v === 1 || String(raw.v).toUpperCase() === 'TRUE'
    else if (typeof raw.v === 'number') value = raw.v
    else if (typeof raw.v === 'boolean') value = raw.v
    else if (raw.t === 2 && Number.isFinite(Number(raw.v))) value = Number(raw.v)
    else value = String(raw.v)
  }
  const pattern = typeof value === 'number' ? sheet.getComposedCellStyle(row, column)?.n?.pattern ?? workbook.getStyles().getStyleByCell(raw)?.n?.pattern ?? null : null
  const date = typeof value === 'number' && isDatePattern(pattern)
  const label = typeof value === 'number' ? (pattern ? formatValue(value, pattern) : String(Number(value.toPrecision(12)))) : typeof value === 'boolean' ? (value ? 'TRUE' : 'FALSE') : text
  return { value, date, text, label }
}

function datasetOf(sheet: Worksheet, sheetId: string, area: CellRange): Dataset {
  const headers: string[] = []
  for (let c = area.startColumn; c <= area.endColumn; c++) headers.push(headerText(sheet.getCell(area.startRow, c)) || `Column${c - area.startColumn + 1}`)
  return { sheetId, headerRow: area.startRow, startColumn: area.startColumn, endColumn: area.endColumn, startRow: area.startRow + 1, endRow: area.endRow, headers }
}

/** A Univer table's header and rows. */
export function tableDataset(injector: Injector, unitId: string, tableId: string): Dataset | null {
  const tables = service<TableManager>(injector, TableManager)
  const table = tables?.getTable(unitId, tableId)
  const workbook = workbookOf(injector, unitId)
  const sheetId = table?.getSubunitId()
  const sheet = sheetId ? workbook?.getSheetBySheetId(sheetId) : null
  if (!table || !sheet || !sheetId) return null
  const range = table.getRange()
  const data = datasetOf(sheet, sheetId, range)
  // The table's own column names win over the header cells (they are the same unless edited mid-way).
  data.headers = data.headers.map((header, i) => table.getColumnNameByIndex(i) || header)
  return data
}

export interface TableInfo {
  id: string
  name: string
  sheetId: string
  range: CellRange
}

export function listTables(injector: Injector, unitId: string): TableInfo[] {
  const tables = service<TableManager>(injector, TableManager)
  if (!tables) return []
  return tables.getTableList(unitId).map((info) => ({ id: info.id, name: info.name, sheetId: info.subUnitId, range: { ...info.range } }))
}

/** The AutoFilter range of a sheet, if it has one. */
export function autoFilterRange(injector: Injector, unitId: string, sheetId: string): CellRange | null {
  const filters = service<SheetsFilterService>(injector, SheetsFilterService)
  const range = filters?.getFilterModel(unitId, sheetId)?.getRange()
  return range ? { startRow: range.startRow, endRow: range.endRow, startColumn: range.startColumn, endColumn: range.endColumn } : null
}

export function autoFilterDataset(injector: Injector, unitId: string, sheetId: string): Dataset | null {
  const range = autoFilterRange(injector, unitId, sheetId)
  const sheet = workbookOf(injector, unitId)?.getSheetBySheetId(sheetId)
  return range && sheet ? datasetOf(sheet, sheetId, range) : null
}

export function rangeDataset(injector: Injector, unitId: string, sheetId: string, range: CellRange): Dataset | null {
  const sheet = workbookOf(injector, unitId)?.getSheetBySheetId(sheetId)
  if (!sheet) return null
  // A range written with an AutoFilter may have grown since: follow the filter when it starts at the same corner.
  const filter = autoFilterRange(injector, unitId, sheetId)
  const area = filter && filter.startRow === range.startRow && filter.startColumn === range.startColumn ? filter : range
  return datasetOf(sheet, sheetId, area)
}

/** The rows a sheet-backed slicer source reads, or null for data-table sources. */
export function sourceDataset(injector: Injector, unitId: string, source: SlicerSource): Dataset | null {
  if (source.kind === 'table') return tableDataset(injector, unitId, source.tableId)
  if (source.kind === 'range') return rangeDataset(injector, unitId, source.sheetId, source.range)
  return null
}

/** The rows a table or AutoFilter target filters. */
export function targetDataset(injector: Injector, unitId: string, target: SlicerTarget): Dataset | null {
  if (target.kind === 'table') return tableDataset(injector, unitId, target.tableId)
  if (target.kind === 'range') return autoFilterDataset(injector, unitId, target.sheetId)
  return null
}

/** One column of a dataset, by header name; null when the dataset has no such column. */
export function readColumn(injector: Injector, unitId: string, data: Dataset, column: string): { index: number; cells: ColumnCell[] } | null {
  const index = findColumn(data.headers, column)
  const workbook = workbookOf(injector, unitId)
  const sheet = workbook?.getSheetBySheetId(data.sheetId)
  if (index < 0 || !sheet || !workbook) return null
  const cells: ColumnCell[] = []
  for (let r = data.startRow; r <= data.endRow; r++) cells.push(readCell(sheet, workbook, r, data.startColumn + index))
  return { index, cells }
}

/**
 * The block of data around a cell or selection that a slicer would read: a table
 * that contains it, else the sheet's AutoFilter, else the selection itself when it
 * has more than one row, else the filled region around the cell (Excel's "current region").
 */
export function datasetAt(injector: Injector, unitId: string, sheetId: string, selection: CellRange): { source: SlicerSource; data: Dataset } | null {
  const inside = (outer: CellRange, row: number, column: number) => row >= outer.startRow && row <= outer.endRow && column >= outer.startColumn && column <= outer.endColumn
  for (const table of listTables(injector, unitId)) {
    if (table.sheetId === sheetId && inside(table.range, selection.startRow, selection.startColumn)) {
      const data = tableDataset(injector, unitId, table.id)
      if (data) return { source: { kind: 'table', tableId: table.id }, data }
    }
  }
  const filter = autoFilterRange(injector, unitId, sheetId)
  if (filter && inside(filter, selection.startRow, selection.startColumn)) {
    const data = autoFilterDataset(injector, unitId, sheetId)
    if (data) return { source: { kind: 'range', sheetId, range: filter }, data }
  }
  const sheet = workbookOf(injector, unitId)?.getSheetBySheetId(sheetId)
  if (!sheet) return null
  const area = selection.endRow > selection.startRow ? selection : currentRegion(sheet, selection.startRow, selection.startColumn)
  if (!area || area.endRow <= area.startRow) return null
  return { source: { kind: 'range', sheetId, range: area }, data: datasetOf(sheet, sheetId, area) }
}

/** The rectangle of filled cells around a cell, bounded by empty rows and columns (capped). */
export function currentRegion(sheet: Worksheet, row: number, column: number): CellRange | null {
  const filled = (r: number, c: number) => r >= 0 && c >= 0 && cellText(sheet.getCell(r, c)) !== ''
  if (!filled(row, column)) return null
  const area = { startRow: row, endRow: row, startColumn: column, endColumn: column }
  const rowFilled = (r: number) => {
    for (let c = area.startColumn; c <= area.endColumn; c++) if (filled(r, c)) return true
    return false
  }
  const columnFilled = (c: number) => {
    for (let r = area.startRow; r <= area.endRow; r++) if (filled(r, c)) return true
    return false
  }
  for (let guard = 0, grew = true; grew && guard < 200; guard++) {
    grew = false
    if (area.startRow > 0 && rowFilled(area.startRow - 1)) { area.startRow -= 1; grew = true }
    if (area.endRow < 100_000 && rowFilled(area.endRow + 1)) {
      // Rows grow fast: jump down while the column below is filled.
      while (area.endRow < 100_000 && rowFilled(area.endRow + 1)) area.endRow += 1
      grew = true
    }
    if (area.startColumn > 0 && columnFilled(area.startColumn - 1)) { area.startColumn -= 1; grew = true }
    if (area.endColumn < 500 && columnFilled(area.endColumn + 1)) { area.endColumn += 1; grew = true }
  }
  return area
}
