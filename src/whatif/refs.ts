/**
 * Cell and range references as the what-if tools use them: zero-based
 * coordinates plus the id of the sheet, and the `Sheet1!$B$5` text people type
 * into the dialogs. Pure functions.
 */
import { columnName, parseRange } from '../io/a1'

export type CellValue = number | string | boolean | null

export interface CellRef {
  sheetId: string
  row: number
  column: number
}

export interface CellRange {
  startRow: number
  endRow: number
  startColumn: number
  endColumn: number
}

export interface RangeRef extends CellRange {
  sheetId: string
}

export interface SheetInfo {
  id: string
  name: string
}

/** Univer's cell type for booleans, which it stores as 0/1. */
const BOOLEAN_CELL = 3

/** The plain value of a stored cell (`{ v, t }`). Empty cells and empty text are null. */
export function valueOfCell(cell: { v?: unknown; t?: unknown } | null | undefined | void): CellValue {
  const v = cell?.v
  if (v === undefined || v === null || v === '') return null
  if (cell?.t === BOOLEAN_CELL) return v === 1 || v === true || v === 'TRUE'
  return v as CellValue
}

/** The stored form of a plain value, for writing into a cell. */
export function cellOfValue(value: CellValue): { v: string | number | null; t?: number } {
  if (value === null || value === '') return { v: null }
  if (typeof value === 'boolean') return { v: value ? 1 : 0, t: BOOLEAN_CELL }
  return { v: value, t: typeof value === 'number' ? 2 : 1 }
}

export const cellKey = (cell: CellRef): string => `${cell.sheetId}!${cell.row},${cell.column}`

export const sameCell = (a: CellRef, b: CellRef): boolean => a.sheetId === b.sheetId && a.row === b.row && a.column === b.column

export const isSingleCell = (range: CellRange): boolean => range.startRow === range.endRow && range.startColumn === range.endColumn

export function rangeContains(range: RangeRef, cell: CellRef): boolean {
  return range.sheetId === cell.sheetId
    && cell.row >= range.startRow && cell.row <= range.endRow
    && cell.column >= range.startColumn && cell.column <= range.endColumn
}

export function rangesOverlap(a: RangeRef, b: RangeRef): boolean {
  return a.sheetId === b.sheetId
    && a.startRow <= b.endRow && b.startRow <= a.endRow
    && a.startColumn <= b.endColumn && b.startColumn <= a.endColumn
}

/** Sheet names need quotes in a reference unless they are plain words. */
export function quoteSheetName(name: string): string {
  return /^[A-Za-z_][A-Za-z0-9_.]*$/.test(name) ? name : `'${name.replace(/'/g, "''")}'`
}

/** `B5` or `$B$5`. */
export function cellName(cell: { row: number; column: number }, absolute = false): string {
  const dollar = absolute ? '$' : ''
  return `${dollar}${columnName(cell.column)}${dollar}${cell.row + 1}`
}

export function rangeText(range: CellRange, absolute = false): string {
  const a = cellName({ row: range.startRow, column: range.startColumn }, absolute)
  const b = cellName({ row: range.endRow, column: range.endColumn }, absolute)
  return a === b ? a : `${a}:${b}`
}

/** Reference text for a dialog field: the sheet name is left out when it is the sheet in view. */
export function formatRef(range: RangeRef, sheets: SheetInfo[], currentSheetId?: string, absolute = true): string {
  const text = rangeText(range, absolute)
  if (range.sheetId === currentSheetId) return text
  const sheet = sheets.find((s) => s.id === range.sheetId)
  return sheet ? `${quoteSheetName(sheet.name)}!${text}` : text
}

export const cellRange = (cell: CellRef): RangeRef => ({
  sheetId: cell.sheetId, startRow: cell.row, endRow: cell.row, startColumn: cell.column, endColumn: cell.column,
})

/**
 * Reads `B5`, `$B$5:$C$9`, `Sheet2!A1` or `'My sheet'!A1:B2` (a leading `=` is ignored).
 * A reference without a sheet name is on `currentSheetId`. `null` when the text is not a reference
 * or names a sheet that does not exist.
 */
export function parseRef(text: string, sheets: SheetInfo[], currentSheetId: string): RangeRef | null {
  let rest = text.trim().replace(/^=/, '').trim()
  let sheetId = currentSheetId
  const bang = rest.lastIndexOf('!')
  if (bang >= 0) {
    let name = rest.slice(0, bang).trim()
    rest = rest.slice(bang + 1)
    if (name.startsWith("'") && name.endsWith("'") && name.length >= 2) name = name.slice(1, -1).replace(/''/g, "'")
    const sheet = sheets.find((s) => s.name.toLowerCase() === name.toLowerCase())
    if (!sheet) return null
    sheetId = sheet.id
  }
  if (!rest || rest.split(':').length > 2) return null
  const range = parseRange(rest)
  return range && { sheetId, ...range }
}

/** Like `parseRef`, for fields that take exactly one cell. */
export function parseCellRef(text: string, sheets: SheetInfo[], currentSheetId: string): CellRef | null {
  const range = parseRef(text, sheets, currentSheetId)
  return range && isSingleCell(range) ? { sheetId: range.sheetId, row: range.startRow, column: range.startColumn } : null
}

/** Several references separated by commas or semicolons, each a cell or a range, flattened to cells. */
export function parseCellList(text: string, sheets: SheetInfo[], currentSheetId: string, limit = 1000): CellRef[] | null {
  const cells: CellRef[] = []
  const seen = new Set<string>()
  for (const part of text.split(/[,;]/)) {
    if (!part.trim()) continue
    const range = parseRef(part, sheets, currentSheetId)
    if (!range) return null
    for (let row = range.startRow; row <= range.endRow; row++) {
      for (let column = range.startColumn; column <= range.endColumn; column++) {
        const cell = { sheetId: range.sheetId, row, column }
        if (seen.has(cellKey(cell))) continue
        seen.add(cellKey(cell))
        cells.push(cell)
        if (cells.length > limit) return cells
      }
    }
  }
  return cells
}

/** What a typed value means as a cell constant: a number when it reads as one, TRUE/FALSE, otherwise text. */
export function parseConstant(text: string): CellValue {
  const trimmed = text.trim()
  if (trimmed === '') return null
  if (/^(true|false)$/i.test(trimmed)) return trimmed.toLowerCase() === 'true'
  const percent = /^(-?[\d.,]+)\s*%$/.exec(trimmed)
  const plain = (percent ? percent[1] : trimmed).replace(/,(?=\d{3}(\D|$))/g, '')
  if (/^[-+]?(\d+\.?\d*|\.\d+)([eE][-+]?\d+)?$/.test(plain)) return percent ? Number(plain) / 100 : Number(plain)
  return text
}
