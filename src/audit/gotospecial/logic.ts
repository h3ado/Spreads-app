/**
 * Go To Special: which cells a choice selects. Pure functions over a read-only
 * view of the sheet; the result is a list of rectangles (a multi-range
 * selection), built by merging the matching cells into as few as possible.
 */
import { toRelativeForm } from '../formula/parse'

export interface Rect {
  startRow: number
  endRow: number
  startColumn: number
  endColumn: number
}

export type Scalar = string | number | boolean | null

export interface SpecialCell {
  value: Scalar
  formula: string | null
}

export interface SpecialSheet {
  rowCount: number
  columnCount: number
  cell(row: number, column: number): SpecialCell | null
  rowVisible(row: number): boolean
  columnVisible(column: number): boolean
  /** Bottom-right corner of the cells that hold anything; null for an empty sheet. */
  used(): { endRow: number; endColumn: number } | null
}

export interface ValueTypes {
  numbers: boolean
  text: boolean
  logicals: boolean
  errors: boolean
}

export const ALL_TYPES: ValueTypes = { numbers: true, text: true, logicals: true, errors: true }

export type SpecialKind =
  | 'formulas' | 'constants' | 'blanks' | 'currentRegion' | 'rowDifferences' | 'columnDifferences' | 'lastCell' | 'visibleCells'

const isErrorValue = (value: Scalar) => typeof value === 'string' && /^#(NULL!|DIV\/0!|VALUE!|REF!|NAME\?|NUM!|N\/A|SPILL!|CALC!|GETTING_DATA|CYCLE!)$/i.test(value)

function typeMatches(value: Scalar, types: ValueTypes): boolean {
  if (typeof value === 'number') return types.numbers
  if (typeof value === 'boolean') return types.logicals
  if (isErrorValue(value)) return types.errors
  if (typeof value === 'string') return types.text
  // A formula that returns nothing (an empty string, a reference to a blank cell) counts as text, as in Excel.
  return types.text
}

const isEmpty = (cell: SpecialCell | null) => !cell || ((cell.value === null || cell.value === '') && !cell.formula)

/**
 * Merges cells into rectangles: runs along each row first, then runs that repeat on the
 * following rows are stacked. `cells` must be in reading order (row by row, left to right).
 */
export function mergeCells(cells: Array<[number, number]>): Rect[] {
  const runs: Rect[] = []
  for (const [row, column] of cells) {
    const last = runs[runs.length - 1]
    if (last && last.startRow === row && last.endColumn + 1 === column) last.endColumn = column
    else runs.push({ startRow: row, endRow: row, startColumn: column, endColumn: column })
  }
  const out: Rect[] = []
  /** Open rectangles by their column span, so a run on the next row can extend one. */
  const open = new Map<string, Rect>()
  for (const run of runs) {
    const key = `${run.startColumn}:${run.endColumn}`
    const above = open.get(key)
    if (above && above.endRow + 1 === run.startRow) above.endRow = run.startRow
    else {
      out.push(run)
      open.set(key, run)
    }
  }
  return out
}

/** The area Excel searches: the selection, or the whole used range when a single cell is selected. */
export function searchArea(sheet: SpecialSheet, selection: Rect[]): Rect[] {
  const used = sheet.used()
  if (!used) return []
  const single = selection.length === 1 && selection[0].startRow === selection[0].endRow && selection[0].startColumn === selection[0].endColumn
  if (single || !selection.length) return [{ startRow: 0, endRow: used.endRow, startColumn: 0, endColumn: used.endColumn }]
  // Nothing beyond the used range can match anything but "blanks", and Excel stops there for blanks too.
  return selection.flatMap((rect) => {
    const clipped = { startRow: rect.startRow, endRow: Math.min(rect.endRow, used.endRow), startColumn: rect.startColumn, endColumn: Math.min(rect.endColumn, used.endColumn) }
    return clipped.startRow <= clipped.endRow && clipped.startColumn <= clipped.endColumn ? [clipped] : []
  })
}

function collect(area: Rect[], test: (row: number, column: number) => boolean): Rect[] {
  const seen = new Set<number>()
  const cells: Array<[number, number]> = []
  for (const rect of area) {
    for (let row = rect.startRow; row <= rect.endRow; row++) {
      for (let column = rect.startColumn; column <= rect.endColumn; column++) {
        const key = row * 16384 + column
        if (seen.has(key) || !test(row, column)) continue
        seen.add(key)
        cells.push([row, column])
      }
    }
  }
  cells.sort((a, b) => a[0] - b[0] || a[1] - b[1])
  return mergeCells(cells)
}

/** The block of cells around `cell` bounded by empty rows and columns (Ctrl+A / Ctrl+Shift+*). */
export function currentRegion(sheet: SpecialSheet, cell: { row: number; column: number }): Rect {
  const region = { startRow: cell.row, endRow: cell.row, startColumn: cell.column, endColumn: cell.column }
  const filled = (row: number, column: number) => !isEmpty(sheet.cell(row, column))
  const used = sheet.used()
  if (!used) return region
  const maxRow = Math.min(sheet.rowCount - 1, used.endRow + 1)
  const maxColumn = Math.min(sheet.columnCount - 1, used.endColumn + 1)
  for (let grew = true; grew;) {
    grew = false
    const rowHas = (row: number) => {
      for (let c = Math.max(0, region.startColumn - 1); c <= Math.min(maxColumn, region.endColumn + 1); c++) if (filled(row, c)) return true
      return false
    }
    const columnHas = (column: number) => {
      for (let r = Math.max(0, region.startRow - 1); r <= Math.min(maxRow, region.endRow + 1); r++) if (filled(r, column)) return true
      return false
    }
    if (region.startRow > 0 && rowHas(region.startRow - 1)) { region.startRow--; grew = true }
    if (region.endRow < maxRow && rowHas(region.endRow + 1)) { region.endRow++; grew = true }
    if (region.startColumn > 0 && columnHas(region.startColumn - 1)) { region.startColumn--; grew = true }
    if (region.endColumn < maxColumn && columnHas(region.endColumn + 1)) { region.endColumn++; grew = true }
  }
  return region
}

/** What two cells are compared by: the formula relative to its cell, else the value. */
function signature(sheet: SpecialSheet, row: number, column: number): string {
  const cell = sheet.cell(row, column)
  if (!cell || isEmpty(cell)) return ''
  if (cell.formula) return `f:${toRelativeForm(cell.formula, row, column)}`
  return `v:${typeof cell.value}:${typeof cell.value === 'string' ? cell.value.toLowerCase() : String(cell.value)}`
}

export interface SpecialRequest {
  kind: SpecialKind
  /** For formulas and constants. */
  types?: ValueTypes
  selection: Rect[]
  /** The active cell: the comparison column (row) for row (column) differences, the start of the current region. */
  active: { row: number; column: number }
}

/** The cells a Go To Special choice selects. Empty when nothing matches ("No cells were found"). */
export function selectSpecial(sheet: SpecialSheet, request: SpecialRequest): Rect[] {
  const { kind, selection, active } = request
  const types = request.types ?? ALL_TYPES
  const area = searchArea(sheet, selection)
  switch (kind) {
    case 'formulas':
      return collect(area, (row, column) => {
        const cell = sheet.cell(row, column)
        return !!cell?.formula && typeMatches(cell.value, types)
      })
    case 'constants':
      return collect(area, (row, column) => {
        const cell = sheet.cell(row, column)
        return !!cell && !cell.formula && cell.value !== null && cell.value !== '' && typeMatches(cell.value, types)
      })
    case 'blanks':
      return collect(area, (row, column) => isEmpty(sheet.cell(row, column)))
    case 'currentRegion':
      return [currentRegion(sheet, active)]
    case 'lastCell': {
      const used = sheet.used()
      return used ? [{ startRow: used.endRow, endRow: used.endRow, startColumn: used.endColumn, endColumn: used.endColumn }] : []
    }
    case 'visibleCells': {
      // The selection itself, clipped to the sheet, without what is hidden.
      const source = selection.map((rect) => ({ ...rect, endRow: Math.min(rect.endRow, sheet.rowCount - 1), endColumn: Math.min(rect.endColumn, sheet.columnCount - 1) }))
      const rows = new Map<number, boolean>()
      const columns = new Map<number, boolean>()
      const rowVisible = (row: number) => rows.get(row) ?? (rows.set(row, sheet.rowVisible(row)), rows.get(row)!)
      const columnVisible = (column: number) => columns.get(column) ?? (columns.set(column, sheet.columnVisible(column)), columns.get(column)!)
      const out: Rect[] = []
      for (const rect of source) {
        // Bands of visible rows crossed with bands of visible columns: no cell-by-cell walk for whole columns.
        const bands = (from: number, to: number, visible: (index: number) => boolean): Array<[number, number]> => {
          const list: Array<[number, number]> = []
          for (let i = from; i <= to; i++) {
            if (!visible(i)) continue
            const last = list[list.length - 1]
            if (last && last[1] + 1 === i) last[1] = i
            else list.push([i, i])
          }
          return list
        }
        const columnBands = bands(rect.startColumn, rect.endColumn, columnVisible)
        for (const [startRow, endRow] of bands(rect.startRow, rect.endRow, rowVisible)) {
          for (const [startColumn, endColumn] of columnBands) out.push({ startRow, endRow, startColumn, endColumn })
        }
      }
      return out
    }
    case 'rowDifferences':
      // In each row, the cells that differ from the cell in the active cell's column.
      return collect(area, (row, column) => column !== active.column && signature(sheet, row, column) !== signature(sheet, row, active.column))
    case 'columnDifferences':
      return collect(area, (row, column) => row !== active.row && signature(sheet, row, column) !== signature(sheet, active.row, column))
  }
}
