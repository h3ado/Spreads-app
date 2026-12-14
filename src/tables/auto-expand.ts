/**
 * Table AutoExpand (Excel's "Include new rows and columns in table"): typing a value in the
 * row directly below a table, or in the column directly right of it, grows the table to
 * include it. The tables controller applies it in the same undo step as the typed value
 * (controller.ts); the AutoCorrect-style button offers "Undo table expansion" and "Stop
 * automatically expanding tables" (auto-expand-ui.tsx). Pure.
 *
 * Rules, as in Excel:
 *  - only a value (or formula) typed into one cell; clearing a cell never expands;
 *  - below: the row right under the last data row, within the table's columns; not when the
 *    table has a totals row (the row under it is then the totals row, and the row under the
 *    totals row is not part of the table) and never across a blank row;
 *  - right: the column right after the last column, in a row of the table (header or data);
 *  - never when the cell, or the row/column the table would take, belongs to another table.
 */
import type { TableRange } from './structured-refs'
import type { TableLayout } from './layout'

export interface Expansion {
  table: TableLayout
  side: 'below' | 'right'
  oldRange: TableRange
  newRange: TableRange
}

/** Last row a table covers, its totals rows included. */
export const lastRow = (table: TableLayout): number => table.range.endRow + (table.totalsRowCount || 0)

const overlaps = (a: TableRange, b: TableRange) =>
  a.startRow <= b.endRow && b.startRow <= a.endRow && a.startColumn <= b.endColumn && b.startColumn <= a.endColumn

const footprint = (table: TableLayout): TableRange => ({ ...table.range, endRow: lastRow(table) })

/**
 * The expansion typing into (`row`, `column`) of `sheetId` makes, or null. `tables` are the
 * workbook's tables (any sheet); `hasValue` says whether the edit puts something in the cell.
 */
export function planAutoExpand(tables: readonly TableLayout[], sheetId: string, row: number, column: number, hasValue: boolean): Expansion | null {
  if (!hasValue) return null
  const onSheet = tables.filter((table) => table.sheetId === sheetId)
  const cell = { startRow: row, endRow: row, startColumn: column, endColumn: column }
  if (onSheet.some((table) => overlaps(footprint(table), cell))) return null
  const free = (self: TableLayout, area: TableRange) => !onSheet.some((other) => other !== self && overlaps(footprint(other), area))
  for (const table of onSheet) {
    const { range } = table
    if (row === range.endRow + 1 && column >= range.startColumn && column <= range.endColumn && !table.totalsRowCount) {
      const newRange = { ...range, endRow: range.endRow + 1 }
      if (free(table, { ...newRange, startRow: newRange.endRow })) return { table, side: 'below', oldRange: { ...range }, newRange }
    }
  }
  for (const table of onSheet) {
    const { range } = table
    if (column === range.endColumn + 1 && row >= range.startRow && row <= lastRow(table)) {
      const newRange = { ...range, endColumn: range.endColumn + 1 }
      if (free(table, { startRow: range.startRow, endRow: lastRow(table), startColumn: newRange.endColumn, endColumn: newRange.endColumn })) {
        return { table, side: 'right', oldRange: { ...range }, newRange }
      }
    }
  }
  return null
}

/** A name for a new column ("Column5"), not used yet in the table. */
export function newColumnName(columns: readonly string[]): string {
  const taken = new Set(columns.map((name) => name.toLowerCase()))
  for (let n = columns.length + 1; ; n++) if (!taken.has(`column${n}`)) return `Column${n}`
}

/** Whether a cell edit puts something in the cell. */
export function editHasValue(cell: { v?: unknown; f?: unknown; si?: unknown; p?: unknown } | null | undefined): boolean {
  if (!cell) return false
  if (typeof cell.f === 'string' && cell.f) return true
  if (typeof cell.si === 'string' && cell.si) return true
  if (cell.p) {
    const text = String((cell.p as { body?: { dataStream?: string } }).body?.dataStream ?? '').replace(/\r?\n$/, '')
    if (text.trim()) return true
  }
  return cell.v !== undefined && cell.v !== null && cell.v !== ''
}
