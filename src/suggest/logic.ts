/**
 * Whether a selection is a data block worth suggesting things for: a header row of
 * labels over at least three rows of data, mostly filled in. Pure, on raw values.
 */
import type { Raw } from '../tools/shared/cells'

export interface BlockAnalysis {
  rows: number
  columns: number
  /** Columns (relative to the block) whose data cells are mostly numbers. */
  numericColumns: number[]
  /** The first column holds labels (text), so a totals row can say "Total" there. */
  labelColumn: boolean
}

/** At least this many data rows under the header. */
export const MIN_DATA_ROWS = 3
/** Blocks bigger than this are not inspected (a whole-sheet selection). */
export const MAX_BLOCK_CELLS = 200_000

const blank = (value: Raw | undefined) => value === null || value === undefined || value === ''

/** @param grid the block's raw values, header row first */
export function analyseBlock(grid: Raw[][]): BlockAnalysis | null {
  const rows = grid.length
  const columns = grid.reduce((max, row) => Math.max(max, row.length), 0)
  if (rows < MIN_DATA_ROWS + 1 || columns < 1 || rows * columns > MAX_BLOCK_CELLS) return null
  const header = grid[0]
  // Every column has a heading, and headings are labels (text), not data.
  for (let c = 0; c < columns; c++) {
    const value = header[c]
    if (blank(value) || typeof value !== 'string') return null
  }
  if (new Set(header.map((value) => String(value).trim().toLowerCase())).size !== columns) return null
  const numericColumns: number[] = []
  let filled = 0
  let firstColumnText = 0
  for (let c = 0; c < columns; c++) {
    let numbers = 0
    let values = 0
    for (let r = 1; r < rows; r++) {
      const value = grid[r]?.[c]
      if (blank(value)) continue
      values++
      if (typeof value === 'number') numbers++
      if (c === 0 && typeof value === 'string') firstColumnText++
    }
    filled += values
    if (values && numbers / values >= 0.6) numericColumns.push(c)
  }
  // Mostly filled in: a few blanks are fine, a sparse area is not a table.
  if (filled < (rows - 1) * columns * 0.6) return null
  // The header must look different from the data: a column of text under a text heading is fine,
  // but a block that is all text with no numbers anywhere is only a table if it has several columns.
  if (!numericColumns.length && columns < 2) return null
  return { rows, columns, numericColumns, labelColumn: firstColumnText >= (rows - 1) * 0.5 && !numericColumns.includes(0) }
}

/**
 * Cells of a totals row under a block: "Total" in the label column, and a SUBTOTAL(109,…)
 * of each numeric column (109 ignores hidden rows and other subtotals, like Excel's table totals).
 * @param columnName letter(s) of a sheet column
 */
export function totalsRow(analysis: BlockAnalysis, block: { startRow: number; endRow: number; startColumn: number }, columnName: (index: number) => string): Array<{ column: number; value?: string; formula?: string }> {
  const cells: Array<{ column: number; value?: string; formula?: string }> = []
  if (analysis.labelColumn) cells.push({ column: block.startColumn, value: 'Total' })
  for (const c of analysis.numericColumns) {
    const column = block.startColumn + c
    const letters = columnName(column)
    cells.push({ column, formula: `=SUBTOTAL(109,${letters}${block.startRow + 2}:${letters}${block.endRow + 1})` })
  }
  return cells
}
