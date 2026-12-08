/**
 * Data tables (Excel's Data > What-If Analysis > Data Table). Pure: the layout
 * rules, and turning a table into a batch of evaluations and back.
 *
 * A table is a range plus one or two input cells:
 *  - two inputs: the formula is in the top-left corner, values for the row
 *    input cell run along the top row and values for the column input cell
 *    down the left column;
 *  - column input only: values run down the left column, and one or more
 *    formulas sit in the top row (from the second column);
 *  - row input only: values run along the top row, and formulas sit in the
 *    left column (from the second row).
 * Either way the interior (everything but the first row and first column)
 * holds, for each substituted input, what the formula comes to.
 *
 * In Excel the interior is the array formula {=TABLE(row_input, column_input)}.
 * Here a table is a stored definition and the interior holds plain values that
 * the controller keeps up to date: TABLE() cannot be an ordinary function
 * because its arguments are not inputs to a calculation but cells to overwrite
 * while other formulas are recalculated, which a function has no way to do.
 */
import type { CellRange, CellRef, CellValue, RangeRef } from './refs'
import { rangeContains, rangesOverlap } from './refs'

export interface DataTable {
  id: string
  /** The whole table, headers included. The sheet is the one the table is stored under. */
  range: CellRange
  /** Cell that receives the values in the top row. */
  rowInput?: CellRef
  /** Cell that receives the values in the left column. */
  columnInput?: CellRef
}

/** Excel's wording. */
export const DATA_TABLE_EDIT_MESSAGE = 'Cannot change part of a data table.'
export const INPUT_CELL_MESSAGE = 'Input cell reference is not valid.'

export function interiorOf(range: CellRange): CellRange {
  return { startRow: range.startRow + 1, endRow: range.endRow, startColumn: range.startColumn + 1, endColumn: range.endColumn }
}

export function interiorSize(table: DataTable): { rows: number; columns: number } {
  return { rows: table.range.endRow - table.range.startRow, columns: table.range.endColumn - table.range.startColumn }
}

/** The message to show instead of creating the table, or null when it is well formed. */
export function dataTableProblem(sheetId: string, table: Omit<DataTable, 'id'>, existing: DataTable[]): string | null {
  const { range, rowInput, columnInput } = table
  if (range.endRow === range.startRow || range.endColumn === range.startColumn) {
    return 'Selection is not valid: select at least two rows and two columns, with the input values in the first row or column.'
  }
  if (!rowInput && !columnInput) return INPUT_CELL_MESSAGE
  const whole: RangeRef = { sheetId, ...range }
  // An input cell inside the table would be overwritten by the table's own values.
  for (const input of [rowInput, columnInput]) if (input && rangeContains(whole, input)) return INPUT_CELL_MESSAGE
  if (rowInput && columnInput && rowInput.sheetId === columnInput.sheetId && rowInput.row === columnInput.row && rowInput.column === columnInput.column) {
    return INPUT_CELL_MESSAGE
  }
  const interior: RangeRef = { sheetId, ...interiorOf(range) }
  if (existing.some((other) => rangesOverlap(interior, { sheetId, ...other.range }))) return DATA_TABLE_EDIT_MESSAGE
  return null
}

export interface TablePlan {
  inputs: CellRef[]
  cases: CellValue[][]
  targets: CellRef[]
  /** Where the value of `targets[target]` in evaluation `index` belongs, as offsets into the interior. */
  place(index: number, target: number): { row: number; column: number }
}

/** The evaluations a table needs. `read` returns the current value of a cell of the table's sheet. */
export function planTable(sheetId: string, table: DataTable, read: (row: number, column: number) => CellValue): TablePlan {
  const { range, rowInput, columnInput } = table
  const { rows, columns } = interiorSize(table)
  const top = Array.from({ length: columns }, (_, c) => read(range.startRow, range.startColumn + 1 + c))
  const left = Array.from({ length: rows }, (_, r) => read(range.startRow + 1 + r, range.startColumn))

  if (rowInput && columnInput) {
    const cases: CellValue[][] = []
    for (let r = 0; r < rows; r++) for (let c = 0; c < columns; c++) cases.push([top[c], left[r]])
    return {
      inputs: [rowInput, columnInput],
      cases,
      targets: [{ sheetId, row: range.startRow, column: range.startColumn }],
      place: (index) => ({ row: Math.floor(index / columns), column: index % columns }),
    }
  }
  if (columnInput) {
    return {
      inputs: [columnInput],
      cases: left.map((value) => [value]),
      targets: Array.from({ length: columns }, (_, c) => ({ sheetId, row: range.startRow, column: range.startColumn + 1 + c })),
      place: (index, target) => ({ row: index, column: target }),
    }
  }
  return {
    inputs: [rowInput!],
    cases: top.map((value) => [value]),
    targets: Array.from({ length: rows }, (_, r) => ({ sheetId, row: range.startRow + 1 + r, column: range.startColumn })),
    place: (index, target) => ({ row: target, column: index }),
  }
}

/** Lays evaluation results out as the interior, row by row. Cells not reached (a cancelled run) are `undefined`. */
export function arrangeResults(table: DataTable, plan: TablePlan, values: CellValue[][]): Array<Array<CellValue | undefined>> {
  const { rows, columns } = interiorSize(table)
  const grid: Array<Array<CellValue | undefined>> = Array.from({ length: rows }, () => new Array<CellValue | undefined>(columns).fill(undefined))
  values.forEach((row, index) => row.forEach((value, target) => {
    const at = plan.place(index, target)
    grid[at.row][at.column] = value
  }))
  return grid
}

/** The table whose interior contains the cell, if any. */
export function tableAt(tables: DataTable[], row: number, column: number): DataTable | null {
  return tables.find((table) => {
    const interior = interiorOf(table.range)
    return row >= interior.startRow && row <= interior.endRow && column >= interior.startColumn && column <= interior.endColumn
  }) ?? null
}

/** Whether a range touches the interior of any table. */
export function touchesInterior(tables: DataTable[], range: CellRange): boolean {
  return tables.some((table) => {
    const interior = interiorOf(table.range)
    return range.startRow <= interior.endRow && interior.startRow <= range.endRow
      && range.startColumn <= interior.endColumn && interior.startColumn <= range.endColumn
  })
}

/** What Excel would show in the formula bar for the interior. */
export function tableFormulaText(table: DataTable, cellName: (cell: CellRef) => string): string {
  return `{=TABLE(${table.rowInput ? cellName(table.rowInput) : ''},${table.columnInput ? cellName(table.columnInput) : ''})}`
}
