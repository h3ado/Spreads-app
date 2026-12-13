/**
 * Calculated columns (Excel's "Fill formulas in tables to create calculated columns"):
 * when a formula is typed into a table's data cell and the rest of that column is
 * empty or already one formula, it is filled down the whole column; rows added to
 * the table later get it too. Pure decisions; controller.ts applies them.
 */
import { toRelativeForm } from '../audit/formula/parse'
import { dataRows, type TableInfo } from './structured-refs'

export interface CellLike {
  f?: string | null
  si?: string | null
  v?: unknown
  p?: unknown
}

const isEmpty = (cell: CellLike | null | undefined) =>
  !cell || ((cell.f === undefined || cell.f === null || cell.f === '') && !cell.si && (cell.v === undefined || cell.v === null || cell.v === '') && !cell.p)

const hasFormula = (cell: CellLike | null | undefined): cell is CellLike & { f: string } => typeof cell?.f === 'string' && cell.f.startsWith('=')

/** A formula as it would read in another row of the same column (A1 references moved, structured references unchanged). */
export type MoveFormula = (formula: string, rowOffset: number) => string

export interface FillPlan {
  /** Rows to write and the formula each gets. */
  cells: Array<{ row: number; formula: string }>
  /** The column's formula as it reads in the first data row (kept in the column's meta). */
  columnFormula: string
}

/**
 * After `formula` was typed at (`row`, `column`) of `table`: the cells to fill, or null
 * when the column holds other things (Excel then leaves the formula in that one cell).
 */
export function planCalculatedColumn(table: TableInfo, row: number, column: number, formula: string, cellAt: (row: number, column: number) => CellLike | null | undefined, move: MoveFormula): FillPlan | null {
  if (!formula.startsWith('=')) return null
  const [first, last] = dataRows(table)
  if (row < first || row > last || column < table.range.startColumn || column > table.range.endColumn) return null
  if (first === last) return { cells: [], columnFormula: formula }
  const others: number[] = []
  for (let r = first; r <= last; r++) if (r !== row) others.push(r)
  const filled = others.map((r) => cellAt(r, column))
  // Every other cell empty, or the whole rest of the column one formula (an existing calculated column being changed).
  const allEmpty = filled.every(isEmpty)
  let consistent = false
  if (!allEmpty && filled.every(hasFormula)) {
    const forms = new Set(filled.map((cell, i) => toRelativeForm((cell as { f: string }).f, others[i], column)))
    consistent = forms.size === 1
  }
  if (!allEmpty && !consistent) return null
  const typed = toRelativeForm(formula, row, column)
  const cells = others
    .map((r) => ({ row: r, formula: move(formula, r - row) }))
    .filter((cell, i) => !(hasFormula(filled[i]) && toRelativeForm(filled[i]!.f!, others[i], column) === typed))
  return { cells, columnFormula: move(formula, first - row) }
}

/** Empty data cells of a calculated column (rows added to the table) and the formula each gets. */
export function planNewRows(table: TableInfo, column: number, columnFormula: string, cellAt: (row: number, column: number) => CellLike | null | undefined, move: MoveFormula, fromRow?: number): Array<{ row: number; formula: string }> {
  const [first, last] = dataRows(table)
  const out: Array<{ row: number; formula: string }> = []
  for (let r = Math.max(first, fromRow ?? first); r <= last; r++) {
    if (isEmpty(cellAt(r, column))) out.push({ row: r, formula: move(columnFormula, r - first) })
  }
  return out
}
