/**
 * Typing a new name over a table's header cell renames that column (Univer has no column
 * rename of its own). Which edits of a set-range-values command do that, shared by the
 * tables controller (formulas, the column itself) and the reference mover's glue
 * (src/refs/follow.ts: notebooks and other stored references). Pure.
 */
import type { TableLayout } from './layout'

export interface CellEdit {
  row: number
  column: number
  /** Univer cell data as the command writes it (null clears the cell). */
  cell: { v?: unknown; f?: unknown; p?: unknown } | null
}

export interface HeaderRename {
  table: TableLayout
  /** Column index within the table. */
  index: number
  row: number
  column: number
  old: string
  /** The new name, made unique within the table ("Sales2"), as in Excel. */
  name: string
  /** What was typed (differs from `name` when a suffix was added). */
  typed: string
}

/** The text a cell edit puts in the cell (rich text's plain text, or the value). */
export function editText(cell: CellEdit['cell']): string {
  if (!cell) return ''
  if (cell.p) return String((cell.p as { body?: { dataStream?: string } }).body?.dataStream ?? '').replace(/\r?\n$/, '')
  return cell.v === undefined || cell.v === null ? '' : String(cell.v)
}

/** Cell edits as a list (from Univer's `cellValue` matrix). */
export function editsOf(cellValue: Record<string | number, Record<string | number, unknown> | null | undefined> | null | undefined): CellEdit[] {
  const out: CellEdit[] = []
  for (const [r, row] of Object.entries(cellValue ?? {})) {
    for (const [c, cell] of Object.entries(row ?? {})) out.push({ row: Number(r), column: Number(c), cell: (cell ?? null) as CellEdit['cell'] })
  }
  return out
}

/** The column renames these edits of one sheet's cells make, for `tables` on that sheet. */
export function headerRenames(tables: readonly TableLayout[], edits: readonly CellEdit[]): HeaderRename[] {
  const out: HeaderRename[] = []
  for (const table of tables) {
    if (!table.hasHeader) continue
    const columns = [...table.columns]
    for (const { row, column, cell } of edits) {
      if (row !== table.range.startRow || column < table.range.startColumn || column > table.range.endColumn || !cell || cell.f) continue
      const typed = editText(cell)
      const index = column - table.range.startColumn
      const old = columns[index]
      let name = typed.trim()
      if (!name || name === old) continue
      const taken = new Set(columns.filter((_, i) => i !== index).map((item) => item.toLowerCase()))
      const base = name
      for (let n = 2; taken.has(name.toLowerCase()); n++) name = `${base}${n}`
      columns[index] = name
      out.push({ table, index, row, column, old, name, typed })
    }
  }
  return out
}
