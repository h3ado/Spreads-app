/**
 * What the grid's live region says when the selection moves (pure, tested in
 * tests/a11y/announce.test.ts): "B3, 42, formula =SUM(B1:B2)".
 */
import { type CellRange, columnName, rangeName } from '../io/a1'

export interface CellDescription {
  row: number
  column: number
  /** The text the cell shows (formatted), '' when blank. */
  display: string
  /** The formula with its leading "=", or '' for a constant. */
  formula?: string
  /** The selection, when more than the one cell is selected. */
  selection?: CellRange | null
  /** Said first when the sheet changed since the last announcement. */
  sheetName?: string
  /** Merged area the cell starts. */
  merged?: CellRange | null
}

const MAX_TEXT = 200

function clip(text: string): string {
  const flat = text.replace(/\s+/g, ' ').trim()
  return flat.length > MAX_TEXT ? `${flat.slice(0, MAX_TEXT)}…` : flat
}

export function describeCell(d: CellDescription): string {
  const parts: string[] = []
  if (d.sheetName) parts.push(`Sheet ${d.sheetName}`)
  const address = `${columnName(d.column)}${d.row + 1}`
  parts.push(d.merged ? `${address}, merged ${rangeName(d.merged)}` : address)
  parts.push(d.display.trim() ? clip(d.display) : 'blank')
  if (d.formula) parts.push(`formula ${clip(d.formula)}`)
  const sel = d.selection
  if (sel && (sel.endRow > sel.startRow || sel.endColumn > sel.startColumn)) {
    const cells = (sel.endRow - sel.startRow + 1) * (sel.endColumn - sel.startColumn + 1)
    parts.push(`${rangeName(sel)} selected, ${cells.toLocaleString('en-US')} cells`)
  }
  return parts.join(', ')
}
