/**
 * Labels for cells and blocks from the headers around them, the way a reader of
 * a model names a number: the text at the start of its row ("Revenue") and the
 * text at the top of its column ("2025"). Pure: the caller says what text a cell
 * holds. Used by the model map and by Trace This Number.
 */

/** The value of a constant cell; null for a formula cell, undefined for an empty one. */
export type TextAt = (row: number, column: number) => string | number | boolean | null | undefined

/** Two empty cells in a row end the search: a label that far away belongs to something else. */
const GAP = 2

/** How far to look left for a row label and up for a column header. */
const LEFT = 24
const UP = 40
const MAX_LENGTH = 60

const clip = (text: string) => (text.length > MAX_LENGTH ? `${text.slice(0, MAX_LENGTH - 1)}…` : text)

/** The nearest label to the left in the same row. */
export function rowLabel(text: TextAt, row: number, column: number): string | null {
  let empty = 0
  for (let c = column - 1; c >= Math.max(0, column - LEFT); c--) {
    const value = text(row, c)
    if (value === undefined) {
      if (++empty >= GAP) return null
      continue
    }
    empty = 0
    const found = wordText(value)
    if (found) return found
  }
  return null
}

/** The nearest label above in the same column. */
export function columnLabel(text: TextAt, row: number, column: number): string | null {
  let empty = 0
  for (let r = row - 1; r >= Math.max(0, row - UP); r--) {
    const value = text(r, column)
    if (value === undefined) {
      if (++empty >= GAP) return null
      continue
    }
    empty = 0
    const found = headerText(value)
    if (found) return found
  }
  return null
}

/** "Revenue · 2025" for one cell; either part alone when the other is missing; null when there is neither. */
export function cellLabel(text: TextAt, row: number, column: number): string | null {
  const parts = [rowLabel(text, row, column), columnLabel(text, row, column)].filter((part): part is string => !!part)
  return parts.length ? clip([...new Set(parts)].join(' · ')) : null
}

const span = (first: string | null, last: string | null) => (first && last && first !== last ? `${first} … ${last}` : first ?? last)

/**
 * A block's label: the row labels of its first and last rows ("Revenue … EBITDA") and the
 * column headers of its first and last columns ("2025 … 2029"), whichever exist.
 */
export function blockLabel(text: TextAt, box: { startRow: number; endRow: number; startColumn: number; endColumn: number }): string | null {
  const rows = span(rowLabel(text, box.startRow, box.startColumn), box.endRow > box.startRow ? rowLabel(text, box.endRow, box.startColumn) : null)
  const columns = span(columnLabel(text, box.startRow, box.startColumn), box.endColumn > box.startColumn ? columnLabel(text, box.startRow, box.endColumn) : null)
  const parts = [rows, columns].filter((part): part is string => !!part)
  return parts.length ? clip(parts.join(' · ')) : null
}

/** Text with a letter in it: a row label. */
export function wordText(value: unknown): string | null {
  if (typeof value !== 'string') return null
  const trimmed = value.trim()
  return /\p{L}/u.test(trimmed) ? trimmed : null
}

/** A column header: a row label, or a year (models put years across the top). */
export function headerText(value: unknown): string | null {
  if (typeof value === 'number' && Number.isInteger(value) && value >= 1900 && value <= 2200) return String(value)
  return wordText(value)
}
