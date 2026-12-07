/** Helpers for A1-style cell addresses. Rows and columns are zero-based everywhere in this app. */

export interface CellRange {
  startRow: number
  endRow: number
  startColumn: number
  endColumn: number
}

/** 0 -> "A", 25 -> "Z", 26 -> "AA" */
export function columnName(index: number): string {
  let n = index + 1
  let name = ''
  while (n > 0) {
    const rem = (n - 1) % 26
    name = String.fromCharCode(65 + rem) + name
    n = Math.floor((n - 1) / 26)
  }
  return name
}

/** "A" -> 0, "AA" -> 26 */
export function columnIndex(name: string): number {
  let n = 0
  for (const ch of name.toUpperCase()) n = n * 26 + (ch.charCodeAt(0) - 64)
  return n - 1
}

/** "B3" -> { row: 2, column: 1 }. Dollar signs are ignored. */
export function parseCell(address: string): { row: number; column: number } | null {
  const m = /^\$?([A-Za-z]{1,3})\$?(\d+)$/.exec(address.trim())
  if (!m) return null
  return { row: Number(m[2]) - 1, column: columnIndex(m[1]) }
}

/** "A1:C5" (or a single cell "A1") -> zero-based range. */
export function parseRange(ref: string): CellRange | null {
  const [a, b = a] = ref.split(':')
  const start = parseCell(a)
  const end = parseCell(b)
  if (!start || !end) return null
  return {
    startRow: Math.min(start.row, end.row),
    endRow: Math.max(start.row, end.row),
    startColumn: Math.min(start.column, end.column),
    endColumn: Math.max(start.column, end.column),
  }
}

export function rangeName(r: CellRange): string {
  const a = `${columnName(r.startColumn)}${r.startRow + 1}`
  const b = `${columnName(r.endColumn)}${r.endRow + 1}`
  return a === b ? a : `${a}:${b}`
}
