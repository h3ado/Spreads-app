/**
 * A1 addresses as Claude writes them: `B2`, `A1:C10`, `Model!A1:F40`, `'My sheet'!B:B`,
 * `3:5`. Zero-based rows and columns inside; the sheet stays a name (or null for the
 * sheet in view) because tool inputs and results talk in names, not ids.
 */

export interface A1Range {
  sheet: string | null
  startRow: number
  endRow: number
  startColumn: number
  endColumn: number
}

/** Rows and columns an open-ended reference (`A:A`, `3:5`) stretches to before clamping to the sheet. */
export const OPEN_END = 1_048_575

export function columnLetters(column: number): string {
  let n = column + 1
  let out = ''
  while (n > 0) {
    const rem = (n - 1) % 26
    out = String.fromCharCode(65 + rem) + out
    n = Math.floor((n - 1) / 26)
  }
  return out
}

export function columnIndex(letters: string): number {
  let n = 0
  for (const ch of letters.toUpperCase()) n = n * 26 + (ch.charCodeAt(0) - 64)
  return n - 1
}

export function cellAddress(row: number, column: number): string {
  return `${columnLetters(column)}${row + 1}`
}

/** `Sheet1`, or `'My sheet'` when the name needs quoting in a formula. */
export function quoteSheet(name: string): string {
  return /^[A-Za-z_][A-Za-z0-9_.]*$/.test(name) && !/^[A-Za-z]{1,3}[0-9]+$/.test(name) ? name : `'${name.replace(/'/g, "''")}'`
}

export function formatRange(range: A1Range, withSheet = true): string {
  const single = range.startRow === range.endRow && range.startColumn === range.endColumn
  const body = single
    ? cellAddress(range.startRow, range.startColumn)
    : `${cellAddress(range.startRow, range.startColumn)}:${cellAddress(range.endRow, range.endColumn)}`
  return withSheet && range.sheet ? `${quoteSheet(range.sheet)}!${body}` : body
}

const CELL = /^\$?([A-Za-z]{1,3})\$?([0-9]{1,7})$/
const COLUMN = /^\$?([A-Za-z]{1,3})$/
const ROW = /^\$?([0-9]{1,7})$/

/** Parses an A1 reference; null when it is not one. */
export function parseA1(text: string): A1Range | null {
  let ref = text.trim()
  let sheet: string | null = null
  const bang = ref.lastIndexOf('!')
  if (bang >= 0) {
    let name = ref.slice(0, bang).trim()
    if (name.startsWith("'") && name.endsWith("'") && name.length >= 2) name = name.slice(1, -1).replace(/''/g, "'")
    if (!name) return null
    sheet = name
    ref = ref.slice(bang + 1).trim()
  }
  const [a, b = a, extra] = ref.split(':')
  if (extra !== undefined || !a) return null
  const cellA = CELL.exec(a)
  const cellB = CELL.exec(b)
  let range: Omit<A1Range, 'sheet'> | null = null
  if (cellA && cellB) {
    range = {
      startRow: Number(cellA[2]) - 1, endRow: Number(cellB[2]) - 1,
      startColumn: columnIndex(cellA[1]), endColumn: columnIndex(cellB[1]),
    }
  } else if (COLUMN.test(a) && COLUMN.test(b) && ref.includes(':')) {
    range = { startRow: 0, endRow: OPEN_END, startColumn: columnIndex(COLUMN.exec(a)![1]), endColumn: columnIndex(COLUMN.exec(b)![1]) }
  } else if (ROW.test(a) && ROW.test(b) && ref.includes(':')) {
    range = { startRow: Number(ROW.exec(a)![1]) - 1, endRow: Number(ROW.exec(b)![1]) - 1, startColumn: 0, endColumn: 16383 }
  }
  if (!range || range.startRow < 0 || range.startColumn < 0 || range.endRow < 0 || range.endColumn < 0) return null
  return {
    sheet,
    startRow: Math.min(range.startRow, range.endRow),
    endRow: Math.max(range.startRow, range.endRow),
    startColumn: Math.min(range.startColumn, range.endColumn),
    endColumn: Math.max(range.startColumn, range.endColumn),
  }
}

export function rangeSize(range: Pick<A1Range, 'startRow' | 'endRow' | 'startColumn' | 'endColumn'>): number {
  return (range.endRow - range.startRow + 1) * (range.endColumn - range.startColumn + 1)
}
