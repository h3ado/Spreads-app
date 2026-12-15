/**
 * The integrity rules' layout reading, cut down for one cell at a time (the formula
 * linter): a row's label, the unit its row or block states, and forecast columns from
 * the period header above. Reads cells on demand, a bounded number of them. Pure.
 */
import { headerFlag, parseHeaderPeriod, type Scale, statedScale } from './text'

export type ReadCell = (row: number, column: number) => { formula: string | null; value: unknown } | null | undefined

/** Columns looked at for labels; rows looked at upwards for a block heading or a header. */
const LABEL_COLUMNS = 12
const UP = 200
const HEADER_COLUMNS = 256

const isText = (cell: ReturnType<ReadCell>): cell is { formula: null; value: string } => !!cell && !cell.formula && typeof cell.value === 'string' && cell.value.trim() !== ''
const isNumber = (cell: ReturnType<ReadCell>) => !!cell && (!!cell.formula || typeof cell.value === 'number')
const isEmptyRow = (read: ReadCell, row: number) => {
  for (let c = 0; c < LABEL_COLUMNS; c++) if (read(row, c)) return false
  return true
}

/** The text left of a row's first number (first few columns only). */
export function rowLabel(read: ReadCell, row: number): string | null {
  for (let c = 0; c < LABEL_COLUMNS; c++) {
    const cell = read(row, c)
    if (isNumber(cell)) return null
    if (isText(cell)) return cell.value.trim()
  }
  return null
}

/** A row of text only (in the first columns). */
function headingText(read: ReadCell, row: number): string | null {
  let text: string | null = null
  for (let c = 0; c < LABEL_COLUMNS; c++) {
    const cell = read(row, c)
    if (isNumber(cell)) return null
    if (isText(cell) && text === null) text = cell.value.trim()
  }
  return text
}

/** The unit a row states: its label, else a heading of its block (up to a blank row), else a title in the sheet's first rows. */
export function scaleAt(read: ReadCell, row: number): { scale: Scale; text: string } | null {
  const label = rowLabel(read, row)
  const own = label ? statedScale(label) : null
  if (own) return { scale: own, text: label! }
  for (let r = row - 1; r >= 0 && row - r <= UP; r--) {
    if (isEmptyRow(read, r)) break
    const heading = headingText(read, r)
    const scale = heading ? statedScale(heading) : null
    if (scale) return { scale, text: heading! }
  }
  for (let r = 0; r < Math.min(row, 4); r++) {
    const heading = headingText(read, r)
    const scale = heading ? statedScale(heading) : null
    if (scale) return { scale, text: heading! }
  }
  return null
}

/**
 * Forecast columns from the nearest period header above (a row with two or more period
 * labels): those flagged forecast ("2026E", "FY27F", "Forecast", "Budget").
 */
export function headerForecastColumns(read: ReadCell, row: number, columnCount: number): { row: number; columns: number[] } | null {
  const width = Math.min(columnCount, HEADER_COLUMNS)
  for (let r = row - 1; r >= 0 && row - r <= UP; r--) {
    // A header has something in its first columns; skip empty rows cheaply.
    if (isEmptyRow(read, r)) continue
    // A line of numbers is not a header: decided from its first columns.
    let data = false
    for (let c = 0; c < LABEL_COLUMNS && !data; c++) data = isNumber(read(r, c))
    if (data) continue
    let periods = 0
    const forecast: number[] = []
    let numbers = 0
    for (let c = 0; c < width; c++) {
      const cell = read(r, c)
      if (!cell) continue
      if (isText(cell)) {
        const raw = cell.value.trim()
        const flag = headerFlag(raw)
        if (parseHeaderPeriod(raw) || flag) periods++
        if (flag === 'forecast') forecast.push(c)
      } else if (isNumber(cell)) numbers++
    }
    if (periods >= 2 && numbers <= periods) return forecast.length ? { row: r, columns: forecast } : null
  }
  return null
}
