/**
 * Turns the raw cells of a range into a tidy table a chart can draw: which way
 * the series run, whether the first row and column are labels, which cells are
 * numbers, dates, gaps or errors. Pure logic, no spreadsheet objects, so the
 * detection rules can be unit-tested.
 */
import { formatGeneral, formatValue, isDatePattern } from './format'

export type CellValue = string | number | boolean | null | undefined

export interface RangeInput {
  /** Raw cell values, row by row. Dates are Excel serial numbers. */
  values: ReadonlyArray<ReadonlyArray<CellValue>>
  /** Number-format pattern of the cell at a position within `values`. */
  formatAt?: (row: number, column: number) => string | null | undefined
  /** Positions within `values` that are hidden on the sheet; hidden data is not charted, as in Excel. */
  hiddenRows?: ReadonlySet<number>
  hiddenColumns?: ReadonlySet<number>
  /** The sheet cell `values` starts at; tells `combineAreas` which areas lie under one another. */
  at?: { row: number; column: number }
}

export interface TableOptions {
  orientation?: 'auto' | 'columns' | 'rows'
  headers?: 'auto' | boolean
  categories?: 'auto' | boolean
}

export interface TableSeries {
  /** Position among the series; per-series settings are keyed by it. */
  index: number
  name: string
  /** One value per category. `null` is a gap: blank, text or an error cell. */
  values: Array<number | null>
  /** Number format of the first data cell, reused for axis and labels. */
  format: string | null
}

export type CategoryKind = 'text' | 'date' | 'number' | 'index'

export interface ChartTable {
  /** How the series run in the source range, after auto-detection. */
  orientation: 'columns' | 'rows'
  hasHeaders: boolean
  hasCategories: boolean
  /** One display label per data row. */
  categories: string[]
  /** Numeric X for date and number categories, otherwise `null`. */
  categoryValues: Array<number | null> | null
  categoryKind: CategoryKind
  categoryFormat: string | null
  categoryName: string
  /** Leading text columns, outermost first: the hierarchy for treemap and sunburst. */
  levels: Array<{ name: string; values: string[] }>
  series: TableSeries[]
  rowCount: number
}

const ERROR = /^#(N\/A|DIV\/0!|VALUE!|REF!|NAME\?|NUM!|NULL!|SPILL!|CALC!|GETTING_DATA|ERROR!)/i

const isBlank = (value: CellValue): boolean => value === null || value === undefined || value === ''
const isNumber = (value: CellValue): value is number => typeof value === 'number' && Number.isFinite(value)
const isText = (value: CellValue): value is string => typeof value === 'string' && value !== '' && !ERROR.test(value)

/** The number a cell contributes to a series, or `null` for a gap. */
export function toNumber(value: CellValue): number | null {
  return isNumber(value) ? value : null
}

type ColumnKind = 'text' | 'number' | 'date' | 'empty'

interface ColumnProfile {
  kind: ColumnKind
  /** Format of the first numeric cell. */
  format: string | null
}

export function emptyTable(): ChartTable {
  return {
    orientation: 'columns',
    hasHeaders: false,
    hasCategories: false,
    categories: [],
    categoryValues: null,
    categoryKind: 'index',
    categoryFormat: null,
    categoryName: '',
    levels: [],
    series: [],
    rowCount: 0,
  }
}

/** Years in a first column are labels, not a series to plot next to the others. */
export function looksLikeYears(values: Array<number | null>): boolean {
  let previous = -Infinity
  let count = 0
  for (const value of values) {
    if (value === null) continue
    if (!Number.isInteger(value) || value < 1800 || value > 2200 || value <= previous) return false
    previous = value
    count += 1
  }
  return count >= 2
}

export function buildTable(input: RangeInput, options: TableOptions = {}): ChartTable {
  const source = input.values
  const sourceRows = source.length
  const sourceColumns = source.reduce((max, row) => Math.max(max, row.length), 0)

  // Visible rows and columns, as positions in the source, with empty edges trimmed
  // so selecting whole columns charts only the used part.
  let rows: number[] = []
  for (let r = 0; r < sourceRows; r++) if (!input.hiddenRows?.has(r)) rows.push(r)
  let columns: number[] = []
  for (let c = 0; c < sourceColumns; c++) if (!input.hiddenColumns?.has(c)) columns.push(c)
  const rowUsed = (r: number) => columns.some((c) => !isBlank(source[r][c]))
  while (rows.length && !rowUsed(rows[rows.length - 1])) rows.pop()
  let firstRow = 0
  while (firstRow < rows.length && !rowUsed(rows[firstRow])) firstRow += 1
  rows = rows.slice(firstRow)
  const columnUsed = (c: number) => rows.some((r) => !isBlank(source[r][c]))
  while (columns.length && !columnUsed(columns[columns.length - 1])) columns.pop()
  let firstColumn = 0
  while (firstColumn < columns.length && !columnUsed(columns[firstColumn])) firstColumn += 1
  columns = columns.slice(firstColumn)
  if (!rows.length || !columns.length) return emptyTable()

  // More rows than columns (or as many) means each column is a series, as in Excel.
  // Dates running down the first column say the same thing however few rows there are.
  const isDate = (r: number, c: number) => isNumber(source[r][c]) && isDatePattern(input.formatAt?.(r, c))
  const datesDown = rows.length >= 2 && columns.length >= 2 && rows.slice(1).every((r) => isDate(r, columns[0]))
  const orientation = options.orientation && options.orientation !== 'auto'
    ? options.orientation
    : rows.length >= columns.length || datesDown ? 'columns' : 'rows'
  const byRows = orientation === 'rows'
  const height = byRows ? columns.length : rows.length
  const width = byRows ? rows.length : columns.length
  // From here on the data is addressed as if series always ran down columns.
  const at = (r: number, c: number): CellValue => (byRows ? source[rows[c]][columns[r]] : source[rows[r]][columns[c]])
  const formatAt = (r: number, c: number): string | null =>
    (byRows ? input.formatAt?.(rows[c], columns[r]) : input.formatAt?.(rows[r], columns[c])) ?? null

  const profile = (c: number, from: number): ColumnProfile => {
    let numbers = 0
    let texts = 0
    let format: string | null = null
    for (let r = from; r < height; r++) {
      const value = at(r, c)
      if (isNumber(value)) {
        if (numbers === 0) format = formatAt(r, c)
        numbers += 1
      } else if (isText(value)) texts += 1
    }
    if (numbers === 0 && texts === 0) return { kind: 'empty', format }
    // A stray "n/a" in a column of numbers does not make it a label column.
    if (texts > numbers) return { kind: 'text', format: null }
    return { kind: isDatePattern(format) ? 'date' : 'number', format }
  }

  // Headers: the first row is all text, or the corner cell is blank (numeric headers such as years).
  let hasHeaders: boolean
  if (typeof options.headers === 'boolean') hasHeaders = options.headers
  else if (height < 2) hasHeaders = false
  else {
    const first = Array.from({ length: width }, (_, c) => at(0, c))
    const below = Array.from({ length: width }, (_, c) => profile(c, 1))
    const allText = first.some(isText) && first.every((value) => isBlank(value) || isText(value))
    const numericBelow = below.some((p) => p.kind === 'number' || p.kind === 'date')
    const blankCorner = width >= 2 && isBlank(first[0]) && first.slice(1).some((value) => !isBlank(value))
    hasHeaders = (allText && numericBelow) || blankCorner
  }
  const top = hasHeaders ? 1 : 0
  const rowCount = height - top
  const profiles = Array.from({ length: width }, (_, c) => profile(c, top))

  const headerText = (c: number): string => {
    if (!hasHeaders) return ''
    const value = at(0, c)
    if (isBlank(value)) return ''
    if (isNumber(value)) {
      const format = formatAt(0, c)
      // A bare year reads "2024", not "2,024".
      return isDatePattern(format) ? formatValue(value, format) : format ? formatValue(value, format) : String(value)
    }
    return String(value)
  }

  // Categories: leading text columns, a leading date column, a column under a blank corner, or years.
  let leadingText = 0
  while (leadingText < width - 1 && profiles[leadingText].kind === 'text') leadingText += 1
  if (leadingText === 0 && width === 1 && profiles[0].kind === 'text') leadingText = 1
  const firstValues = (): Array<number | null> => Array.from({ length: rowCount }, (_, r) => toNumber(at(r + top, 0)))
  let categoryColumns: number
  if (options.categories === false) categoryColumns = 0
  else if (leadingText > 0) categoryColumns = leadingText
  // A lone column is the data itself; it cannot also be the labels.
  else if (options.categories === true) categoryColumns = width >= 2 ? 1 : 0
  else if (width < 2) categoryColumns = 0
  else if (profiles[0].kind === 'date') categoryColumns = 1
  else if (hasHeaders && isBlank(at(0, 0))) categoryColumns = 1
  else if (profiles[0].kind === 'number' && looksLikeYears(firstValues())) categoryColumns = 1
  else categoryColumns = 0
  const hasCategories = categoryColumns > 0

  const table = emptyTable()
  table.orientation = orientation
  table.hasHeaders = hasHeaders
  table.hasCategories = hasCategories
  table.rowCount = rowCount

  if (hasCategories) {
    const last = categoryColumns - 1
    const kind = profiles[last].kind
    table.categoryName = headerText(last)
    if (kind === 'date' || kind === 'number') {
      const format = profiles[last].format
      const values = Array.from({ length: rowCount }, (_, r) => toNumber(at(r + top, last)))
      const plain = kind === 'number' && !format
      table.categoryKind = kind
      table.categoryFormat = format
      table.categoryValues = values
      table.categories = values.map((value, r) => {
        if (value === null) return isBlank(at(r + top, last)) ? '' : String(at(r + top, last))
        return plain ? (Number.isInteger(value) ? String(value) : formatGeneral(value)) : formatValue(value, format)
      })
    } else {
      table.categoryKind = 'text'
      for (let c = 0; c < categoryColumns; c++) {
        const values: string[] = []
        for (let r = 0; r < rowCount; r++) {
          const value = at(r + top, c)
          // Outer levels are often written once per group: carry the label down.
          if (isBlank(value) && c < last && r > 0) values.push(values[r - 1])
          else values.push(isBlank(value) ? '' : String(value))
        }
        table.levels.push({ name: headerText(c), values })
      }
      table.categories = Array.from({ length: rowCount }, (_, r) =>
        table.levels.map((level) => level.values[r]).filter((label) => label !== '').join(' · '))
    }
  } else {
    table.categories = Array.from({ length: rowCount }, (_, r) => String(r + 1))
  }

  // Every remaining column with numbers in it is a series; text columns further right are ignored.
  for (let c = categoryColumns; c < width; c++) {
    const { kind, format } = profiles[c]
    if (kind === 'text' || kind === 'empty') continue
    const values = new Array<number | null>(rowCount)
    for (let r = 0; r < rowCount; r++) values[r] = toNumber(at(r + top, c))
    const index = table.series.length
    table.series.push({ index, name: headerText(c) || `Series ${index + 1}`, values, format })
  }
  return table
}

/** Number of data points a chart of this table draws; decides when to switch to sampled rendering. */
export function pointCount(table: ChartTable): number {
  return table.rowCount * Math.max(1, table.series.length)
}

/**
 * Joins the areas of a multi-area (Ctrl-selected) source into one range, as
 * Excel does: areas of the same height sit side by side (A1:A5 and C1:C5 are
 * read as two adjacent columns), areas of the same width are stacked; any other
 * mix keeps the first area only. When both sizes agree (a header row and one
 * data row, B1:E1 and B7:E7), areas in the same columns are stacked.
 */
export function combineAreas(areas: ReadonlyArray<RangeInput>): { input: RangeInput; combined: boolean } {
  if (areas.length <= 1) return { input: areas[0] ?? { values: [] }, combined: false }
  const heights = areas.map((a) => a.values.length)
  const widths = areas.map((a) => a.values.reduce((max, row) => Math.max(max, row.length), 0))
  const sameHeight = heights.every((h) => h === heights[0])
  const sameWidth = widths.every((w) => w === widths[0])
  if (!sameHeight && !sameWidth) return { input: areas[0], combined: false }
  const offsetsOf = (sizes: number[]) => {
    const offsets: number[] = []
    let total = 0
    for (const size of sizes) {
      offsets.push(total)
      total += size
    }
    return offsets
  }
  const locate = (offsets: number[], i: number): [number, number] => {
    let k = offsets.length - 1
    while (k > 0 && offsets[k] > i) k -= 1
    return [k, i - offsets[k]]
  }
  const lineUp = (key: 'row' | 'column') => areas.every((a) => a.at !== undefined && a.at[key] === areas[0].at?.[key])
  const stacked = !sameHeight || (sameWidth && lineUp('column') && !lineUp('row'))
  if (!stacked) {
    // Side by side: row r is the rows r of every area, one after the other.
    const offsets = offsetsOf(widths)
    const values = Array.from({ length: heights[0] }, (_, r) => areas.flatMap((a, k) => Array.from({ length: widths[k] }, (_, c) => a.values[r]?.[c] ?? null)))
    const hiddenColumns = new Set<number>()
    areas.forEach((a, k) => a.hiddenColumns?.forEach((c) => hiddenColumns.add(offsets[k] + c)))
    return {
      combined: true,
      input: {
        values,
        hiddenRows: areas[0].hiddenRows,
        hiddenColumns,
        formatAt: (r, c) => {
          const [k, local] = locate(offsets, c)
          return areas[k].formatAt?.(r, local)
        },
      },
    }
  }
  const offsets = offsetsOf(heights)
  const hiddenRows = new Set<number>()
  areas.forEach((a, k) => a.hiddenRows?.forEach((r) => hiddenRows.add(offsets[k] + r)))
  return {
    combined: true,
    input: {
      values: areas.flatMap((a) => a.values),
      hiddenRows,
      hiddenColumns: areas[0].hiddenColumns,
      formatAt: (r, c) => {
        const [k, local] = locate(offsets, r)
        return areas[k].formatAt?.(local, c)
      },
    },
  }
}
