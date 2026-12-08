/**
 * Forecast Sheet, the pure part: reading a date/value series out of a
 * selection, working out the step of its timeline, and laying out the result
 * table whose formulas (FORECAST.ETS and friends) do the forecasting.
 */
import type { CellValue } from './refs'

const MS_PER_DAY = 86_400_000
const EXCEL_EPOCH_MS = Date.UTC(1899, 11, 30)

/** Excel date serial -> ISO `yyyy-mm-dd` (the 1900 date system, valid from March 1900 on). */
export function serialToISO(serial: number): string {
  return new Date(EXCEL_EPOCH_MS + Math.floor(serial) * MS_PER_DAY).toISOString().slice(0, 10)
}

/** ISO `yyyy-mm-dd` -> Excel date serial, or null when the text is not a real date. */
export function isoToSerial(text: string): number | null {
  const match = /^(\d{4})-(\d{1,2})-(\d{1,2})$/.exec(text.trim())
  if (!match) return null
  const [year, month, day] = [Number(match[1]), Number(match[2]), Number(match[3])]
  const date = new Date(Date.UTC(year, month - 1, day))
  if (date.getUTCFullYear() !== year || date.getUTCMonth() !== month - 1 || date.getUTCDate() !== day) return null
  return Math.round((date.getTime() - EXCEL_EPOCH_MS) / MS_PER_DAY)
}

// ---------------------------------------------------------------------------
// Reading the selection
// ---------------------------------------------------------------------------

export interface Series {
  timeline: number[]
  values: number[]
  timelineLabel: string
  valueLabel: string
  /** Rows (or columns) of the selection left out because they lacked a number on either side. */
  skipped: number
}

const isNumber = (value: CellValue): value is number => typeof value === 'number' && Number.isFinite(value)

/**
 * A two-column (or two-row) block as a series. The first line may be headers. Which of the two
 * is the timeline: the one flagged as dates when exactly one is, otherwise the first.
 * Throws a message for the user when the block is not a series.
 */
export function readSeries(grid: CellValue[][], dateColumns: [boolean, boolean] = [false, false]): Series {
  const rows = grid.length
  const columns = grid[0]?.length ?? 0
  let pairs: Array<[CellValue, CellValue]>
  if (columns === 2 && rows >= 2) pairs = grid.map((row) => [row[0], row[1]])
  else if (rows === 2 && columns >= 2) pairs = grid[0].map((value, i) => [value, grid[1][i]])
  else throw new Error('Select two columns (or two rows): a timeline of dates or numbers, and the values to forecast.')

  const header = pairs.length > 0 && (!isNumber(pairs[0][0]) || !isNumber(pairs[0][1])) && pairs[0].some((value) => typeof value === 'string' && value !== '')
  const labels = header ? pairs[0] : [null, null]
  const body = header ? pairs.slice(1) : pairs
  const swap = dateColumns[1] && !dateColumns[0]
  const [t, v] = swap ? [1, 0] : [0, 1]
  const kept = body.filter((pair) => isNumber(pair[t]) && isNumber(pair[v]))
  if (kept.length < 3) throw new Error('A forecast needs at least three points that have both a date (or number) and a value.')
  return {
    timeline: kept.map((pair) => pair[t] as number),
    values: kept.map((pair) => pair[v] as number),
    timelineLabel: typeof labels[t] === 'string' && labels[t] ? String(labels[t]) : 'Timeline',
    valueLabel: typeof labels[v] === 'string' && labels[v] ? String(labels[v]) : 'Values',
    skipped: body.length - kept.length,
  }
}

// ---------------------------------------------------------------------------
// Timeline step
// ---------------------------------------------------------------------------

export type TimelineUnit = 'day' | 'week' | 'month' | 'quarter' | 'year' | 'number'

export interface TimelineStep {
  /** `fixed`: a constant number of days (or plain units). `calendar`: a constant number of months. */
  kind: 'fixed' | 'calendar'
  /** Days or units for `fixed`, months for `calendar`. */
  step: number
  unit: TimelineUnit
  /** For calendar steps on the last day of each month. */
  monthEnd: boolean
  /** Points of the regular grid between the first and last time that have no data. */
  missing: number
  /** Times that occur more than once. */
  duplicates: number
}

const isWhole = (ratio: number) => Math.abs(ratio - Math.round(ratio)) < 1e-6 * Math.max(1, Math.abs(ratio))

function ymd(serial: number) {
  const date = new Date(EXCEL_EPOCH_MS + Math.floor(serial) * MS_PER_DAY)
  const year = date.getUTCFullYear()
  const month = date.getUTCMonth()
  return { year, month, day: date.getUTCDate(), daysInMonth: new Date(Date.UTC(year, month + 1, 0)).getUTCDate() }
}

/** Describes a step for the dialog: "month", "2 weeks", "5 days". */
export function describeStep(step: TimelineStep): string {
  const plural = (n: number, word: string) => (n === 1 ? word : `${n} ${word}s`)
  if (step.unit === 'week') return plural(step.step / 7, 'week')
  if (step.unit === 'quarter') return plural(step.step / 3, 'quarter')
  if (step.unit === 'year') return plural(step.step / 12, 'year')
  if (step.unit === 'number') return `step of ${step.step}`
  return plural(step.step, step.unit)
}

/**
 * The step of a timeline, the same way FORECAST.ETS sees it (src/functions/ets-model.ts): the
 * smallest gap when every gap is a multiple of it, otherwise month-spaced dates. Null when the
 * timeline has no constant step, in which case the forecast functions return #NUM! too.
 */
export function detectTimeline(times: number[], isDate: boolean): TimelineStep | null {
  const unique = [...new Set(times)].sort((a, b) => a - b)
  if (unique.length < 2) return null
  const duplicates = times.length - unique.length
  const gaps = unique.slice(1).map((time, i) => time - unique[i])
  const smallest = Math.min(...gaps)
  // Dates a month or more apart are read as calendar steps first: three Junes in a row are
  // "yearly" even when no leap day happens to fall between them and the gaps are all 365 days.
  const calendar = isDate && smallest >= 28 ? calendarStep(unique, duplicates) : null
  if (calendar) return calendar
  if (gaps.every((gap) => isWhole(gap / smallest))) {
    const points = Math.round((unique[unique.length - 1] - unique[0]) / smallest) + 1
    const unit: TimelineUnit = !isDate ? 'number' : Number.isInteger(smallest) && smallest % 7 === 0 ? 'week' : 'day'
    return { kind: 'fixed', step: smallest, unit, monthEnd: false, missing: points - unique.length, duplicates }
  }
  return null
}

function calendarStep(unique: number[], duplicates: number): TimelineStep | null {
  if (unique.some((time) => !Number.isInteger(time) || time < 61)) return null
  const dates = unique.map(ymd)
  const sameDay = dates.every((date) => date.day === dates[0].day)
  const monthEnd = dates.every((date) => date.day === date.daysInMonth)
  if (!sameDay && !monthEnd) return null
  const months = dates.map((date) => date.year * 12 + date.month)
  const monthGaps = months.slice(1).map((month, i) => month - months[i])
  const step = Math.min(...monthGaps)
  if (step <= 0 || !monthGaps.every((gap) => gap % step === 0)) return null
  const unit: TimelineUnit = step % 12 === 0 ? 'year' : step % 3 === 0 ? 'quarter' : 'month'
  const points = (months[months.length - 1] - months[0]) / step + 1
  return { kind: 'calendar', step, unit, monthEnd: monthEnd && !sameDay, missing: points - unique.length, duplicates }
}

/** The next `count` points of a timeline after `last`. */
export function extendTimeline(last: number, step: TimelineStep, count: number): number[] {
  if (step.kind === 'fixed') return Array.from({ length: count }, (_, k) => last + (k + 1) * step.step)
  const start = ymd(last)
  return Array.from({ length: count }, (_, k) => {
    const month = start.year * 12 + start.month + (k + 1) * step.step
    const year = Math.floor(month / 12)
    const days = new Date(Date.UTC(year, (month % 12) + 1, 0)).getUTCDate()
    // The 31st becomes the last day of shorter months, as EDATE does.
    const day = step.monthEnd ? days : Math.min(start.day, days)
    return Math.round((Date.UTC(year, month % 12, day) - EXCEL_EPOCH_MS) / MS_PER_DAY)
  })
}

/** How many steps it takes to reach `end` from `last` (at least 1), for a "forecast end" the user typed. */
export function periodsUntil(last: number, end: number, step: TimelineStep): number {
  if (step.kind === 'fixed') return Math.max(1, Math.ceil((end - last) / step.step - 1e-9))
  const a = ymd(last)
  const b = ymd(end)
  const months = (b.year * 12 + b.month) - (a.year * 12 + a.month) + (b.day > a.day && !step.monthEnd ? 1 : 0)
  return Math.max(1, Math.ceil(months / step.step))
}

/** A horizon about a third as long as the history, like the one Excel proposes. */
export function defaultPeriods(points: number): number {
  return Math.max(3, Math.min(Math.round(points / 3), 1000))
}

// ---------------------------------------------------------------------------
// The forecast table
// ---------------------------------------------------------------------------

export const AGGREGATIONS = { average: 1, count: 2, counta: 3, max: 4, median: 5, min: 6, sum: 7 } as const
export type Aggregation = keyof typeof AGGREGATIONS

export interface ForecastOptions {
  method: 'ets' | 'linear'
  /** `auto` lets FORECAST.ETS detect the season length; 0 turns seasonality off. */
  seasonality: 'auto' | number
  /** How gaps in the timeline are filled. */
  completion: 'interpolate' | 'zeros'
  /** How values sharing a timestamp are combined. */
  aggregation: Aggregation
  /** Confidence level of the bounds, e.g. 0.95. */
  confidence: number
  bounds: boolean
  /** Number of future points. */
  periods: number
}

export const defaultForecastOptions = (points: number): ForecastOptions => ({
  method: 'ets', seasonality: 'auto', completion: 'interpolate', aggregation: 'average', confidence: 0.95, bounds: true, periods: defaultPeriods(points),
})

/** The message to show instead of creating the sheet, or null. */
export function forecastProblem(series: Series, step: TimelineStep | null, options: ForecastOptions): string | null {
  if (!step) return 'The timeline has no consistent step. Dates must be evenly spaced: every day, week, month, quarter or year.'
  // FORECAST.ETS gives up (#NUM!) when more than 30% of the timeline has no data.
  const points = series.timeline.length - step.duplicates + step.missing
  if (options.method === 'ets' && step.missing / points > 0.3) return 'Too much of the timeline is missing: more than 30% of its points have no data.'
  if (!Number.isInteger(options.periods) || options.periods < 1) return 'Forecast end must be after the last point of the timeline.'
  if (options.periods > 5000) return 'Forecast end is too far away: at most 5,000 points can be forecast.'
  if (!(options.confidence > 0 && options.confidence < 1)) return 'Confidence interval must be between 0% and 100%.'
  if (options.seasonality !== 'auto' && (!Number.isInteger(options.seasonality) || options.seasonality < 0 || options.seasonality > 8760)) {
    return 'Seasonality must be a whole number from 0 to 8760.'
  }
  if (options.method === 'linear' && series.timeline.length < 3) return 'A linear forecast needs at least three points.'
  return null
}

export interface ForecastCell {
  v?: CellValue
  f?: string
}

export interface ForecastTable {
  headers: string[]
  /** Row by row, headers first. */
  rows: ForecastCell[][]
  historyRows: number
  futureRows: number
}

/**
 * The table Excel's Forecast Sheet creates: the history, then future dates with a forecast
 * formula and (optionally) confidence bounds in each row. Rows are 1-based in formulas, with the
 * headers in row 1 and the table starting in column A.
 */
export function buildForecastTable(series: Series, step: TimelineStep, options: ForecastOptions): ForecastTable {
  const order = series.timeline.map((_, i) => i).sort((a, b) => series.timeline[a] - series.timeline[b])
  const n = order.length
  const last = n + 1
  const values = `$B$2:$B$${last}`
  const timeline = `$A$2:$A$${last}`
  const headers = [series.timelineLabel, series.valueLabel, `Forecast(${series.valueLabel})`]
  if (options.bounds) headers.push(`Lower Confidence Bound(${series.valueLabel})`, `Upper Confidence Bound(${series.valueLabel})`)

  const season = options.seasonality === 'auto' ? 1 : options.seasonality
  const completion = options.completion === 'zeros' ? 0 : 1
  const aggregation = AGGREGATIONS[options.aggregation]
  const forecast = (row: number) => (options.method === 'ets'
    ? `=FORECAST.ETS(A${row},${values},${timeline},${season},${completion},${aggregation})`
    : `=FORECAST.LINEAR(A${row},${values},${timeline})`)
  // Half-width of the interval. For the straight line it is the usual prediction interval of a regression.
  const margin = (row: number) => (options.method === 'ets'
    ? `FORECAST.ETS.CONFINT(A${row},${values},${timeline},${options.confidence},${season},${completion},${aggregation})`
    : `T.INV.2T(${Number((1 - options.confidence).toPrecision(12))},COUNT(${values})-2)*STEYX(${values},${timeline})*SQRT(1+1/COUNT(${values})+(A${row}-AVERAGE(${timeline}))^2/DEVSQ(${timeline}))`)

  const rows: ForecastCell[][] = [headers.map((v) => ({ v }))]
  order.forEach((index, i) => {
    const row: ForecastCell[] = [{ v: series.timeline[index] }, { v: series.values[index] }]
    // The forecast and its bounds start from the last actual value, so the lines join up in a chart.
    if (i === n - 1) {
      row.push({ f: `=B${last}` })
      if (options.bounds) row.push({ f: `=B${last}` }, { f: `=B${last}` })
    }
    rows.push(row)
  })
  extendTimeline(series.timeline[order[n - 1]], step, options.periods).forEach((time, k) => {
    const r = last + 1 + k
    const row: ForecastCell[] = [{ v: time }, {}, { f: forecast(r) }]
    if (options.bounds) row.push({ f: `=C${r}-${margin(r)}` }, { f: `=C${r}+${margin(r)}` })
    rows.push(row)
  })
  return { headers, rows, historyRows: n, futureRows: options.periods }
}
