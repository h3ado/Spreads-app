/**
 * Triple exponential smoothing (Holt-Winters, additive error, additive trend,
 * additive seasonality: "AAA") behind the FORECAST.ETS family.
 *
 * Plain numbers in, plain numbers out; no spreadsheet types, so it can be tested
 * and reasoned about on its own.
 *
 * How close is this to Excel? Microsoft documents the model (AAA) and the inputs,
 * but not how Excel picks the smoothing weights, the starting state, the seasonal
 * period or the confidence interval, so those are standard textbook choices here:
 *  - weights minimise the one-step-ahead squared error (grid search, then refinement);
 *  - the starting level, trend and seasonal pattern come from a classical decomposition;
 *  - the period is the strongest peak in the autocorrelation of the detrended series;
 *  - the interval is the analytic prediction variance of the equivalent state-space model.
 * Consequences: on a series the model fits exactly (a line, or a line plus a repeating
 * pattern) forecasts agree with Excel to rounding. On noisy data expect the same
 * direction and a similar magnitude, not the same digits; differences of a few percent
 * of the series' range are normal. No Excel reference values were available to pin it.
 */

export class EtsError extends Error {
  /** Which Excel error value the caller should return. */
  readonly code: 'num' | 'na' | 'value'
  constructor(code: 'num' | 'na' | 'value', message: string) {
    super(message)
    this.code = code
  }
}

// ---------------------------------------------------------------------------
// Timeline: sort, aggregate duplicates, find the step, fill gaps
// ---------------------------------------------------------------------------

export interface Series {
  /** Values on a regular grid, oldest first, gaps filled. */
  values: number[]
  /** Size of one grid step, in timeline units (or in months when `calendar` is set). */
  step: number
  /** True when the timeline is dates one or more whole months apart, which are not evenly spaced in days. */
  calendar: boolean
  /** Position of a timeline value on the grid: 0 is the first point, `values.length - 1` the last. */
  position: (time: number) => number
}

/** How points sharing a timestamp are combined (Excel's `aggregation` argument, 1-7). */
export const AGGREGATIONS: Record<number, (values: number[]) => number> = {
  1: (v) => v.reduce((a, b) => a + b, 0) / v.length,
  2: (v) => v.length,
  3: (v) => v.length,
  4: (v) => Math.max(...v),
  5: (v) => {
    const sorted = [...v].sort((a, b) => a - b)
    const mid = sorted.length >> 1
    return sorted.length % 2 ? sorted[mid] : (sorted[mid - 1] + sorted[mid]) / 2
  },
  6: (v) => Math.min(...v),
  7: (v) => v.reduce((a, b) => a + b, 0),
}

const MS_PER_DAY = 86_400_000
const EXCEL_EPOCH_MS = Date.UTC(1899, 11, 30)
/** Excel tolerates up to this share of the timeline missing before it gives up. */
const MAX_MISSING_SHARE = 0.3

interface YearMonthDay { year: number; month: number; day: number; daysInMonth: number }

function serialToDate(serial: number): YearMonthDay {
  const date = new Date(EXCEL_EPOCH_MS + Math.floor(serial) * MS_PER_DAY)
  const year = date.getUTCFullYear()
  const month = date.getUTCMonth()
  return { year, month, day: date.getUTCDate(), daysInMonth: new Date(Date.UTC(year, month + 1, 0)).getUTCDate() }
}

const isWhole = (ratio: number) => Math.abs(ratio - Math.round(ratio)) < 1e-6 * Math.max(1, Math.abs(ratio))

/**
 * Month-spaced dates (the 1st of each month, each month end, each quarter end...) as a
 * count of months, or null when the timeline is not of that kind.
 */
function calendarMonths(times: number[]): { index: number[]; position: (time: number) => number } | null {
  if (times.some((t) => !Number.isInteger(t) || t < 61)) return null
  const dates = times.map(serialToDate)
  const sameDay = dates.every((d) => d.day === dates[0].day)
  const monthEnds = dates.every((d) => d.day === d.daysInMonth)
  if (!sameDay && !monthEnds) return null
  const months = dates.map((d) => d.year * 12 + d.month)
  if (months.some((m, i) => i > 0 && m <= months[i - 1])) return null
  const anchorDay = dates[0].day
  const position = (time: number) => {
    const d = serialToDate(time)
    // Part of the way through a month counts proportionally, measured from the timeline's day of month.
    const anchor = monthEnds ? d.daysInMonth : Math.min(anchorDay, d.daysInMonth)
    return d.year * 12 + d.month + (d.day - anchor + (time - Math.floor(time))) / d.daysInMonth
  }
  return { index: months, position }
}

export function prepareSeries(values: number[], timeline: number[], fillWithZeros: boolean, aggregation: number): Series {
  if (values.length !== timeline.length) throw new EtsError('na', 'values and timeline differ in size')
  const aggregate = AGGREGATIONS[aggregation]
  if (!aggregate) throw new EtsError('num', 'aggregation must be 1 to 7')

  const groups = new Map<number, number[]>()
  timeline.forEach((time, i) => {
    const group = groups.get(time)
    if (group) group.push(values[i])
    else groups.set(time, [values[i]])
  })
  const times = [...groups.keys()].sort((a, b) => a - b)
  if (times.length < 2) throw new EtsError('num', 'at least two distinct points in time are needed')
  const points = times.map((time) => aggregate(groups.get(time)!))

  // Positions on an integer grid, either in timeline units or in calendar months.
  let grid: number[]
  let step: number
  let position: (time: number) => number
  let calendar = false
  const gaps = times.slice(1).map((time, i) => time - times[i])
  const smallest = Math.min(...gaps)
  if (gaps.every((gap) => isWhole(gap / smallest))) {
    step = smallest
    grid = times.map((time) => Math.round((time - times[0]) / step))
    position = (time) => (time - times[0]) / step
  } else {
    const months = calendarMonths(times)
    if (!months) throw new EtsError('num', 'the timeline has no constant step')
    const monthGaps = months.index.slice(1).map((m, i) => m - months.index[i])
    step = Math.min(...monthGaps)
    if (!monthGaps.every((gap) => gap % step === 0)) throw new EtsError('num', 'the timeline has no constant step')
    grid = months.index.map((m) => (m - months.index[0]) / step)
    position = (time) => (months.position(time) - months.position(times[0])) / step
    calendar = true
  }

  const length = grid[grid.length - 1] + 1
  if ((length - grid.length) / length > MAX_MISSING_SHARE) throw new EtsError('num', 'more than 30% of the timeline is missing')

  const filled = new Array<number>(length).fill(0)
  for (let i = 0; i < grid.length; i++) {
    filled[grid[i]] = points[i]
    if (i === 0 || fillWithZeros) continue
    // A gap is completed on the straight line between its neighbours.
    const from = grid[i - 1]
    const span = grid[i] - from
    for (let k = 1; k < span; k++) filled[from + k] = points[i - 1] + ((points[i] - points[i - 1]) * k) / span
  }
  return { values: filled, step, calendar, position }
}

// ---------------------------------------------------------------------------
// Seasonal period
// ---------------------------------------------------------------------------

function linearFit(y: number[]): { intercept: number; slope: number } {
  const n = y.length
  const meanX = (n - 1) / 2
  const meanY = y.reduce((a, b) => a + b, 0) / n
  let sxy = 0
  let sxx = 0
  for (let i = 0; i < n; i++) {
    sxy += (i - meanX) * (y[i] - meanY)
    sxx += (i - meanX) ** 2
  }
  const slope = sxx === 0 ? 0 : sxy / sxx
  return { intercept: meanY - slope * meanX, slope }
}

/** Longest period Excel accepts: the hours in a year. */
export const MAX_SEASONALITY = 8760

/**
 * Length of the repeating pattern, or 1 when there is none.
 * The trend is removed first, then the lag with the strongest autocorrelation wins,
 * provided it is a genuine peak and stronger than chance would produce.
 */
export function detectSeasonality(y: number[]): number {
  const n = y.length
  const { intercept, slope } = linearFit(y)
  const residual = y.map((value, i) => value - intercept - slope * i)
  const variance = residual.reduce((sum, r) => sum + r * r, 0)
  const scale = Math.max(...y.map(Math.abs), 1)
  if (variance <= 1e-18 * n * scale * scale) return 1

  const maxLag = Math.min(Math.floor(n / 2), MAX_SEASONALITY)
  const correlation = (lag: number) => {
    let sum = 0
    for (let i = lag; i < n; i++) sum += residual[i] * residual[i - lag]
    return sum / variance
  }
  const r: number[] = []
  for (let lag = 0; lag <= maxLag + 1 && lag < n; lag++) r[lag] = correlation(lag)

  const threshold = 1.96 / Math.sqrt(n)
  let best = 1
  let bestValue = threshold
  for (let lag = 2; lag <= maxLag; lag++) {
    const peak = r[lag] > r[lag - 1] && r[lag] >= (r[lag + 1] ?? -Infinity)
    if (peak && r[lag] > bestValue) {
      best = lag
      bestValue = r[lag]
    }
  }
  return best
}

// ---------------------------------------------------------------------------
// Model
// ---------------------------------------------------------------------------

export interface EtsFit {
  alpha: number
  beta: number
  gamma: number
  /** Seasonal period in grid steps; 1 means the model has no seasonal part. */
  period: number
  /** One-step-ahead forecast of every point, made from the points before it. */
  fitted: number[]
  mae: number
  rmse: number
  /** Mean absolute error relative to a "same as last time" forecast; null when the series never changes. */
  mase: number | null
  smape: number
  level: number
  trend: number
  /** The last `period` seasonal states, in time order. */
  seasonal: number[]
}

interface InitialState { level: number; trend: number; seasonal: number[] }

function initialState(y: number[], period: number): InitialState {
  if (period <= 1) {
    const { intercept, slope } = linearFit(y)
    // State just before the first point, so the first forecast is the fitted line at 0.
    return { level: intercept - slope, trend: slope, seasonal: [0] }
  }
  const cycles = Math.floor(y.length / period)
  const cycleMean = (k: number) => y.slice(k * period, (k + 1) * period).reduce((a, b) => a + b, 0) / period
  const trend = (cycleMean(cycles - 1) - cycleMean(0)) / ((cycles - 1) * period)
  let base = cycleMean(0) - (trend * (period - 1)) / 2
  const seasonal = new Array<number>(period).fill(0)
  for (let i = 0; i < period; i++) {
    for (let k = 0; k < cycles; k++) seasonal[i] += y[k * period + i] - (base + trend * (k * period + i))
    seasonal[i] /= cycles
  }
  // Seasonal effects are measured around the level, so they must sum to zero.
  const offset = seasonal.reduce((a, b) => a + b, 0) / period
  base += offset
  return { level: base - trend, trend, seasonal: seasonal.map((s) => s - offset) }
}

interface Run { sse: number; fitted: number[]; level: number; trend: number; seasonal: number[] }

function run(y: number[], period: number, start: InitialState, alpha: number, beta: number, gamma: number, keep: boolean): Run {
  let level = start.level
  let trend = start.trend
  const seasonal = [...start.seasonal]
  const fitted: number[] = keep ? new Array<number>(y.length) : []
  let sse = 0
  for (let t = 0; t < y.length; t++) {
    const slot = t % period
    const season = seasonal[slot]
    const forecast = level + trend + season
    const err = y[t] - forecast
    sse += err * err
    if (keep) fitted[t] = forecast
    const previous = level
    level = alpha * (y[t] - season) + (1 - alpha) * (level + trend)
    trend = beta * (level - previous) + (1 - beta) * trend
    seasonal[slot] = gamma * (y[t] - level) + (1 - gamma) * season
  }
  // Rotate so index 0 is the season of the step right after the data.
  const next = y.length % period
  return { sse, fitted, level, trend, seasonal: [...seasonal.slice(next), ...seasonal.slice(0, next)] }
}

export function fitEts(y: number[], requestedPeriod: number): EtsFit {
  // A pattern needs two full cycles to be told apart from noise; otherwise forecast the trend alone.
  const period = requestedPeriod >= 2 && y.length >= 2 * requestedPeriod ? requestedPeriod : 1
  const seasonalModel = period > 1
  const start = initialState(y, period)
  const sse = (a: number, b: number, g: number) => run(y, period, start, a, b, seasonalModel ? g : 0, false).sse

  // Coarse grid over the unit cube, then shrink a pattern search around the best corner.
  let best = { a: 0, b: 0, g: 0, value: Infinity }
  const gammas = seasonalModel ? 10 : 0
  for (let i = 0; i <= 10; i++) {
    for (let j = 0; j <= 10; j++) {
      for (let k = 0; k <= gammas; k++) {
        const value = sse(i / 10, j / 10, k / 10)
        if (value < best.value) best = { a: i / 10, b: j / 10, g: k / 10, value }
      }
    }
  }
  const clamp = (x: number) => Math.min(1, Math.max(0, x))
  for (let stepSize = 0.05; stepSize > 1e-5; stepSize /= 2) {
    let improved = true
    while (improved) {
      improved = false
      for (const [da, db, dg] of [[1, 0, 0], [-1, 0, 0], [0, 1, 0], [0, -1, 0], [0, 0, 1], [0, 0, -1]]) {
        if (dg !== 0 && !seasonalModel) continue
        const a = clamp(best.a + da * stepSize)
        const b = clamp(best.b + db * stepSize)
        const g = clamp(best.g + dg * stepSize)
        const value = sse(a, b, g)
        if (value < best.value * (1 - 1e-12)) {
          best = { a, b, g, value }
          improved = true
        }
      }
    }
  }

  const final = run(y, period, start, best.a, best.b, seasonalModel ? best.g : 0, true)
  const n = y.length
  let absolute = 0
  let naive = 0
  let symmetric = 0
  for (let t = 0; t < n; t++) {
    const err = Math.abs(y[t] - final.fitted[t])
    absolute += err
    if (t > 0) naive += Math.abs(y[t] - y[t - 1])
    const size = Math.abs(y[t]) + Math.abs(final.fitted[t])
    if (size > 0) symmetric += (2 * err) / size
  }
  const mae = absolute / n
  const naiveMae = naive / (n - 1)
  return {
    alpha: best.a,
    beta: best.b,
    gamma: seasonalModel ? best.g : 0,
    period,
    fitted: final.fitted,
    mae,
    rmse: Math.sqrt(final.sse / n),
    mase: naiveMae > 0 ? mae / naiveMae : null,
    smape: symmetric / n,
    level: final.level,
    trend: final.trend,
    seasonal: final.seasonal,
  }
}

function between(steps: number, at: (whole: number) => number): number {
  const low = Math.floor(steps)
  const share = steps - low
  return share === 0 ? at(low) : at(low) + share * (at(low + 1) - at(low))
}

/** Forecast `steps` grid steps after the last point. Between whole steps it follows a straight line. */
export function forecast(fit: EtsFit, steps: number): number {
  const whole = (h: number) => (h <= 0 ? fit.fitted[fit.fitted.length - 1] : fit.level + h * fit.trend + fit.seasonal[(h - 1) % fit.period])
  return between(steps, whole)
}

/**
 * Standard deviation of the forecast error `steps` ahead: one-step error grows as later
 * shocks accumulate in the level, the trend and (every `period` steps) the seasonal state.
 */
export function forecastDeviation(fit: EtsFit, steps: number): number {
  const whole = (h: number) => {
    let variance = 1
    for (let j = 1; j < h; j++) {
      const c = fit.alpha * (1 + j * fit.beta) + (fit.period > 1 && j % fit.period === 0 ? fit.gamma * (1 - fit.alpha) : 0)
      variance += c * c
    }
    return fit.rmse * Math.sqrt(variance)
  }
  return between(Math.max(steps, 0), whole)
}

/** Inverse of the standard normal cumulative distribution (Acklam's rational approximation, relative error below 1.2e-9). */
export function normalInverse(p: number): number {
  const a = [-3.969683028665376e1, 2.209460984245205e2, -2.759285104469687e2, 1.38357751867269e2, -3.066479806614716e1, 2.506628277459239]
  const b = [-5.447609879822406e1, 1.615858368580409e2, -1.556989798598866e2, 6.680131188771972e1, -1.328068155288572e1]
  const c = [-7.784894002430293e-3, -3.223964580411365e-1, -2.400758277161838, -2.549732539343734, 4.374664141464968, 2.938163982698783]
  const d = [7.784695709041462e-3, 3.224671290700398e-1, 2.445134137142996, 3.754408661907416]
  const low = 0.02425
  let x: number
  if (p < low) {
    const q = Math.sqrt(-2 * Math.log(p))
    x = (((((c[0] * q + c[1]) * q + c[2]) * q + c[3]) * q + c[4]) * q + c[5]) / ((((d[0] * q + d[1]) * q + d[2]) * q + d[3]) * q + 1)
  } else if (p <= 1 - low) {
    const q = p - 0.5
    const r = q * q
    x = ((((((a[0] * r + a[1]) * r + a[2]) * r + a[3]) * r + a[4]) * r + a[5]) * q) / (((((b[0] * r + b[1]) * r + b[2]) * r + b[3]) * r + b[4]) * r + 1)
  } else {
    const q = Math.sqrt(-2 * Math.log(1 - p))
    x = -(((((c[0] * q + c[1]) * q + c[2]) * q + c[3]) * q + c[4]) * q + c[5]) / ((((d[0] * q + d[1]) * q + d[2]) * q + d[3]) * q + 1)
  }
  return x
}
