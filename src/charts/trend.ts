/**
 * Trendlines and error bars as Excel computes them, in plain arithmetic so the
 * numbers can be tested against independent results.
 *
 * Trendline types (Excel's Format Trendline):
 * - linear       y = a·x + b
 * - exponential  y = c·e^(b·x)   (least squares on ln y; needs y > 0)
 * - logarithmic  y = c·ln(x) + b (needs x > 0)
 * - polynomial   y = Σ aₖ·xᵏ, order 2–6
 * - power        y = c·x^b       (least squares on ln x, ln y; needs x, y > 0)
 * - moving average of the last n points, drawn from point n on.
 * R² is computed where the fit is linear: on ln y for exponential and power, as
 * Excel does. With "set intercept" the constant is fixed and R² is measured
 * against that constant (Excel's no-constant LINEST convention when it is 0).
 */

export type TrendType = 'linear' | 'exponential' | 'logarithmic' | 'polynomial' | 'power' | 'movingAverage'

export const TREND_LABELS: Record<TrendType, string> = {
  linear: 'Linear',
  exponential: 'Exponential',
  logarithmic: 'Logarithmic',
  polynomial: 'Polynomial',
  power: 'Power',
  movingAverage: 'Moving average',
}

export interface TrendOptions {
  type: TrendType
  /** Polynomial order, 2–6. */
  order?: number
  /** Moving-average period, 2 or more. */
  period?: number
  /** Fixed value of y at x = 0 (linear, polynomial, exponential). `null` fits it. */
  intercept?: number | null
}

export interface TrendFit {
  type: TrendType
  /**
   * Coefficients: linear/polynomial `[a0, a1, …]` (constant first); exponential
   * `[c, b]` for c·e^(bx); logarithmic `[b, c]` for c·ln x + b; power `[c, b]` for c·x^b.
   */
  coefficients: number[]
  r2: number
  n: number
  /** Evaluates the fitted curve. */
  at(x: number): number
}

/** Solves A·x = b by Gaussian elimination with partial pivoting. `null` when singular. */
export function solve(matrix: number[][], vector: number[]): number[] | null {
  const n = vector.length
  const a = matrix.map((row, i) => [...row, vector[i]])
  for (let col = 0; col < n; col++) {
    let pivot = col
    for (let r = col + 1; r < n; r++) if (Math.abs(a[r][col]) > Math.abs(a[pivot][col])) pivot = r
    if (Math.abs(a[pivot][col]) < 1e-12) return null
    ;[a[col], a[pivot]] = [a[pivot], a[col]]
    for (let r = col + 1; r < n; r++) {
      const f = a[r][col] / a[col][col]
      for (let c = col; c <= n; c++) a[r][c] -= f * a[col][c]
    }
  }
  const x = new Array<number>(n).fill(0)
  for (let r = n - 1; r >= 0; r--) {
    let sum = a[r][n]
    for (let c = r + 1; c < n; c++) sum -= a[r][c] * x[c]
    x[r] = sum / a[r][r]
  }
  return x
}

/**
 * Least-squares polynomial `Σ aₖ xᵏ` of the given degree (degree 1 is a line).
 * With `fixed`, a0 is that value and only a1…ad are fitted. X is centred and
 * scaled while solving so dates (x ≈ 45,000) and order 6 stay well conditioned;
 * the coefficients are then expanded back to powers of x.
 */
export function polyFit(xs: ReadonlyArray<number>, ys: ReadonlyArray<number>, degree: number, fixed: number | null = null): number[] | null {
  const n = xs.length
  if (n < degree + (fixed === null ? 1 : 0) || n === 0) return null
  if (fixed !== null) {
    // y − c = Σ_{k≥1} aₖ xᵏ: no centring possible (the constant is pinned at x = 0), but scaling is.
    let s = 0
    for (const x of xs) s = Math.max(s, Math.abs(x))
    if (s === 0) return null
    const m = degree
    const ata = Array.from({ length: m }, () => new Array<number>(m).fill(0))
    const aty = new Array<number>(m).fill(0)
    for (let i = 0; i < n; i++) {
      const t = xs[i] / s
      const powers = Array.from({ length: m }, (_, k) => t ** (k + 1))
      for (let r = 0; r < m; r++) {
        aty[r] += powers[r] * (ys[i] - fixed)
        for (let c = 0; c < m; c++) ata[r][c] += powers[r] * powers[c]
      }
    }
    const scaled = solve(ata, aty)
    if (!scaled) return null
    return [fixed, ...scaled.map((v, k) => v / s ** (k + 1))]
  }
  const mean = xs.reduce((a, b) => a + b, 0) / n
  let s = 0
  for (const x of xs) s = Math.max(s, Math.abs(x - mean))
  if (s === 0) s = 1
  const m = degree + 1
  const ata = Array.from({ length: m }, () => new Array<number>(m).fill(0))
  const aty = new Array<number>(m).fill(0)
  for (let i = 0; i < n; i++) {
    const t = (xs[i] - mean) / s
    const powers = Array.from({ length: m }, (_, k) => t ** k)
    for (let r = 0; r < m; r++) {
      aty[r] += powers[r] * ys[i]
      for (let c = 0; c < m; c++) ata[r][c] += powers[r] * powers[c]
    }
  }
  const b = solve(ata, aty)
  if (!b) return null
  // Σ bⱼ ((x − mean)/s)^j expanded: coefficient of x^k is Σ_j bⱼ C(j,k) (−mean)^(j−k) / s^j.
  const out = new Array<number>(m).fill(0)
  for (let j = 0; j < m; j++) {
    for (let k = 0; k <= j; k++) out[k] += b[j] * binomial(j, k) * (-mean) ** (j - k) / s ** j
  }
  return out
}

function binomial(n: number, k: number): number {
  let r = 1
  for (let i = 1; i <= k; i++) r = (r * (n - k + i)) / i
  return r
}

export function polyAt(coefficients: ReadonlyArray<number>, x: number): number {
  let y = 0
  for (let k = coefficients.length - 1; k >= 0; k--) y = y * x + coefficients[k]
  return y
}

/** 1 − SSE/SST, with SST around `center` (the mean, or a fixed intercept). */
function rSquared(actual: ReadonlyArray<number>, fitted: ReadonlyArray<number>, center: number | null): number {
  const n = actual.length
  const mean = center ?? actual.reduce((a, b) => a + b, 0) / n
  let sse = 0
  let sst = 0
  for (let i = 0; i < n; i++) {
    sse += (actual[i] - fitted[i]) ** 2
    sst += (actual[i] - mean) ** 2
  }
  return sst === 0 ? 1 : 1 - sse / sst
}

/** Fits a trendline to the points. `null` when the type cannot fit this data (too few points, non-positive values). */
export function fitTrend(points: ReadonlyArray<readonly [number, number]>, options: TrendOptions): TrendFit | null {
  const pts = points.filter(([x, y]) => Number.isFinite(x) && Number.isFinite(y))
  const xs = pts.map((p) => p[0])
  const ys = pts.map((p) => p[1])
  const n = pts.length
  const fixed = options.intercept ?? null
  switch (options.type) {
    case 'linear':
    case 'polynomial': {
      const degree = options.type === 'linear' ? 1 : Math.min(6, Math.max(2, Math.round(options.order ?? 2)))
      if (n < (options.type === 'linear' ? 2 : degree + 1)) return null
      const c = polyFit(xs, ys, degree, fixed)
      if (!c) return null
      const at = (x: number) => polyAt(c, x)
      return { type: options.type, coefficients: c, r2: rSquared(ys, xs.map(at), fixed), n, at }
    }
    case 'exponential': {
      if (n < 2 || ys.some((y) => y <= 0)) return null
      const c = polyFit(xs, ys.map(Math.log), 1, fixed !== null && fixed > 0 ? Math.log(fixed) : null)
      if (!c) return null
      const [lnC, b] = c
      const at = (x: number) => Math.exp(lnC) * Math.exp(b * x)
      return { type: 'exponential', coefficients: [Math.exp(lnC), b], r2: rSquared(ys.map(Math.log), xs.map((x) => lnC + b * x), fixed !== null && fixed > 0 ? lnC : null), n, at }
    }
    case 'logarithmic': {
      if (n < 2 || xs.some((x) => x <= 0)) return null
      const lx = xs.map(Math.log)
      const c = polyFit(lx, ys, 1)
      if (!c) return null
      const [b, k] = c
      const at = (x: number) => k * Math.log(x) + b
      return { type: 'logarithmic', coefficients: [b, k], r2: rSquared(ys, lx.map((v) => k * v + b), null), n, at }
    }
    case 'power': {
      if (n < 2 || xs.some((x) => x <= 0) || ys.some((y) => y <= 0)) return null
      const lx = xs.map(Math.log)
      const ly = ys.map(Math.log)
      const c = polyFit(lx, ly, 1)
      if (!c) return null
      const [lnC, b] = c
      const at = (x: number) => Math.exp(lnC) * x ** b
      return { type: 'power', coefficients: [Math.exp(lnC), b], r2: rSquared(ly, lx.map((v) => lnC + b * v), null), n, at }
    }
    case 'movingAverage': {
      const period = Math.max(2, Math.round(options.period ?? 2))
      if (n < period) return null
      const at = (x: number) => {
        // The average of the `period` points ending at the one at (or just before) x.
        let index = -1
        for (let i = 0; i < n; i++) if (xs[i] <= x) index = i
        if (index < period - 1) return Number.NaN
        let sum = 0
        for (let i = index - period + 1; i <= index; i++) sum += ys[i]
        return sum / period
      }
      return { type: 'movingAverage', coefficients: [period], r2: Number.NaN, n, at }
    }
  }
}

/** Moving-average points as Excel draws them: one per point from the n-th on, at that point's X. */
export function movingAverage(points: ReadonlyArray<readonly [number, number]>, period: number): Array<[number, number]> {
  const out: Array<[number, number]> = []
  const p = Math.max(2, Math.round(period))
  for (let i = p - 1; i < points.length; i++) {
    let sum = 0
    for (let j = i - p + 1; j <= i; j++) sum += points[j][1]
    out.push([points[i][0], sum / p])
  }
  return out
}

/** Points along a fitted curve from x0 to x1, enough for curves to look smooth. */
export function sampleCurve(fit: TrendFit, x0: number, x1: number, steps = 64): Array<[number, number]> {
  if (fit.type === 'linear') return [[x0, fit.at(x0)], [x1, fit.at(x1)]]
  const out: Array<[number, number]> = []
  for (let i = 0; i <= steps; i++) {
    const x = x0 + ((x1 - x0) * i) / steps
    const y = fit.at(x)
    if (Number.isFinite(y)) out.push([x, y])
  }
  return out
}

/** Short number for an equation: four significant digits, scientific when tiny or huge. */
export function equationNumber(value: number): string {
  if (value === 0) return '0'
  const abs = Math.abs(value)
  if (abs >= 1e6 || abs < 1e-4) return value.toExponential(3).replace(/\.?0+e/, 'E').replace('E+', 'E')
  return String(Number(value.toPrecision(4)))
}

const SUPERSCRIPT: Record<string, string> = { 0: '⁰', 1: '¹', 2: '²', 3: '³', 4: '⁴', 5: '⁵', 6: '⁶', 7: '⁷', 8: '⁸', 9: '⁹', '-': '⁻', '.': '·' }

function term(coefficient: number, power: string, first: boolean): string {
  const sign = coefficient < 0 ? (first ? '−' : ' − ') : first ? '' : ' + '
  return `${sign}${equationNumber(Math.abs(coefficient))}${power}`
}

/** The equation Excel shows on the chart, e.g. `y = 2.5x + 10`, `y = 3e^(0.2x)`, `y = 1.2x² − 3x + 4`. */
export function trendEquation(fit: TrendFit): string {
  const c = fit.coefficients
  switch (fit.type) {
    case 'linear':
    case 'polynomial': {
      const parts: string[] = []
      for (let k = c.length - 1; k >= 0; k--) {
        if (c[k] === 0 && k > 0) continue
        const power = k === 0 ? '' : k === 1 ? 'x' : `x${String(k).split('').map((d) => SUPERSCRIPT[d]).join('')}`
        parts.push(term(c[k], power, parts.length === 0))
      }
      return `y = ${parts.join('') || '0'}`
    }
    case 'exponential':
      return `y = ${equationNumber(c[0])}e^(${equationNumber(c[1])}x)`
    case 'logarithmic':
      return `y = ${term(c[1], 'ln(x)', true)}${term(c[0], '', false)}`
    case 'power':
      return `y = ${equationNumber(c[0])}x^${equationNumber(c[1])}`
    case 'movingAverage':
      return ''
  }
}

// ------------------------------------------------------------------ error bars

export type ErrorBarType = 'fixed' | 'percent' | 'stddev' | 'stderr' | 'custom'
export type ErrorDirection = 'both' | 'plus' | 'minus'

export const ERROR_BAR_LABELS: Record<ErrorBarType, string> = {
  fixed: 'Fixed value',
  percent: 'Percentage',
  stddev: 'Standard deviation',
  stderr: 'Standard error',
  custom: 'Custom',
}

export interface ErrorBarOptions {
  type: ErrorBarType
  /** Fixed amount, percentage (5 = 5%) or number of standard deviations. */
  value: number
  direction: ErrorDirection
  /** Custom amounts per point (always positive lengths, as Excel reads them). */
  plus?: ReadonlyArray<number | null>
  minus?: ReadonlyArray<number | null>
}

export interface ErrorBar {
  /** The ends of the bar on the value axis. */
  low: number
  high: number
}

function sampleStdDev(values: ReadonlyArray<number>): number {
  const n = values.length
  if (n < 2) return 0
  const mean = values.reduce((a, b) => a + b, 0) / n
  return Math.sqrt(values.reduce((a, v) => a + (v - mean) ** 2, 0) / (n - 1))
}

/**
 * Error bar ends per value. As in Excel: standard deviation bars are centred on
 * the mean of the series (not on each point) and are `value` sample standard
 * deviations long; standard error bars are centred on each point, SD/√n long.
 */
export function errorBars(values: ReadonlyArray<number | null>, options: ErrorBarOptions): Array<ErrorBar | null> {
  const present = values.filter((v): v is number => v !== null && Number.isFinite(v))
  const n = present.length
  const sd = sampleStdDev(present)
  const mean = n ? present.reduce((a, b) => a + b, 0) / n : 0
  const plusOn = options.direction !== 'minus'
  const minusOn = options.direction !== 'plus'
  return values.map((v, i) => {
    if (v === null || !Number.isFinite(v)) return null
    let center = v
    let plus = 0
    let minus = 0
    switch (options.type) {
      case 'fixed':
        plus = minus = Math.abs(options.value)
        break
      case 'percent':
        plus = minus = Math.abs(v * options.value / 100)
        break
      case 'stddev':
        center = mean
        plus = minus = Math.abs(options.value) * sd
        break
      case 'stderr':
        plus = minus = n > 0 ? sd / Math.sqrt(n) : 0
        break
      case 'custom':
        plus = Math.abs(options.plus?.[i] ?? 0)
        minus = Math.abs(options.minus?.[i] ?? 0)
        break
    }
    return { low: center - (minusOn ? minus : 0), high: center + (plusOn ? plus : 0) }
  })
}
