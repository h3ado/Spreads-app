/**
 * The ToolPak's series tools: moving average, exponential smoothing, histogram
 * bins, rank and percentile, sampling, and the Fourier transform. Pure
 * functions; `null` stands for the #N/A cells Excel writes where a value is not
 * defined yet.
 */
import { percentRank, rankDescending } from './basic'

export interface SmoothingResult {
  forecast: Array<number | null>
  standardErrors: Array<number | null>
}

/** Excel's standard error column: sqrt(sum of squared errors over the last `window` defined points / window). */
function standardErrors(actual: readonly number[], forecast: ReadonlyArray<number | null>, window: number, firstDefined: number): Array<number | null> {
  return actual.map((_, i) => {
    const start = i - window + 1
    if (start < firstDefined) return null
    let total = 0
    for (let k = start; k <= i; k++) total += (actual[k] - (forecast[k] as number)) ** 2
    return Math.sqrt(total / window)
  })
}

/** Moving average over `interval` points: #N/A until a full window is available. */
export function movingAverage(values: readonly number[], interval: number): SmoothingResult {
  const forecast = values.map((_, i) => {
    if (i < interval - 1) return null
    let total = 0
    for (let k = i - interval + 1; k <= i; k++) total += values[k]
    return total / interval
  })
  return { forecast, standardErrors: standardErrors(values, forecast, interval, interval - 1) }
}

/**
 * Exponential smoothing with Excel's damping factor `a` (smoothing constant 1 - a):
 * the first forecast is #N/A, the second the first actual value.
 */
export function exponentialSmoothing(values: readonly number[], damping: number): SmoothingResult {
  const forecast: Array<number | null> = values.map(() => null)
  for (let i = 1; i < values.length; i++) {
    forecast[i] = i === 1 ? values[0] : (1 - damping) * values[i - 1] + damping * (forecast[i - 1] as number)
  }
  // Excel's standard errors compare the three previous actual/forecast pairs.
  const errors = values.map((_, i) => {
    if (i < 4) return null
    let total = 0
    for (let k = i - 3; k < i; k++) total += (values[k] - (forecast[k] as number)) ** 2
    return Math.sqrt(total / 3)
  })
  return { forecast, standardErrors: errors }
}

export interface HistogramRow {
  /** Upper edge of the bin; null for the "More" bin. */
  bin: number | null
  frequency: number
  cumulative: number
}

/** Bins Excel makes when none are given: equal steps from the minimum to the maximum. */
export function defaultBins(values: readonly number[]): number[] {
  const min = Math.min(...values)
  const max = Math.max(...values)
  const count = Math.max(1, Math.floor(Math.sqrt(values.length)))
  if (max === min) return [min]
  const width = (max - min) / count
  return Array.from({ length: count + 1 }, (_, i) => min + i * width)
}

/**
 * Frequencies per bin: a value belongs to the first bin whose edge is at least the value,
 * values above the last edge go to "More". Bins are used in the order given (Excel sorts nothing).
 */
export function histogramCounts(values: readonly number[], bins: readonly number[]): HistogramRow[] {
  const sorted = [...bins].sort((a, b) => a - b)
  const counts = new Map<number, number>()
  let more = 0
  for (const value of values) {
    const edge = sorted.find((bin) => value <= bin)
    if (edge === undefined) more++
    else counts.set(edge, (counts.get(edge) ?? 0) + 1)
  }
  const rows: HistogramRow[] = bins.map((bin) => ({ bin, frequency: counts.get(bin) ?? 0, cumulative: 0 }))
  // Repeated edges: only the first takes the count.
  const seen = new Set<number>()
  for (const row of rows) {
    if (seen.has(row.bin as number)) row.frequency = 0
    seen.add(row.bin as number)
  }
  rows.push({ bin: null, frequency: more, cumulative: 0 })
  let running = 0
  for (const row of rows) {
    running += row.frequency
    row.cumulative = values.length ? running / values.length : 0
  }
  return rows
}

/** The Pareto ordering: bins by falling frequency, ties keep their order, with their own cumulative share. */
export function paretoOrder(rows: readonly HistogramRow[], total: number): HistogramRow[] {
  const sorted = [...rows].sort((a, b) => b.frequency - a.frequency)
  let running = 0
  return sorted.map((row) => {
    running += row.frequency
    return { ...row, cumulative: total ? running / total : 0 }
  })
}

export interface RankRow {
  /** 1-based position in the input. */
  point: number
  value: number
  rank: number
  percent: number
}

/** Rank and Percentile: sorted from largest to smallest; equal values keep input order. */
export function rankAndPercentile(values: readonly number[]): RankRow[] {
  return values
    .map((value, i) => ({ point: i + 1, value, rank: rankDescending(values, value), percent: percentRank(values, value) }))
    .sort((a, b) => b.value - a.value || a.point - b.point)
}

/** Every `period`-th value, starting with the period-th. */
export function samplePeriodic(values: readonly number[], period: number): number[] {
  const out: number[] = []
  for (let i = period - 1; i < values.length; i += period) out.push(values[i])
  return out
}

/** `count` values drawn at random with replacement, as Excel's random sampling does. */
export function sampleRandom(values: readonly number[], count: number, random: () => number): number[] {
  return Array.from({ length: count }, () => values[Math.min(values.length - 1, Math.floor(random() * values.length))])
}

// ---------------------------------------------------------------- Fourier

export interface Complex {
  re: number
  im: number
}

/** Radix-2 FFT. `inverse` divides by n, as Excel's inverse transform does. Length must be a power of two. */
export function fft(input: readonly Complex[], inverse = false): Complex[] {
  const n = input.length
  if (n === 0 || (n & (n - 1)) !== 0) throw new Error('The number of values must be a power of 2.')
  const re = input.map((c) => c.re)
  const im = input.map((c) => c.im)
  for (let i = 1, j = 0; i < n; i++) {
    let bit = n >> 1
    for (; j & bit; bit >>= 1) j ^= bit
    j ^= bit
    if (i < j) {
      ;[re[i], re[j]] = [re[j], re[i]]
      ;[im[i], im[j]] = [im[j], im[i]]
    }
  }
  const sign = inverse ? 1 : -1
  for (let size = 2; size <= n; size <<= 1) {
    const angle = (sign * 2 * Math.PI) / size
    for (let start = 0; start < n; start += size) {
      for (let k = 0; k < size / 2; k++) {
        const wr = Math.cos(angle * k)
        const wi = Math.sin(angle * k)
        const a = start + k
        const b = a + size / 2
        const tr = re[b] * wr - im[b] * wi
        const ti = re[b] * wi + im[b] * wr
        re[b] = re[a] - tr
        im[b] = im[a] - ti
        re[a] += tr
        im[a] += ti
      }
    }
  }
  return re.map((value, i) => (inverse ? { re: value / n, im: im[i] / n } : { re: value, im: im[i] }))
}

/** Reads Excel's complex-number text (`3`, `-2i`, `1.5+2j`, `4-i`). */
export function parseComplex(value: number | string): Complex | null {
  if (typeof value === 'number') return { re: value, im: 0 }
  const text = value.trim().replace(/\s+/g, '')
  if (!text) return null
  const number = String.raw`(?:\d+\.?\d*|\.\d+)(?:[eE][-+]?\d+)?`
  const match = new RegExp(String.raw`^([-+]?${number})?(?:([-+])(${number})?([ij]))?$`).exec(text)
  const pure = new RegExp(String.raw`^([-+]?)(${number})?([ij])$`).exec(text)
  if (pure) return { re: 0, im: (pure[1] === '-' ? -1 : 1) * (pure[2] ? Number(pure[2]) : 1) }
  if (!match || (match[1] === undefined && match[2] === undefined)) return null
  const re = match[1] ? Number(match[1]) : 0
  const im = match[2] ? (match[2] === '-' ? -1 : 1) * (match[3] ? Number(match[3]) : 1) : 0
  return { re, im }
}

/** Excel's COMPLEX text: up to 15 significant digits, "i" suffix, parts that are zero left out. */
export function formatComplex({ re, im }: Complex): string | number {
  const clean = (x: number) => {
    const rounded = Number(x.toPrecision(15))
    return Math.abs(rounded) < 1e-300 ? 0 : rounded
  }
  const text = (x: number) => String(x).replace('e', 'E')
  const a = clean(re)
  const b = clean(im)
  if (b === 0) return a
  const imaginary = `${b === 1 ? '' : b === -1 ? '-' : text(b)}i`
  if (a === 0) return imaginary
  return `${text(a)}${b > 0 ? '+' : ''}${imaginary}`
}
