/**
 * Summaries of simulated outputs: moments, Excel's PERCENTILE.INC, threshold
 * probabilities, histogram bins and the cumulative curve. Pure.
 */

/** PERCENTILE.INC on values sorted ascending: linear interpolation at rank (n − 1)·p. */
export function percentileInc(sorted: ArrayLike<number>, p: number): number {
  const n = sorted.length
  if (!n || !(p >= 0 && p <= 1)) return Number.NaN
  const h = (n - 1) * p
  const lo = Math.floor(h)
  const hi = Math.min(n - 1, lo + 1)
  return sorted[lo] + (h - lo) * (sorted[hi] - sorted[lo])
}

export const SUMMARY_PERCENTILES = [0.05, 0.1, 0.25, 0.5, 0.75, 0.9, 0.95] as const

export interface OutputSummary {
  /** Trials with a number. */
  count: number
  /** Trials whose value was an error or text. */
  errors: number
  mean: number
  /** Sample standard deviation (STDEV.S). */
  sd: number
  min: number
  max: number
  /** Keyed by the fractions in SUMMARY_PERCENTILES. */
  percentiles: Record<string, number>
  /** P(X > threshold) and P(X < threshold), when a threshold is given. */
  above: number | null
  below: number | null
}

export function sortedNumbers(values: ArrayLike<unknown>): { sorted: Float64Array; errors: number } {
  const numbers: number[] = []
  let errors = 0
  for (let i = 0; i < values.length; i++) {
    const v = values[i]
    if (typeof v === 'number' && Number.isFinite(v)) numbers.push(v)
    else errors++
  }
  const sorted = Float64Array.from(numbers).sort()
  return { sorted, errors }
}

export function summarize(values: ArrayLike<unknown>, threshold?: number | null): OutputSummary & { sorted: Float64Array } {
  const { sorted, errors } = sortedNumbers(values)
  const n = sorted.length
  let mean = 0
  for (let i = 0; i < n; i++) mean += sorted[i]
  mean = n ? mean / n : Number.NaN
  let ss = 0
  for (let i = 0; i < n; i++) ss += (sorted[i] - mean) ** 2
  const percentiles: Record<string, number> = {}
  for (const p of SUMMARY_PERCENTILES) percentiles[String(p)] = percentileInc(sorted, p)
  let above: number | null = null
  let below: number | null = null
  if (threshold !== null && threshold !== undefined && Number.isFinite(threshold) && n) {
    let a = 0
    let b = 0
    for (let i = 0; i < n; i++) {
      if (sorted[i] > threshold) a++
      else if (sorted[i] < threshold) b++
    }
    above = a / n
    below = b / n
  }
  return {
    sorted,
    count: n,
    errors,
    mean,
    sd: n > 1 ? Math.sqrt(ss / (n - 1)) : Number.NaN,
    min: n ? sorted[0] : Number.NaN,
    max: n ? sorted[n - 1] : Number.NaN,
    percentiles,
    above,
    below,
  }
}

export interface Bin {
  from: number
  to: number
  count: number
}

/** A "nice" step near `raw`: 1, 2, 2.5 or 5 times a power of ten. */
function niceStep(raw: number): number {
  if (!(raw > 0) || !Number.isFinite(raw)) return 1
  const power = 10 ** Math.floor(Math.log10(raw))
  for (const m of [1, 2, 2.5, 5, 10]) if (m * power >= raw) return m * power
  return 10 * power
}

/**
 * Equal-width bins over sorted values, about `target` of them (default: Sturges'
 * rule, capped at 50), with round edges. Bins are right-closed like Excel's
 * histogram, except the first, which includes its lower edge.
 */
export function histogram(sorted: ArrayLike<number>, target?: number): Bin[] {
  const n = sorted.length
  if (!n) return []
  const min = sorted[0]
  const max = sorted[n - 1]
  if (min === max) return [{ from: min, to: max, count: n }]
  const bins = Math.max(5, Math.min(50, target ?? Math.ceil(Math.log2(n) + 1)))
  const step = niceStep((max - min) / bins)
  const start = Math.floor(min / step) * step
  const out: Bin[] = []
  for (let from = start; from < max - 1e-12 * Math.abs(max); from += step) out.push({ from, to: from + step, count: 0 })
  let b = 0
  for (let i = 0; i < n; i++) {
    const v = sorted[i]
    while (b < out.length - 1 && v > out[b].to) b++
    out[b].count++
  }
  return out
}

/** Points of the cumulative distribution (S-curve): the value at each percentile from 0 to 100 in `step` %. */
export function cumulativeCurve(sorted: ArrayLike<number>, step = 2.5): Array<{ p: number; value: number }> {
  const out: Array<{ p: number; value: number }> = []
  for (let p = 0; p <= 100 + 1e-9; p += step) out.push({ p: Math.min(1, p / 100), value: percentileInc(sorted, Math.min(1, p / 100)) })
  return out
}

/** Sample mean and standard deviation of plain numbers (for tests and reports). */
export function moments(values: ArrayLike<number>): { mean: number; sd: number } {
  const n = values.length
  let mean = 0
  for (let i = 0; i < n; i++) mean += values[i]
  mean /= n
  let ss = 0
  for (let i = 0; i < n; i++) ss += (values[i] - mean) ** 2
  return { mean, sd: Math.sqrt(ss / (n - 1)) }
}
