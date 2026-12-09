/**
 * Summary statistics with Excel's definitions: sample variance (n - 1),
 * KURT and SKEW's bias-corrected formulas, MODE's "first value that repeats
 * most often" and RANK/PERCENTRANK's tie rules. Pure functions.
 */
import { tInv2 } from './distributions'

export const sum = (values: readonly number[]): number => {
  // Neumaier summation: the ToolPak's sums of squares are differences of large numbers.
  let total = 0
  let compensation = 0
  for (const value of values) {
    const next = total + value
    compensation += Math.abs(total) >= Math.abs(value) ? total - next + value : value - next + total
    total = next
  }
  return total + compensation
}

export const mean = (values: readonly number[]): number => sum(values) / values.length

/** Sum of squared deviations from the mean (DEVSQ). Two-pass for accuracy. */
export function devsq(values: readonly number[]): number {
  const m = mean(values)
  return sum(values.map((value) => (value - m) ** 2))
}

/** Sample variance (VAR.S). */
export const variance = (values: readonly number[]): number => devsq(values) / (values.length - 1)

/** Population variance (VAR.P). */
export const variancePopulation = (values: readonly number[]): number => devsq(values) / values.length

export const stdev = (values: readonly number[]): number => Math.sqrt(variance(values))

export function median(values: readonly number[]): number {
  const sorted = [...values].sort((a, b) => a - b)
  const middle = sorted.length >> 1
  return sorted.length % 2 ? sorted[middle] : (sorted[middle - 1] + sorted[middle]) / 2
}

/** MODE: the most frequent value, the first one to appear among equals; null (Excel's #N/A) when nothing repeats. */
export function mode(values: readonly number[]): number | null {
  const counts = new Map<number, number>()
  for (const value of values) counts.set(value, (counts.get(value) ?? 0) + 1)
  let best: number | null = null
  let bestCount = 1
  for (const value of values) {
    const count = counts.get(value)!
    if (count > bestCount) {
      best = value
      bestCount = count
    }
  }
  return best
}

/** KURT: excess kurtosis with the sample correction. Null when n < 4 or the values are all equal. */
export function kurtosis(values: readonly number[]): number | null {
  const n = values.length
  if (n < 4) return null
  const m = mean(values)
  const s = stdev(values)
  if (s === 0) return null
  const fourth = sum(values.map((value) => ((value - m) / s) ** 4))
  return (n * (n + 1)) / ((n - 1) * (n - 2) * (n - 3)) * fourth - (3 * (n - 1) ** 2) / ((n - 2) * (n - 3))
}

/** SKEW: sample skewness. Null when n < 3 or the values are all equal. */
export function skewness(values: readonly number[]): number | null {
  const n = values.length
  if (n < 3) return null
  const m = mean(values)
  const s = stdev(values)
  if (s === 0) return null
  return (n / ((n - 1) * (n - 2))) * sum(values.map((value) => ((value - m) / s) ** 3))
}

/** k-th largest (LARGE) and smallest (SMALL), 1-based. */
export const large = (values: readonly number[], k: number): number | null => {
  const sorted = [...values].sort((a, b) => b - a)
  return k >= 1 && k <= sorted.length ? sorted[k - 1] : null
}
export const small = (values: readonly number[], k: number): number | null => {
  const sorted = [...values].sort((a, b) => a - b)
  return k >= 1 && k <= sorted.length ? sorted[k - 1] : null
}

/** Half-width of the confidence interval of the mean: TINV(1 - level, n - 1) * s / sqrt(n). */
export function confidenceHalfWidth(values: readonly number[], level: number): number | null {
  const n = values.length
  if (n < 2) return null
  return tInv2(1 - level, n - 1) * stdev(values) / Math.sqrt(n)
}

/** Pearson correlation (CORREL). */
export function correlation(x: readonly number[], y: readonly number[]): number {
  const mx = mean(x)
  const my = mean(y)
  const sxy = sum(x.map((value, i) => (value - mx) * (y[i] - my)))
  return sxy / Math.sqrt(devsq(x) * devsq(y))
}

/** Population covariance (COVARIANCE.P), which is what the ToolPak's Covariance tool reports. */
export function covariancePopulation(x: readonly number[], y: readonly number[]): number {
  const mx = mean(x)
  const my = mean(y)
  return sum(x.map((value, i) => (value - mx) * (y[i] - my))) / x.length
}

/** RANK (descending, ties share the best rank). */
export function rankDescending(values: readonly number[], value: number): number {
  let greater = 0
  for (const other of values) if (other > value) greater++
  return greater + 1
}

/**
 * PERCENTRANK.INC (Excel's PERCENTRANK) truncated to `significance` digits, as Excel
 * does: the share of the other values below this one, interpolated for values in between.
 */
export function percentRank(values: readonly number[], value: number, significance = 3): number {
  const sorted = [...values].sort((a, b) => a - b)
  const n = sorted.length
  if (n === 1) return 1
  let below = 0
  while (below < n && sorted[below] < value) below++
  let rank: number
  if (below < n && sorted[below] === value) rank = below / (n - 1)
  else {
    // Between sorted[below - 1] and sorted[below].
    const lower = sorted[below - 1]
    const upper = sorted[below]
    rank = (below - 1 + (value - lower) / (upper - lower)) / (n - 1)
  }
  const scale = 10 ** significance
  return Math.floor(rank * scale + 1e-9) / scale
}
