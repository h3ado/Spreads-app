/**
 * The statistics charts need, computed here rather than by the chart library so
 * the numbers match Excel and can be unit-tested: least-squares trendlines,
 * quartiles (inclusive and exclusive), histogram binning, Pareto ordering and
 * the running totals of a waterfall.
 */

export interface Regression {
  slope: number
  intercept: number
  /** Coefficient of determination; 1 when every point is on the line. */
  r2: number
  n: number
}

/** Ordinary least-squares line through the points. `null` when it is undefined (fewer than 2 distinct X). */
export function linearRegression(points: ReadonlyArray<readonly [number, number]>): Regression | null {
  const n = points.length
  if (n < 2) return null
  let sumX = 0
  let sumY = 0
  for (const [x, y] of points) {
    sumX += x
    sumY += y
  }
  const meanX = sumX / n
  const meanY = sumY / n
  let sxx = 0
  let sxy = 0
  let syy = 0
  for (const [x, y] of points) {
    sxx += (x - meanX) ** 2
    sxy += (x - meanX) * (y - meanY)
    syy += (y - meanY) ** 2
  }
  if (sxx === 0) return null
  const slope = sxy / sxx
  const intercept = meanY - slope * meanX
  // A flat series is fitted perfectly by a flat line.
  const r2 = syy === 0 ? 1 : (sxy * sxy) / (sxx * syy)
  return { slope, intercept, r2, n }
}

function sorted(values: ReadonlyArray<number>): number[] {
  return values.filter((v) => Number.isFinite(v)).sort((a, b) => a - b)
}

/**
 * Percentile of sorted data, the way Excel does it: `inclusive` is
 * PERCENTILE.INC (rank = p·(n−1)+1), `exclusive` is PERCENTILE.EXC
 * (rank = p·(n+1), clamped to the data when it falls outside).
 */
export function percentile(sortedValues: ReadonlyArray<number>, p: number, method: 'inclusive' | 'exclusive' = 'inclusive'): number {
  const n = sortedValues.length
  if (n === 0) return Number.NaN
  if (n === 1) return sortedValues[0]
  const rank = method === 'inclusive' ? p * (n - 1) + 1 : p * (n + 1)
  const clamped = Math.min(n, Math.max(1, rank))
  const lower = Math.floor(clamped)
  const fraction = clamped - lower
  const base = sortedValues[lower - 1]
  return fraction === 0 || lower >= n ? base : base + fraction * (sortedValues[lower] - base)
}

export interface BoxStats {
  /** Lowest and highest values inside the 1.5·IQR fences (the whisker ends). */
  low: number
  q1: number
  median: number
  q3: number
  high: number
  mean: number
  /** Values beyond the fences. Empty when `outliers` is off: whiskers then span everything. */
  outliers: number[]
  n: number
}

export function boxStats(values: ReadonlyArray<number>, method: 'inclusive' | 'exclusive' = 'exclusive', outliers = true): BoxStats | null {
  const data = sorted(values)
  if (data.length === 0) return null
  const q1 = percentile(data, 0.25, method)
  const median = percentile(data, 0.5, method)
  const q3 = percentile(data, 0.75, method)
  const mean = data.reduce((sum, v) => sum + v, 0) / data.length
  if (!outliers) {
    return { low: data[0], q1, median, q3, high: data[data.length - 1], mean, outliers: [], n: data.length }
  }
  const fence = 1.5 * (q3 - q1)
  const inside = data.filter((v) => v >= q1 - fence && v <= q3 + fence)
  return {
    // Whiskers never retreat inside the box, even for tiny samples.
    low: Math.min(inside[0] ?? q1, q1),
    q1,
    median,
    q3,
    high: Math.max(inside[inside.length - 1] ?? q3, q3),
    mean,
    outliers: data.filter((v) => v < q1 - fence || v > q3 + fence),
    n: data.length,
  }
}

export function standardDeviation(values: ReadonlyArray<number>): number {
  const n = values.length
  if (n < 2) return 0
  const mean = values.reduce((sum, v) => sum + v, 0) / n
  return Math.sqrt(values.reduce((sum, v) => sum + (v - mean) ** 2, 0) / (n - 1))
}

/** Rounds a positive step up or down to the nearest 1, 2, 2.5 or 5 × 10ⁿ so bin edges read cleanly. */
export function niceStep(step: number): number {
  if (!(step > 0) || !Number.isFinite(step)) return 1
  const power = 10 ** Math.floor(Math.log10(step))
  const ratio = step / power
  const nice = ratio < 1.5 ? 1 : ratio < 2.25 ? 2 : ratio < 3.5 ? 2.5 : ratio < 7.5 ? 5 : 10
  return Number((nice * power).toPrecision(12))
}

export interface Histogram {
  /** `counts.length + 1` ascending bin edges. */
  edges: number[]
  counts: number[]
  width: number
}

export interface BinOptions {
  /** `auto`: Freedman–Diaconis, falling back to Scott when the IQR is zero. */
  rule: 'auto' | 'scott' | 'count' | 'width'
  count?: number
  width?: number
  /**
   * `left`: bins are [a, b), the last [a, b]. `right` (Excel's own): bins are
   * (a, b], the first [a, b], so a value on an edge counts in the lower bin.
   */
  closed?: 'left' | 'right'
}

/** Hard cap so a tiny bin width on a wide range cannot ask for millions of bars. */
const MAX_BINS = 500

/** Bin width suggested by a rule, before it is rounded to a clean step. */
export function ruleBinWidth(values: ReadonlyArray<number>, rule: 'auto' | 'scott'): number {
  const data = sorted(values)
  const n = data.length
  if (n < 2) return 1
  const scott = 3.49 * standardDeviation(data) / Math.cbrt(n)
  if (rule === 'scott') return scott
  const iqr = percentile(data, 0.75) - percentile(data, 0.25)
  return iqr > 0 ? 2 * iqr / Math.cbrt(n) : scott
}

/**
 * Bins values into equal-width intervals. Each bin is closed on the left and
 * open on the right, except the last, which also includes its upper edge.
 * Rule-based and fixed-width bins start on a multiple of the width; a fixed
 * bin count splits the data range exactly.
 */
export function histogram(values: ReadonlyArray<number>, options: BinOptions = { rule: 'auto' }): Histogram {
  const data = sorted(values)
  if (data.length === 0) return { edges: [0, 1], counts: [0], width: 1 }
  const min = data[0]
  const max = data[data.length - 1]
  const span = max - min

  let width: number
  let start: number
  let bins: number
  if (options.rule === 'count') {
    bins = Math.min(MAX_BINS, Math.max(1, Math.round(options.count ?? 10)))
    width = span > 0 ? span / bins : 1
    start = min
  } else {
    const wanted = options.rule === 'width' ? options.width ?? 1 : niceStep(ruleBinWidth(data, options.rule))
    width = wanted > 0 && Number.isFinite(wanted) ? wanted : 1
    if (span / width > MAX_BINS) width = niceStep(span / MAX_BINS)
    start = Math.floor(min / width) * width
    // A maximum sitting exactly on an edge belongs to the last bin, not to a new empty one.
    bins = Math.max(1, Math.ceil((max - start) / width))
  }

  const counts = new Array<number>(bins).fill(0)
  const right = options.closed === 'right'
  for (const value of data) {
    // The small nudge keeps a value that sits on an edge (0.3 with width 0.1) from falling a bin off through float error.
    const position = (value - start) / width
    const index = right ? Math.ceil(position - 1e-9) - 1 : Math.floor(position + 1e-9)
    counts[Math.min(bins - 1, Math.max(0, index))] += 1
  }
  const edges = Array.from({ length: bins + 1 }, (_, i) => Number((start + i * width).toPrecision(12)))
  return { edges, counts, width }
}

export interface ParetoItem {
  label: string
  value: number
  /** Running share of the total, 0–100. */
  cumulative: number
}

/** Sorts categories by value, largest first, and adds the cumulative percentage line. Repeated labels are summed. */
export function pareto(labels: ReadonlyArray<string>, values: ReadonlyArray<number | null>): ParetoItem[] {
  const totals = new Map<string, number>()
  labels.forEach((label, i) => {
    const value = values[i]
    if (value === null || value === undefined || !Number.isFinite(value) || value < 0) return
    totals.set(label, (totals.get(label) ?? 0) + value)
  })
  const items = [...totals].sort((a, b) => b[1] - a[1])
  const total = items.reduce((sum, [, value]) => sum + value, 0)
  let running = 0
  return items.map(([label, value]) => {
    running += value
    return { label, value, cumulative: total > 0 ? (running / total) * 100 : 0 }
  })
}

export interface WaterfallStep {
  /** Where the floating bar starts and ends on the value axis. */
  start: number
  end: number
  /** The cell value: a change for ordinary steps, the level for totals. */
  value: number
  kind: 'increase' | 'decrease' | 'total'
}

/**
 * Turns a list of changes into floating bars. Ordinary values rise or fall from
 * the running total; indexes in `totals` are drawn from zero up to their own
 * value and reset the running total to it (a subtotal or closing balance).
 * Blank cells leave the running total unchanged and produce `null`.
 */
export function waterfall(values: ReadonlyArray<number | null>, totals: ReadonlyArray<number> = []): Array<WaterfallStep | null> {
  const totalSet = new Set(totals)
  let running = 0
  return values.map((value, index) => {
    if (value === null || !Number.isFinite(value)) return null
    if (totalSet.has(index)) {
      running = value
      return { start: 0, end: value, value, kind: 'total' }
    }
    const start = running
    running += value
    return { start, end: running, value, kind: value >= 0 ? 'increase' : 'decrease' }
  })
}

/** A round number at or above `value`, for gauge and radar maximums (1, 2, 2.5, 5 × 10ⁿ). */
export function niceCeil(value: number): number {
  if (!(value > 0) || !Number.isFinite(value)) return 1
  const power = 10 ** Math.floor(Math.log10(value))
  const ratio = value / power
  const nice = ratio <= 1 ? 1 : ratio <= 2 ? 2 : ratio <= 2.5 ? 2.5 : ratio <= 5 ? 5 : 10
  return Number((nice * power).toPrecision(12))
}
