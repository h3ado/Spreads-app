import { describe, expect, it } from 'vitest'
import {
  boxStats, histogram, linearRegression, niceCeil, niceStep, pareto, percentile, ruleBinWidth, standardDeviation, waterfall,
} from '../../src/charts/stats'

describe('linearRegression', () => {
  it('matches hand-computed least squares', () => {
    // meanX 3, meanY 4, Sxx 10, Sxy 9, Syy 10.
    const fit = linearRegression([[1, 2], [2, 3], [3, 5], [4, 4], [5, 6]])
    expect(fit?.slope).toBeCloseTo(0.9, 12)
    expect(fit?.intercept).toBeCloseTo(1.3, 12)
    expect(fit?.r2).toBeCloseTo(0.81, 12)
    expect(fit?.n).toBe(5)
  })

  it('gives R² of 1 for points on a line', () => {
    const fit = linearRegression([[0, 1], [1, 3], [2, 5], [10, 21]])
    expect(fit?.slope).toBeCloseTo(2, 12)
    expect(fit?.intercept).toBeCloseTo(1, 12)
    expect(fit?.r2).toBeCloseTo(1, 12)
  })

  it('matches Excel SLOPE, INTERCEPT and RSQ on a known data set', () => {
    // Excel: SLOPE = 0.6, INTERCEPT = 2.2, RSQ = 0.6 for y {2,4,5,4,5} on x {1,2,3,4,5}.
    const fit = linearRegression([[1, 2], [2, 4], [3, 5], [4, 4], [5, 5]])
    expect(fit?.slope).toBeCloseTo(0.6, 12)
    expect(fit?.intercept).toBeCloseTo(2.2, 12)
    expect(fit?.r2).toBeCloseTo(0.6, 12)
  })

  it('is undefined for fewer than two distinct X values', () => {
    expect(linearRegression([[1, 2]])).toBeNull()
    expect(linearRegression([[3, 1], [3, 2], [3, 3]])).toBeNull()
  })

  it('reports a perfect fit for a flat series', () => {
    expect(linearRegression([[1, 4], [2, 4], [3, 4]])).toMatchObject({ slope: 0, intercept: 4, r2: 1 })
  })
})

describe('quartiles', () => {
  const classic = [6, 7, 15, 36, 39, 40, 41, 42, 43, 47, 49]

  it('matches QUARTILE.INC', () => {
    expect(percentile(classic, 0.25, 'inclusive')).toBe(25.5)
    expect(percentile(classic, 0.5, 'inclusive')).toBe(40)
    expect(percentile(classic, 0.75, 'inclusive')).toBe(42.5)
    expect(percentile([1, 2, 3, 4, 5, 6, 7, 8, 9], 0.25, 'inclusive')).toBe(3)
    expect(percentile([1, 2, 3, 4, 5, 6, 7, 8, 9], 0.75, 'inclusive')).toBe(7)
  })

  it('matches QUARTILE.EXC', () => {
    expect(percentile(classic, 0.25, 'exclusive')).toBe(15)
    expect(percentile(classic, 0.5, 'exclusive')).toBe(40)
    expect(percentile(classic, 0.75, 'exclusive')).toBe(43)
    expect(percentile([1, 2, 3, 4, 5, 6, 7, 8, 9], 0.25, 'exclusive')).toBe(2.5)
    expect(percentile([1, 2, 3, 4, 5, 6, 7, 8, 9], 0.75, 'exclusive')).toBe(7.5)
  })

  it('computes box statistics from unsorted data', () => {
    const stats = boxStats([49, 6, 41, 7, 43, 15, 36, 47, 39, 42, 40], 'inclusive')
    expect(stats).toMatchObject({ low: 6, q1: 25.5, median: 40, q3: 42.5, high: 49, n: 11, outliers: [] })
    expect(stats?.mean).toBeCloseTo(365 / 11, 12)
  })

  it('separates outliers beyond 1.5 IQR and ends the whiskers inside the fences', () => {
    const stats = boxStats([1, 2, 3, 4, 5, 6, 7, 8, 9, 100], 'exclusive')
    expect(stats?.q1).toBe(2.75)
    expect(stats?.q3).toBe(8.25)
    expect(stats?.outliers).toEqual([100])
    expect(stats?.high).toBe(9)
    expect(stats?.low).toBe(1)
  })

  it('stretches the whiskers over everything when outliers are off', () => {
    const stats = boxStats([1, 2, 3, 4, 5, 6, 7, 8, 9, 100], 'exclusive', false)
    expect(stats?.high).toBe(100)
    expect(stats?.outliers).toEqual([])
  })

  it('handles one value and no values', () => {
    expect(boxStats([5])).toMatchObject({ low: 5, q1: 5, median: 5, q3: 5, high: 5 })
    expect(boxStats([])).toBeNull()
  })
})

describe('histogram', () => {
  const hundred = Array.from({ length: 100 }, (_, i) => i + 1)

  it('computes the Scott and Freedman–Diaconis widths', () => {
    // Sample standard deviation of 1..100 is 29.0115; cube root of 100 is 4.6416.
    expect(standardDeviation(hundred)).toBeCloseTo(29.011492, 5)
    expect(ruleBinWidth(hundred, 'scott')).toBeCloseTo((3.49 * 29.011492) / 4.641589, 3)
    // IQR (inclusive) of 1..100 is 49.5.
    expect(ruleBinWidth(hundred, 'auto')).toBeCloseTo((2 * 49.5) / 4.641589, 3)
  })

  it('falls back to Scott when the IQR is zero', () => {
    const values = [5, 5, 5, 5, 5, 5, 5, 5, 1, 9]
    expect(ruleBinWidth(values, 'auto')).toBeCloseTo(ruleBinWidth(values, 'scott'), 12)
  })

  it('bins automatically on clean edges', () => {
    const result = histogram(hundred, { rule: 'auto' })
    expect(result.width).toBe(20)
    expect(result.edges).toEqual([0, 20, 40, 60, 80, 100])
    // Left-closed bins; the last also takes its upper edge.
    expect(result.counts).toEqual([19, 20, 20, 20, 21])
    expect(result.counts.reduce((a, b) => a + b, 0)).toBe(100)
  })

  it('splits the range exactly for a fixed bin count', () => {
    const result = histogram([0, 1, 2, 3, 4, 5, 6, 7, 8], { rule: 'count', count: 4 })
    expect(result.edges).toEqual([0, 2, 4, 6, 8])
    expect(result.counts).toEqual([2, 2, 2, 3])
  })

  it('uses a fixed bin width from a multiple of the width', () => {
    const result = histogram([3, 7, 12], { rule: 'width', width: 5 })
    expect(result.edges).toEqual([0, 5, 10, 15])
    expect(result.counts).toEqual([1, 1, 1])
  })

  it('copes with identical values and empty input', () => {
    expect(histogram([4, 4, 4], { rule: 'auto' }).counts).toEqual([3])
    expect(histogram([], { rule: 'auto' }).counts).toEqual([0])
  })

  it('caps the number of bins', () => {
    expect(histogram([0, 1000000], { rule: 'width', width: 0.001 }).counts.length).toBeLessThanOrEqual(500)
  })

  it('rounds steps to 1, 2, 2.5 or 5 times a power of ten', () => {
    expect(niceStep(21.8)).toBe(20)
    expect(niceStep(0.07)).toBe(0.05)
    expect(niceStep(3)).toBe(2.5)
    expect(niceStep(130)).toBe(100)
    expect(niceStep(800)).toBe(1000)
    expect(niceCeil(73)).toBe(100)
    expect(niceCeil(230)).toBe(250)
    expect(niceCeil(0.03)).toBe(0.05)
  })
})

describe('pareto', () => {
  it('sorts descending, sums repeats and accumulates percentages', () => {
    const items = pareto(['a', 'b', 'c', 'a', 'd'], [10, 40, 30, 10, null])
    expect(items.map((item) => item.label)).toEqual(['b', 'c', 'a'])
    expect(items.map((item) => item.value)).toEqual([40, 30, 20])
    expect(items[0].cumulative).toBeCloseTo(44.444444, 5)
    expect(items[1].cumulative).toBeCloseTo(77.777777, 5)
    expect(items[2].cumulative).toBeCloseTo(100, 10)
  })
})

describe('waterfall', () => {
  it('floats each change on the running total', () => {
    expect(waterfall([100, 20, -30])).toEqual([
      { start: 0, end: 100, value: 100, kind: 'increase' },
      { start: 100, end: 120, value: 20, kind: 'increase' },
      { start: 120, end: 90, value: -30, kind: 'decrease' },
    ])
  })

  it('draws marked totals from zero and resets the running total to them', () => {
    const steps = waterfall([100, 20, -30, 90, 10, 100], [0, 3, 5])
    expect(steps[0]).toEqual({ start: 0, end: 100, value: 100, kind: 'total' })
    expect(steps[3]).toEqual({ start: 0, end: 90, value: 90, kind: 'total' })
    expect(steps[4]).toEqual({ start: 90, end: 100, value: 10, kind: 'increase' })
    expect(steps[5]).toEqual({ start: 0, end: 100, value: 100, kind: 'total' })
  })

  it('crosses zero and skips blanks without losing the running total', () => {
    const steps = waterfall([10, -25, null, 5])
    expect(steps[1]).toEqual({ start: 10, end: -15, value: -25, kind: 'decrease' })
    expect(steps[2]).toBeNull()
    expect(steps[3]).toEqual({ start: -15, end: -10, value: 5, kind: 'increase' })
  })
})
