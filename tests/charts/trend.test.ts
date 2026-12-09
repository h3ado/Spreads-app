import { describe, expect, it } from 'vitest'
import { errorBars, fitTrend, movingAverage, polyFit, trendEquation } from '../../src/charts/trend'

// Expected values computed independently with numpy 1.26 (np.polyfit, np.log); see the commit message.
const x = [1, 2, 3, 4, 5, 6, 7, 8]
const y = [2.1, 3.9, 6.2, 8.1, 9.8, 12.5, 13.9, 16.2]
const pts = x.map((v, i) => [v, y[i]] as const)

function close(actual: number[], expected: number[], digits = 8) {
  expect(actual).toHaveLength(expected.length)
  actual.forEach((v, i) => expect(v).toBeCloseTo(expected[i], digits))
}

describe('trendline fits', () => {
  it('linear', () => {
    const fit = fitTrend(pts, { type: 'linear' })!
    close(fit.coefficients, [0.017857142857139508, 2.0154761904761904])
    expect(fit.r2).toBeCloseTo(0.9980187601477608, 10)
    expect(trendEquation(fit)).toBe('y = 2.015x + 0.01786')
  })
  it('linear with a set intercept', () => {
    const fit = fitTrend(pts, { type: 'linear', intercept: 1 })!
    close(fit.coefficients, [1, 1.842156862745098])
    expect(fit.at(0)).toBe(1)
  })
  it('polynomial orders 2, 3 and 6', () => {
    const p2 = fitTrend(pts, { type: 'polynomial', order: 2 })!
    close(p2.coefficients, [0.044642857142856575, 1.9994047619047615, 0.0017857142857143078])
    expect(p2.r2).toBeCloseTo(0.998021893919056, 10)
    const p3 = fitTrend(pts, { type: 'polynomial', order: 3 })!
    close(p3.coefficients, [0.10714285714285701, 1.93437950937951, 0.0188311688311682, -0.0012626262626261838])
    expect(p3.r2).toBeCloseTo(0.99802743341377, 10)
    const x7 = [1, 2, 3, 4, 5, 6, 7, 8, 9]
    const y7 = [3, 1, 4, 1, 5, 9, 2, 6, 5]
    const p6 = fitTrend(x7.map((v, i) => [v, y7[i]] as const), { type: 'polynomial', order: 6 })!
    close(p6.coefficients, [-12.000000000012252, 33.12086247088701, -26.014918414935767, 9.154283216788945, -1.5753205128214713, 0.13044871794879667, -0.004166666666669184], 6)
    expect(trendEquation(p2)).toBe('y = 0.001786x² + 1.999x + 0.04464')
  })
  it('polynomial on date serials stays accurate', () => {
    const xd = [45000, 45031, 45059, 45090, 45120, 45151]
    const yd = [10, 12, 15, 14, 18, 21]
    const c = polyFit(xd, yd, 2)!
    // The curve, not the huge raw coefficients, is what must match.
    const expected = [338357.0114120245, -15.080572491629514, 0.00016803907634444033]
    for (const v of xd) {
      const ours = c[0] + c[1] * v + c[2] * v * v
      const theirs = expected[0] + expected[1] * v + expected[2] * v * v
      expect(ours).toBeCloseTo(theirs, 4)
    }
  })
  it('exponential, with R² on ln y', () => {
    const fit = fitTrend(pts, { type: 'exponential' })!
    close(fit.coefficients, [2.2279252525311977, 0.27321589402783])
    expect(fit.r2).toBeCloseTo(0.9236062665133502, 10)
    expect(trendEquation(fit)).toBe('y = 2.228e^(0.2732x)')
    expect(fitTrend([[1, 2], [2, -1]], { type: 'exponential' })).toBeNull()
  })
  it('logarithmic and power', () => {
    const log = fitTrend(pts, { type: 'logarithmic' })!
    close(log.coefficients, [0.17764104805697048, 6.721503131163167])
    expect(trendEquation(log)).toBe('y = 6.722ln(x) + 0.1776')
    const pow = fitTrend(pts, { type: 'power' })!
    close(pow.coefficients, [2.052751332843433, 0.9892770530817139])
    expect(trendEquation(pow)).toBe('y = 2.053x^0.9893')
    expect(fitTrend([[0, 1], [1, 2]], { type: 'power' })).toBeNull()
  })
  it('moving average from the n-th point', () => {
    expect(movingAverage(pts, 3)).toEqual([[3, (2.1 + 3.9 + 6.2) / 3], [4, (3.9 + 6.2 + 8.1) / 3], [5, (6.2 + 8.1 + 9.8) / 3], [6, (8.1 + 9.8 + 12.5) / 3], [7, (9.8 + 12.5 + 13.9) / 3], [8, (12.5 + 13.9 + 16.2) / 3]])
    const fit = fitTrend(pts, { type: 'movingAverage', period: 2 })!
    expect(fit.at(1)).toBeNaN()
    expect(fit.at(2)).toBeCloseTo(3)
  })
  it('refuses too few points', () => {
    expect(fitTrend([[1, 1]], { type: 'linear' })).toBeNull()
    expect(fitTrend([[1, 1], [2, 2]], { type: 'polynomial', order: 2 })).toBeNull()
  })
})

describe('error bars', () => {
  const values = [10, 12, null, 18]
  it('fixed and percentage', () => {
    expect(errorBars(values, { type: 'fixed', value: 2, direction: 'both' })).toEqual([{ low: 8, high: 12 }, { low: 10, high: 14 }, null, { low: 16, high: 20 }])
    expect(errorBars(values, { type: 'percent', value: 10, direction: 'plus' })[3]).toEqual({ low: 18, high: 19.8 })
    expect(errorBars(values, { type: 'fixed', value: 2, direction: 'minus' })[0]).toEqual({ low: 8, high: 10 })
  })
  it('standard deviation is centred on the mean; standard error on each point', () => {
    // Sample SD of 10, 12, 18 is sqrt(((−3.33)² + (−1.33)² + 4.67²)/2) = 4.1633.
    const sd = Math.sqrt(((10 - 40 / 3) ** 2 + (12 - 40 / 3) ** 2 + (18 - 40 / 3) ** 2) / 2)
    const bars = errorBars(values, { type: 'stddev', value: 2, direction: 'both' })
    expect(bars[0]!.low).toBeCloseTo(40 / 3 - 2 * sd)
    expect(bars[3]!.high).toBeCloseTo(40 / 3 + 2 * sd)
    const se = errorBars(values, { type: 'stderr', value: 1, direction: 'both' })
    expect(se[1]!.high - 12).toBeCloseTo(sd / Math.sqrt(3))
  })
  it('custom amounts per point', () => {
    expect(errorBars([5, 6], { type: 'custom', value: 0, direction: 'both', plus: [1, 2], minus: [0.5, null] })).toEqual([{ low: 4.5, high: 6 }, { low: 6, high: 8 }])
  })
})
