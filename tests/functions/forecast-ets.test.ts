import { describe, expect, it } from 'vitest'
import { detectSeasonality, EtsError, fitEts, forecast, forecastDeviation, normalInverse, prepareSeries } from '../../src/functions/ets-model'
import { ForecastEts, ForecastEtsConfint, ForecastEtsSeasonality, ForecastEtsStat } from '../../src/functions/forecast-ets'
import { array, column, err, ErrorType, num, plain, str } from './support'

/**
 * No Excel reference values exist for FORECAST.ETS that this repo could verify (Microsoft
 * publishes none, and Excel's optimiser is not documented), so these tests pin what must
 * hold for any correct AAA implementation: exact recovery of series the model can express,
 * the documented argument rules and error values, and sane behaviour on noisy data.
 */

/** Deterministic noise in [-1, 1) so the tests never flake. */
function noise(seed: number): () => number {
  let state = seed
  return () => {
    state = (state * 1664525 + 1013904223) % 4294967296
    return state / 2147483648 - 1
  }
}

const range = (n: number) => Array.from({ length: n }, (_, i) => i)
const errorCode = (fn: () => unknown) => {
  try {
    fn()
  } catch (problem) {
    return problem instanceof EtsError ? problem.code : 'other'
  }
  return 'none'
}

describe('timeline preparation', () => {
  it('sorts by time and finds the step', () => {
    const series = prepareSeries([30, 10, 20], [6, 2, 4], false, 1)
    expect(series.values).toEqual([10, 20, 30])
    expect(series.step).toBe(2)
    expect(series.position(6)).toBe(2)
    expect(series.position(7)).toBe(2.5)
  })

  it('aggregates points that share a timestamp, in each of the seven ways', () => {
    const values = [1, 2, 6, 10, 20]
    const timeline = [1, 1, 1, 2, 3]
    const first = (aggregation: number) => prepareSeries(values, timeline, false, aggregation).values[0]
    expect(first(1)).toBe(3) // AVERAGE
    expect(first(2)).toBe(3) // COUNT
    expect(first(3)).toBe(3) // COUNTA
    expect(first(4)).toBe(6) // MAX
    expect(first(5)).toBe(2) // MEDIAN
    expect(first(6)).toBe(1) // MIN
    expect(first(7)).toBe(9) // SUM
    expect(errorCode(() => prepareSeries(values, timeline, false, 8))).toBe('num')
  })

  it('completes missing points from their neighbours, or with zeros', () => {
    // Two of eight points missing (25%), inside Excel's 30% allowance.
    const values = [10, 20, 50, 60, 70, 80]
    const timeline = [1, 2, 5, 6, 7, 8]
    expect(prepareSeries(values, timeline, false, 1).values).toEqual([10, 20, 30, 40, 50, 60, 70, 80])
    expect(prepareSeries(values, timeline, true, 1).values).toEqual([10, 20, 0, 0, 50, 60, 70, 80])
  })

  it('rejects a timeline without a constant step or with too much missing', () => {
    expect(errorCode(() => prepareSeries([1, 2, 3], [1, 2, 3.5], false, 1))).toBe('num')
    // 4 of 10 grid points missing is over Excel's 30% allowance; 3 of 10 is within it.
    expect(errorCode(() => prepareSeries([1, 2, 3, 4, 5, 6], [1, 2, 3, 4, 5, 10], false, 1))).toBe('num')
    expect(prepareSeries([1, 2, 3, 4, 5, 6, 7], [1, 2, 3, 4, 5, 6, 10], false, 1).values).toHaveLength(10)
    expect(errorCode(() => prepareSeries([1, 2], [1, 2, 3], false, 1))).toBe('na')
    expect(errorCode(() => prepareSeries([1, 2], [5, 5], false, 1))).toBe('num')
  })

  it('treats month-spaced dates as evenly spaced, though their gaps in days differ', () => {
    // 2024-01-01, 02-01, 03-01, 04-01 as Excel serial numbers: gaps of 31, 29 and 31 days.
    const starts = [45292, 45323, 45352, 45383]
    const monthly = prepareSeries([1, 2, 3, 4], starts, false, 1)
    expect(monthly.calendar).toBe(true)
    expect(monthly.step).toBe(1)
    expect(monthly.values).toEqual([1, 2, 3, 4])
    expect(monthly.position(45413)).toBe(4) // 2024-05-01
    // Quarter ends: 2024-03-31, 06-30, 09-30, 12-31.
    const quarters = prepareSeries([1, 2, 3, 4], [45382, 45473, 45565, 45657], false, 1)
    expect(quarters.step).toBe(3)
    expect(quarters.position(45747)).toBe(4) // 2025-03-31
    // A missing month is completed like any other gap.
    expect(prepareSeries([1, 3, 4, 5], [45292, 45352, 45383, 45413], false, 1).values).toEqual([1, 2, 3, 4, 5])
  })
})

describe('seasonality detection', () => {
  it('finds the period of a repeating pattern on a trend', () => {
    const rand = noise(7)
    const quarterly = range(40).map((i) => 100 + 2 * i + [8, -3, -9, 4][i % 4] + rand())
    expect(detectSeasonality(quarterly)).toBe(4)
    const monthly = range(60).map((i) => 50 + 0.5 * i + 10 * Math.sin((2 * Math.PI * i) / 12) + 0.5 * rand())
    expect(detectSeasonality(monthly)).toBe(12)
    expect(detectSeasonality(range(24).map((i) => (i % 2 ? 5 : -5) + i))).toBe(2)
  })

  it('reports 1 when there is no pattern', () => {
    expect(detectSeasonality(range(30).map((i) => 3 + 2 * i))).toBe(1)
    expect(detectSeasonality(new Array(20).fill(5))).toBe(1)
    expect(detectSeasonality(range(30).map((i) => i * i))).toBe(1)
  })
})

describe('model', () => {
  it('continues a straight line exactly', () => {
    const fit = fitEts(range(12).map((i) => 5 + 3 * i), 1)
    for (const h of [1, 2, 10]) expect(forecast(fit, h)).toBeCloseTo(5 + 3 * (11 + h), 9)
    expect(fit.rmse).toBeCloseTo(0, 9)
    expect(fit.period).toBe(1)
  })

  it('continues a line plus a repeating pattern exactly', () => {
    const pattern = [8, -3, -9, 4]
    const signal = (i: number) => 100 + 2 * i + pattern[i % 4]
    const fit = fitEts(range(24).map(signal), 4)
    for (let h = 1; h <= 9; h++) expect(forecast(fit, h)).toBeCloseTo(signal(23 + h), 8)
    expect(fit.mae).toBeCloseTo(0, 8)
  })

  it('handles data that ends partway through a cycle', () => {
    const pattern = [5, 0, -5]
    const signal = (i: number) => 10 + i + pattern[i % 3]
    const fit = fitEts(range(14).map(signal), 3)
    for (let h = 1; h <= 6; h++) expect(forecast(fit, h)).toBeCloseTo(signal(13 + h), 8)
  })

  it('interpolates between whole steps', () => {
    const fit = fitEts(range(10).map((i) => 2 * i), 1)
    expect(forecast(fit, 1.5)).toBeCloseTo((forecast(fit, 1) + forecast(fit, 2)) / 2, 12)
    expect(forecast(fit, 0)).toBeCloseTo(18, 9)
  })

  it('falls back to trend only when there are fewer than two cycles', () => {
    expect(fitEts(range(10).map((i) => i), 6).period).toBe(1)
    expect(fitEts(range(12).map((i) => i), 6).period).toBe(6)
  })

  it('tracks a noisy seasonal series and keeps its weights in range', () => {
    const rand = noise(42)
    const pattern = [12, -4, -10, 2]
    const signal = (i: number) => 200 + 1.5 * i + pattern[i % 4]
    const fit = fitEts(range(48).map((i) => signal(i) + 2 * rand()), 4)
    for (const weight of [fit.alpha, fit.beta, fit.gamma]) {
      expect(weight).toBeGreaterThanOrEqual(0)
      expect(weight).toBeLessThanOrEqual(1)
    }
    // Noise is uniform in [-2, 2] (standard deviation about 1.15); the fit should be of that order.
    expect(fit.rmse).toBeGreaterThan(0.5)
    expect(fit.rmse).toBeLessThan(2.5)
    for (let h = 1; h <= 8; h++) expect(Math.abs(forecast(fit, h) - signal(47 + h))).toBeLessThan(4)
    expect(fit.mase).toBeLessThan(1)
    expect(fit.smape).toBeGreaterThan(0)
    expect(fit.smape).toBeLessThan(0.05)
  })

  it('widens the forecast error with the horizon', () => {
    const rand = noise(3)
    const fit = fitEts(range(40).map((i) => 10 + i + 3 * rand()), 1)
    expect(forecastDeviation(fit, 1)).toBeCloseTo(fit.rmse, 12)
    expect(forecastDeviation(fit, 5)).toBeGreaterThanOrEqual(forecastDeviation(fit, 1))
    expect(forecastDeviation(fit, 20)).toBeGreaterThanOrEqual(forecastDeviation(fit, 5))
  })

  it('has an accurate normal quantile', () => {
    expect(normalInverse(0.975)).toBeCloseTo(1.959963984540054, 8)
    expect(normalInverse(0.5)).toBeCloseTo(0, 12)
    expect(normalInverse(0.001)).toBeCloseTo(-3.090232306167813, 8)
    expect(normalInverse(0.9)).toBeCloseTo(1.2815515655446004, 8)
  })
})

describe('FORECAST.ETS functions', () => {
  const ets = new ForecastEts('FORECAST.ETS')
  const confint = new ForecastEtsConfint('FORECAST.ETS.CONFINT')
  const seasonality = new ForecastEtsSeasonality('FORECAST.ETS.SEASONALITY')
  const stat = new ForecastEtsStat('FORECAST.ETS.STAT')

  const timeline = column(range(24).map((i) => i + 1))
  const pattern = [8, -3, -9, 4]
  const signal = (t: number) => 100 + 2 * t + pattern[(t - 1) % 4]
  const values = column(range(24).map((i) => signal(i + 1)))

  it('forecasts scalars and arrays of target dates', () => {
    expect(plain(ets.calculate(num(25), values, timeline))).toBeCloseTo(signal(25), 8)
    const result = plain(ets.calculate(column([25, 26, 30]), values, timeline)) as number[][]
    expect(result.map((row) => row[0])).toEqual([signal(25), signal(26), signal(30)].map((v) => expect.closeTo(v, 8)))
  })

  it('accepts an explicit seasonality and no seasonality', () => {
    expect(plain(ets.calculate(num(27), values, timeline, num(4)))).toBeCloseTo(signal(27), 8)
    // Without the seasonal part the forecast is the smoothed trend, which cannot hit the pattern.
    const trendOnly = plain(ets.calculate(num(27), values, timeline, num(0))) as number
    expect(Math.abs(trendOnly - (100 + 2 * 27))).toBeLessThan(10)
    expect(Math.abs(trendOnly - signal(27))).toBeGreaterThan(1)
  })

  it('accepts a row as well as a column, and unsorted history', () => {
    const shuffled = [3, 1, 2, 5, 4, 8, 7, 6, 10, 9]
    const t = array([shuffled])
    const v = array([shuffled.map((x) => 4 * x)])
    expect(plain(ets.calculate(num(12), v, t))).toBeCloseTo(48, 8)
  })

  it('skips rows without a value and completes them', () => {
    const t = column([1, 2, 3, 4, 5, 6, 7, 8])
    const v = column([2, 4, null, 8, 10, 12, 14, 16])
    expect(plain(ets.calculate(num(9), v, t))).toBeCloseTo(18, 8)
  })

  it('returns the documented errors', () => {
    expect(plain(ets.calculate(num(23), values, timeline))).toBe(ErrorType.NUM) // before the end of the timeline
    expect(plain(ets.calculate(num(25), values, column([1, 2, 3])))).toBe(ErrorType.NA) // sizes differ
    expect(plain(ets.calculate(num(25), column([1, 'x', 3]), column([1, 2, 3])))).toBe(ErrorType.VALUE)
    expect(plain(ets.calculate(num(25), column([1, 2, 3]), column([1, 2, 4.5])))).toBe(ErrorType.NUM) // no constant step
    expect(plain(ets.calculate(num(25), values, timeline, num(-1)))).toBe(ErrorType.NUM)
    expect(plain(ets.calculate(num(25), values, timeline, num(8761)))).toBe(ErrorType.NUM)
    expect(plain(ets.calculate(num(25), values, timeline, num(2.5)))).toBe(ErrorType.NUM)
    expect(plain(ets.calculate(num(25), values, timeline, num(1), num(2)))).toBe(ErrorType.NUM)
    expect(plain(ets.calculate(num(25), values, timeline, num(1), num(1), num(8)))).toBe(ErrorType.NUM)
    expect(plain(ets.calculate(str('soon'), values, timeline))).toBe(ErrorType.VALUE)
  })

  it('propagates errors from its arguments', () => {
    expect(plain(ets.calculate(err(ErrorType.DIV_BY_ZERO), values, timeline))).toBe(ErrorType.DIV_BY_ZERO)
    expect(plain(ets.calculate(num(25), column([1, err(ErrorType.REF), 3]), column([1, 2, 3])))).toBe(ErrorType.REF)
    expect(plain(ets.calculate(num(25), values, timeline, err(ErrorType.NA)))).toBe(ErrorType.NA)
  })

  it('aggregates duplicate timestamps as asked', () => {
    const t = column([1, 2, 2, 3, 4, 5, 6])
    const v = column([10, 15, 25, 30, 40, 50, 60])
    expect(plain(ets.calculate(num(7), v, t))).toBeCloseTo(70, 8) // AVERAGE of 15 and 25 is 20
    expect(plain(ets.calculate(num(7), v, t, num(1), num(1), num(7)))).not.toBeCloseTo(70, 3) // SUM makes it 40
  })

  it('gives a zero-width interval for a perfect fit and a positive one otherwise', () => {
    expect(plain(confint.calculate(num(25), values, timeline))).toBeCloseTo(0, 6)
    const rand = noise(11)
    const noisy = column(range(24).map((i) => signal(i + 1) + 3 * rand()))
    const near = plain(confint.calculate(num(25), noisy, timeline)) as number
    const far = plain(confint.calculate(num(36), noisy, timeline)) as number
    const wide = plain(confint.calculate(num(25), noisy, timeline, num(0.99))) as number
    expect(near).toBeGreaterThan(0)
    expect(far).toBeGreaterThanOrEqual(near)
    expect(wide).toBeGreaterThan(near)
    // The default level is 95%.
    expect(plain(confint.calculate(num(25), noisy, timeline, num(0.95)))).toBeCloseTo(near, 12)
  })

  it('validates the confidence level', () => {
    for (const level of [0, 1, -0.5, 1.5]) expect(plain(confint.calculate(num(25), values, timeline, num(level)))).toBe(ErrorType.NUM)
    expect(plain(confint.calculate(num(1), values, timeline))).toBe(ErrorType.NUM)
  })

  it('detects seasonality', () => {
    expect(plain(seasonality.calculate(values, timeline))).toBe(4)
    expect(plain(seasonality.calculate(column(range(12).map((i) => i)), column(range(12).map((i) => i))))).toBe(1)
    expect(plain(seasonality.calculate(values, column([1, 2])))).toBe(ErrorType.NA)
  })

  it('reports model statistics', () => {
    const rand = noise(5)
    const noisy = column(range(24).map((i) => signal(i + 1) + 2 * rand()))
    const all = plain(stat.calculate(noisy, timeline, array([[1, 2, 3, 4, 5, 6, 7, 8]]))) as number[][]
    const [alpha, beta, gamma, mase, smape, mae, rmse, step] = all[0]
    for (const weight of [alpha, beta, gamma]) {
      expect(weight).toBeGreaterThanOrEqual(0)
      expect(weight).toBeLessThanOrEqual(1)
    }
    expect(mase).toBeGreaterThan(0)
    expect(smape).toBeGreaterThan(0)
    expect(mae).toBeGreaterThan(0)
    expect(rmse).toBeGreaterThanOrEqual(mae)
    expect(step).toBe(1)
    expect(plain(stat.calculate(noisy, timeline, num(9)))).toBe(ErrorType.NUM)
    expect(plain(stat.calculate(noisy, timeline, num(0)))).toBe(ErrorType.NUM)
    expect(plain(stat.calculate(column([5, 5, 5, 5]), column([1, 2, 3, 4]), num(4)))).toBe(ErrorType.DIV_BY_ZERO)
    expect(plain(stat.calculate(column([1, 2, 3, 4]), column([10, 20, 30, 40]), num(8)))).toBe(10)
  })
})
