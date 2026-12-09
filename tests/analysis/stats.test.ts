/**
 * The ToolPak's maths against reference values: NIST StRD certified results for
 * Longley (regression) and SiRstv (one-way ANOVA), both public domain, and
 * values computed offline with SciPy 1.13 / NumPy 1.26 for everything else
 * (scipy.stats distributions, ttest_rel/ttest_ind, f_oneway, numpy.fft).
 */
import { describe, expect, it } from 'vitest'
import { anovaSingleFactor, anovaTwoFactor, anovaTwoFactorReplication } from '../../src/analysis/stats/anova'
import { confidenceHalfWidth, kurtosis, median, mode, percentRank, rankDescending, skewness, stdev, variance } from '../../src/analysis/stats/basic'
import { fInvRight, fRight, normCdf, normInv, tCdf, tInv2 } from '../../src/analysis/stats/distributions'
import { createRandom, generate, patternedSequence } from '../../src/analysis/stats/random'
import { regression } from '../../src/analysis/stats/regression'
import { exponentialSmoothing, fft, formatComplex, histogramCounts, movingAverage, parseComplex } from '../../src/analysis/stats/series'
import { LONGLEY, SIRSTV } from './data'
import { fTest, tTestEqualVariance, tTestPaired, tTestUnequalVariance, zTest } from '../../src/analysis/stats/tests'

/** Relative closeness, for values that span many magnitudes. */
const close = (actual: number, expected: number, digits = 10) => {
  const tolerance = 10 ** -digits * Math.max(1, Math.abs(expected))
  expect(Math.abs(actual - expected), `${actual} vs ${expected}`).toBeLessThanOrEqual(tolerance)
}

describe('distributions', () => {
  it('match SciPy', () => {
    ;[[-2.5, 3, 0.04385332350403277], [0.7, 10, 0.7500562149135578], [4.2, 25, 0.999851998050535], [1.96, 1000, 0.9748634075221256]]
      .forEach(([x, df, p]) => close(tCdf(x, df), p, 13))
    ;[[0.05, 9, 2.262157162854099], [0.01, 3, 5.840909309733352], [0.2, 40, 1.3030770526071953]].forEach(([p, df, t]) => close(tInv2(p, df), t, 10))
    // SciPy's inverses are good to about 1e-11; mpmath (30 digits) gives T.INV(0.95, 7) = 1.894578605090007389...
    close(tInv2(0.1, 7), 1.894578605090007389, 15)
    ;[[3.2, 4, 20, 0.03483162372878264], [0.5, 3, 7, 0.6940363875688136], [12, 1, 30, 0.0016242438023012233]].forEach(([x, a, b, p]) => close(fRight(x, a, b), p, 13))
    ;[[0.05, 4, 20, 2.8660814020156584], [0.01, 2, 9, 8.021517309932058], [0.05, 1, 1, 161.44763879758827]].forEach(([p, a, b, x]) => close(fInvRight(p, a, b), x, 10))
    ;[[-3.1, 0.0009676032132183562], [-0.4, 0.3445782583896758], [0, 0.5], [1.2, 0.8849303297782918], [5.5, 0.9999999810104375]].forEach(([z, p]) => close(normCdf(z), p, 14))
    ;[[1e-10, -6.361340902404056], [0.025, -1.9599639845400545], [0.3, -0.5244005127080409], [0.975, 1.959963984540054], [0.999999, 4.753424308817087]]
      .forEach(([p, z]) => close(normInv(p), z, 12))
  })
})

describe('descriptive statistics', () => {
  const data = [3.2, 4.1, 4.1, 5.0, 6.7, 2.9, 8.8, 4.1, 5.5, 7.0, 3.3]
  it('follow Excel definitions (KURT, SKEW, MODE, confidence)', () => {
    close(stdev(data), 1.8585429287971313, 13)
    close(variance(data), 3.4541818181818185, 13)
    close(kurtosis(data)!, 0.11014461371208961, 12)
    close(skewness(data)!, 0.9241922552290359, 12)
    expect(median(data)).toBe(4.1)
    expect(mode(data)).toBe(4.1)
    expect(mode([1, 2, 3])).toBeNull()
    // MODE returns the first value to reach the highest count.
    expect(mode([5, 1, 1, 5, 2])).toBe(5)
    close(confidenceHalfWidth(data, 0.95)!, 1.2485861288077291, 10)
    close(confidenceHalfWidth(data, 0.9)!, 1.015652060888876, 10)
  })

  it('rank and percent rank like RANK and PERCENTRANK', () => {
    const values = [7, 3, 9, 3, 5]
    expect(values.map((v) => rankDescending(values, v))).toEqual([2, 4, 1, 4, 3])
    // PERCENTRANK(values, 5) = 2/4; truncated, not rounded, to three digits.
    expect(percentRank(values, 5)).toBe(0.5)
    expect(percentRank([1, 2, 3, 4, 5, 6, 7], 3)).toBe(0.333)
    expect(percentRank(values, 3)).toBe(0)
    expect(percentRank(values, 9)).toBe(1)
  })
})

describe('regression (NIST Longley, certified values)', () => {
  const rows = LONGLEY.y.map((_, i) => LONGLEY.x.map((column) => column[i]))
  const result = regression(LONGLEY.y, rows)
  it('coefficients and standard errors', () => {
    const certified: Array<[number, number]> = [
      [-3482258.63459582, 890420.383607373],
      [15.0618722713733, 84.9149257747669],
      [-0.358191792925910e-1, 0.334910077722432e-1],
      [-2.02022980381683, 0.488399681651699],
      [-1.03322686717359, 0.214274163161675],
      [-0.511041056535807e-1, 0.226073200069370],
      [1829.15146461355, 455.478499142212],
    ]
    const all = [result.intercept!, ...result.slopes]
    certified.forEach(([b, se], i) => {
      // Longley is ill-conditioned (condition number ~1e8): eight significant digits is the bar NIST sets.
      expect(Math.abs(all[i].value - b) / Math.abs(b)).toBeLessThan(1e-8)
      expect(Math.abs(all[i].standardError - se) / se).toBeLessThan(1e-8)
    })
  })
  it('regression statistics and ANOVA', () => {
    close(result.standardError, 304.854073561965, 9)
    close(result.rSquare, 0.995479004577296, 12)
    const { regression: reg, residual } = result.anova
    expect(reg.df).toBe(6)
    expect(residual.df).toBe(9)
    expect(Math.abs(reg.ss - 184172401.944494) / 184172401.944494).toBeLessThan(1e-10)
    expect(Math.abs(reg.ms - 30695400.3240823) / 30695400.3240823).toBeLessThan(1e-10)
    expect(Math.abs(reg.f - 330.285339234588) / 330.285339234588).toBeLessThan(1e-9)
    expect(Math.abs(residual.ss - 836424.055505915) / 836424.055505915).toBeLessThan(1e-9)
    expect(Math.abs(residual.ms - 92936.0061673238) / 92936.0061673238).toBeLessThan(1e-9)
  })
})

describe('regression (small cases, SciPy)', () => {
  const x = [1, 2, 3, 4, 5, 6, 7, 8]
  const y = [2.1, 3.9, 6.2, 7.8, 10.1, 12.2, 13.8, 16.1]
  it('simple linear regression with confidence intervals and standard residuals', () => {
    const r = regression(y, x.map((v) => [v]), { confidence: 0.9 })
    close(r.slopes[0].value, 1.9976190476190478, 12)
    close(r.intercept!.value, 0.0357142857142847, 12)
    close(r.multipleR, 0.9994194747958132, 12)
    close(r.slopes[0].standardError, 0.02780044426688155, 12)
    close(r.intercept!.standardError, 0.14038536208101496, 12)
    expect(r.slopes[0].p / 4.888933612552949e-10).toBeCloseTo(1, 9)
    close(r.slopes[0].lower95, 1.9295938110753201, 10)
    close(r.slopes[0].upper, 2.0516403227080167, 10)
    ;[0.3996738686779503, -0.785073670617384, 1.027732805171857, -1.3560363401573043].forEach((v, i) => close(r.standardResiduals[i], v, 11))
    expect(r.probability.percentile[0]).toBeCloseTo(6.25, 12)
    expect(r.probability.y).toEqual([...y].sort((a, b) => a - b))
  })
  it('constant is zero: uncentred R square', () => {
    const r = regression(y, x.map((v) => [v]), { zeroConstant: true })
    expect(r.intercept).toBeNull()
    close(r.slopes[0].value, 2.003921568627451, 12)
    close(r.rSquare, 0.9997597476872125, 12)
    close(r.standardError, 0.16769987865147623, 12)
    close(r.slopes[0].standardError, 0.011741340008478809, 12)
    expect(r.anova.total.df).toBe(8)
    expect(r.anova.residual.df).toBe(7)
  })
  it('refuses linearly dependent X columns', () => {
    expect(() => regression(y, x.map((v) => [v, 2 * v]))).toThrow(/linearly dependent/)
  })
})

describe('ANOVA', () => {
  it('single factor matches NIST SiRstv certified values', () => {
    const r = anovaSingleFactor(SIRSTV)
    close(r.between.ss, 5.11462616000000e-2, 12)
    close(r.between.ms, 1.27865654000000e-2, 12)
    expect(r.between.df).toBe(4)
    close(r.within.ss, 2.16636560000000e-1, 12)
    close(r.within.ms, 1.08318280000000e-2, 12)
    expect(r.within.df).toBe(20)
    expect(Math.abs(r.between.f - 1.18046237440255) / 1.18046237440255).toBeLessThan(1e-10)
  })

  it('two factor with replication (SciPy-derived)', () => {
    const data = [[[4, 5, 6], [7, 8, 6]], [[5, 6, 8], [9, 7, 10]], [[3, 4, 4], [6, 5, 7]]]
    const r = anovaTwoFactorReplication(data)
    const check = (row: { ss: number; df: number; ms: number; f: number; p: number; fCrit: number }, expected: number[]) => {
      ;[row.ss, row.df, row.ms, row.f, row.p, row.fCrit].forEach((v, i) => expect(Math.abs(v - expected[i])).toBeLessThan(1e-9))
    }
    check(r.sample, [21.444444444444446, 2, 10.722222222222223, 8.041666666666668, 0.006086891316442042, 3.8852938346523933])
    check(r.columns, [22.222222222222225, 1, 22.222222222222225, 16.66666666666667, 0.0015192523932976419, 4.747225346722511])
    check(r.interaction, [0.11111111111110361, 2, 0.055555555555551805, 0.041666666666663854, 0.9593275995451185, 3.8852938346523933])
    expect(r.within).toEqual({ ss: 16, df: 12, ms: 16 / 12 })
    expect(r.total.df).toBe(17)
    close(r.total.ss, 59.77777777777777, 12)
    expect(r.cells[0][1]).toEqual({ count: 3, sum: 21, average: 7, variance: 1 })
  })

  it('two factor without replication (SciPy-derived)', () => {
    const r = anovaTwoFactor([[10, 12, 14], [11, 15, 13], [9, 10, 12], [14, 16, 15]])
    ;[r.rowEffect.ss, r.rowEffect.f, r.rowEffect.p, r.rowEffect.fCrit].forEach((v, i) => close(v, [34.25, 9.133333333333319, 0.0117937449829115, 4.757062663089414][i], 10))
    ;[r.columnEffect.ss, r.columnEffect.f, r.columnEffect.p, r.columnEffect.fCrit].forEach((v, i) => close(v, [15.166666666666668, 6.066666666666658, 0.0362260361540811, 5.143252849784718][i], 10))
    close(r.error.ss, 7.5, 12)
    expect(r.error.df).toBe(6)
    close(r.total.ss, 56.91666666666667, 12)
  })
})

describe('two-sample tests (SciPy-derived)', () => {
  const a = [12.1, 14.3, 11.8, 15.2, 13.9, 12.7, 14.8, 13.1]
  const b = [11.4, 13.9, 12.2, 14.1, 12.8, 12.9, 13.6, 12.0]
  const c = [9.8, 11.2, 10.5, 12.9, 11.7, 10.1, 12.4, 11.0, 10.9, 13.3]
  it('paired', () => {
    const r = tTestPaired(a, b)
    close(r.t, 2.797583930775209, 12)
    close(r.pTwoTail, 0.026616516445812158, 12)
    close(r.pOneTail, 0.026616516445812158 / 2, 12)
    close(r.pearson, 0.8702573965290348, 12)
    close(r.criticalOneTail, 1.894578605061305, 10)
    close(r.criticalTwoTail, 2.3646242515927844, 10)
    expect(r.df).toBe(7)
  })
  it('equal variances', () => {
    const r = tTestEqualVariance(a, c)
    close(r.t, 3.6672738769998907, 12)
    close(r.pTwoTail, 0.0020813696937941844, 12)
    close(r.pooledVariance, 1.4677968750000003, 12)
    expect(r.df).toBe(16)
    close(r.criticalTwoTail, 2.1199052992210112, 10)
  })
  it('unequal variances, with the Welch df rounded as Excel does', () => {
    const r = tTestUnequalVariance(a, c)
    expect(r.df).toBe(15)
    close(r.t, 3.639348384373434, 12)
    close(r.pOneTail, 0.0012110770704754858, 12)
    close(r.pTwoTail, 0.0024221541409509715, 12)
    close(r.criticalOneTail, 1.7530503556925547, 10)
    close(r.criticalTwoTail, 2.131449545559323, 10)
  })
  it('z-test', () => {
    const r = zTest(a, c, 1.5, 1.2)
    close(r.z, 3.8005375101232306, 12)
    close(r.pOneTail, 7.2191279657638e-5, 12)
    close(r.criticalOneTail, 1.644853626951472, 10)
    close(r.criticalTwoTail, 1.959963984540054, 10)
  })
  it('F-test in the tail F falls in', () => {
    const r = fTest(a, c)
    close(r.f, 1.1383928571428568, 12)
    close(r.pOneTail, 0.4180724287294658, 12)
    close(r.criticalOneTail, 3.29274583891712, 10)
    const flipped = fTest(c, a)
    expect(flipped.f).toBeLessThan(1)
    // Left tail: P(F <= f) and the lower critical value.
    expect(flipped.pOneTail).toBeCloseTo(0.4180724287294658, 10)
    expect(flipped.criticalOneTail).toBeLessThan(1)
  })
})

describe('series tools', () => {
  it('moving average and its standard errors', () => {
    const { forecast, standardErrors } = movingAverage([1, 2, 6, 4, 5, 9], 3)
    expect(forecast).toEqual([null, null, 3, 4, 5, 6])
    expect(standardErrors.slice(0, 4)).toEqual([null, null, null, null])
    // Excel: SQRT(SUMXMY2(A3:A5, C3:C5)/3)
    close(standardErrors[4]!, Math.sqrt(((6 - 3) ** 2 + (4 - 4) ** 2 + (5 - 5) ** 2) / 3), 14)
  })
  it('exponential smoothing with a damping factor', () => {
    const { forecast } = exponentialSmoothing([10, 12, 11, 15], 0.3)
    expect(forecast[0]).toBeNull()
    expect(forecast[1]).toBe(10)
    close(forecast[2]!, 0.7 * 12 + 0.3 * 10, 14)
    close(forecast[3]!, 0.7 * 11 + 0.3 * (0.7 * 12 + 0.3 * 10), 14)
  })
  it('histogram counts values into right-closed bins with a More bin', () => {
    const rows = histogramCounts([1, 2, 2, 3, 5, 7, 8, 11], [2, 5, 8])
    expect(rows.map((row) => [row.bin, row.frequency])).toEqual([[2, 3], [5, 2], [8, 2], [null, 1]])
    expect(rows[3].cumulative).toBe(1)
    close(rows[0].cumulative, 3 / 8, 14)
  })
  it('Fourier transform matches numpy.fft, and its inverse round-trips', () => {
    const input = [1, 2, 3, 4, 0, -1, 2.5, 3].map((re) => ({ re, im: 0 }))
    const out = fft(input)
    const expected = [[14.5, 0], [2.4142135623730954, -3.3284271247461903], [-4.5, 6], [-0.41421356237309537, -2.3284271247461903], [-1.5, 0]]
    expected.forEach(([re, im], i) => {
      close(out[i].re, re, 13)
      close(out[i].im, im, 13)
    })
    fft(out, true).forEach((value, i) => close(value.re, input[i].re, 13))
    expect(formatComplex({ re: -4.5, im: 6 })).toBe('-4.5+6i')
    expect(formatComplex({ re: 14.5, im: 0 })).toBe(14.5)
    expect(formatComplex({ re: 0, im: -1 })).toBe('-i')
    expect(parseComplex('3-2i')).toEqual({ re: 3, im: -2 })
    expect(parseComplex('-i')).toEqual({ re: 0, im: -1 })
    expect(parseComplex('2.5')).toEqual({ re: 2.5, im: 0 })
    expect(parseComplex('abc')).toBeNull()
  })
})

describe('random numbers', () => {
  it('a seed repeats its sequence', () => {
    const a = createRandom(42)
    const b = createRandom(42)
    const xs = Array.from({ length: 5 }, a)
    expect(Array.from({ length: 5 }, b)).toEqual(xs)
    expect(xs.every((x) => x >= 0 && x < 1)).toBe(true)
  })
  it('distributions have the right moments', () => {
    const normal = generate({ kind: 'normal', mean: 10, sd: 2 }, 20000, 1, 7).flat()
    expect(normal.reduce((s, v) => s + v, 0) / normal.length).toBeCloseTo(10, 1)
    expect(stdev(normal)).toBeCloseTo(2, 1)
    const poisson = generate({ kind: 'poisson', lambda: 4 }, 20000, 1, 9).flat()
    expect(poisson.reduce((s, v) => s + v, 0) / poisson.length).toBeCloseTo(4, 1)
    expect(poisson.every(Number.isInteger)).toBe(true)
    const binomial = generate({ kind: 'binomial', p: 0.3, trials: 10 }, 20000, 1, 3).flat()
    expect(binomial.reduce((s, v) => s + v, 0) / binomial.length).toBeCloseTo(3, 1)
    const discrete = generate({ kind: 'discrete', values: [1, 2, 3], probabilities: [0.2, 0.5, 0.3] }, 1000, 2, 1).flat()
    expect(new Set(discrete)).toEqual(new Set([1, 2, 3]))
  })
  it('patterned sequences repeat numbers and the whole sequence', () => {
    expect(patternedSequence({ kind: 'patterned', from: 1, to: 3, step: 1, repeatNumber: 2, repeatSequence: 2 })).toEqual([1, 1, 2, 2, 3, 3, 1, 1, 2, 2, 3, 3])
  })
})
