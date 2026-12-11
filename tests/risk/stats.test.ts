import { describe, expect, it } from 'vitest'
import { cholesky, isPositiveSemiDefinite, pearson, spearman } from '../../src/risk/correlation'
import { correlationMatrix, drawSamples, modelProblems, readModel, type RiskModel } from '../../src/risk/model'
import { cumulativeCurve, histogram, percentileInc, summarize } from '../../src/risk/stats'

const at = (row: number, column: number) => ({ sheetId: 's1', row, column })

describe('percentiles and summaries', () => {
  it('matches Excel PERCENTILE.INC', () => {
    // Excel's documentation: PERCENTILE.INC({1,3,2,4}, 0.3) = 1.9.
    expect(percentileInc([1, 2, 3, 4], 0.3)).toBeCloseTo(1.9, 12)
    expect(percentileInc([1, 2, 3, 4], 0)).toBe(1)
    expect(percentileInc([1, 2, 3, 4], 1)).toBe(4)
    expect(percentileInc([10], 0.5)).toBe(10)
    // QUARTILE.INC({1,2,4,7,8,9,10,12}, 1) = 3.5
    expect(percentileInc([1, 2, 4, 7, 8, 9, 10, 12], 0.25)).toBeCloseTo(3.5, 12)
  })

  it('summarizes with errors left out and threshold probabilities', () => {
    const s = summarize([5, 1, '#DIV/0!', 3, 2, 4, null], 2.5)
    expect(s.count).toBe(5)
    expect(s.errors).toBe(2)
    expect(s.mean).toBe(3)
    expect(s.sd).toBeCloseTo(Math.sqrt(2.5), 12)
    expect([s.min, s.max]).toEqual([1, 5])
    expect(s.percentiles['0.5']).toBe(3)
    expect(s.above).toBeCloseTo(0.6, 12)
    expect(s.below).toBeCloseTo(0.4, 12)
  })

  it('bins every value once and traces the S-curve', () => {
    const sorted = Float64Array.from({ length: 1000 }, (_, i) => i / 10).sort()
    const bins = histogram(sorted)
    expect(bins.reduce((n, bin) => n + bin.count, 0)).toBe(1000)
    expect(bins[0].from).toBeLessThanOrEqual(0)
    expect(bins[bins.length - 1].to).toBeGreaterThanOrEqual(99.9)
    const curve = cumulativeCurve(sorted, 25)
    expect(curve.map((point) => point.p)).toEqual([0, 0.25, 0.5, 0.75, 1])
    expect(curve[2].value).toBeCloseTo(percentileInc(sorted, 0.5), 12)
  })
})

describe('correlation', () => {
  it('factors a correlation matrix and refuses one that is not PSD', () => {
    const m = [[1, 0.6, 0.3], [0.6, 1, 0.5], [0.3, 0.5, 1]]
    const L = cholesky(m)
    for (let i = 0; i < 3; i++) for (let j = 0; j < 3; j++) expect(L[i].reduce((s, _, k) => s + L[i][k] * L[j][k], 0)).toBeCloseTo(m[i][j], 12)
    expect(isPositiveSemiDefinite([[1, 0.9, -0.9], [0.9, 1, 0.9], [-0.9, 0.9, 1]])).toBe(false)
    // Perfectly correlated inputs: semi-definite, accepted.
    expect(isPositiveSemiDefinite([[1, 1], [1, 1]])).toBe(true)
  })

  it('achieves the asked correlation within tolerance', () => {
    const model: RiskModel = {
      version: 1,
      inputs: [
        { id: 'a', cell: at(0, 0), distribution: { kind: 'normal', mean: 0, sd: 1 } },
        { id: 'b', cell: at(1, 0), distribution: { kind: 'normal', mean: 10, sd: 3 } },
        { id: 'c', cell: at(2, 0), distribution: { kind: 'triangular', min: 0, mode: 1, max: 5 } },
        { id: 'd', cell: at(3, 0), distribution: { kind: 'uniform', min: 0, max: 1 } },
      ],
      outputs: [],
      correlations: [{ a: 'a', b: 'b', r: 0.7 }, { a: 'a', b: 'c', r: -0.4 }, { a: 'b', b: 'c', r: -0.2 }],
      trials: 50_000,
      seed: 99,
      rawTrials: false,
    }
    const [a, b, c, d] = drawSamples(model, 50_000, 99)
    // Normal marginals keep the copula's Pearson correlation.
    expect(pearson(a, b)).toBeCloseTo(0.7, 1)
    expect(Math.abs(pearson(a, b) - 0.7)).toBeLessThan(0.01)
    // Other marginals: the rank correlation is (6/π)·asin(r/2).
    expect(Math.abs(spearman(a, c) - (6 / Math.PI) * Math.asin(-0.2))).toBeLessThan(0.015)
    expect(Math.abs(spearman(b, c) - (6 / Math.PI) * Math.asin(-0.1))).toBeLessThan(0.015)
    expect(Math.abs(pearson(a, d))).toBeLessThan(0.02)
    // Same seed, same samples.
    expect(Array.from(drawSamples(model, 100, 99)[2])).toEqual(Array.from(c.subarray(0, 100)))
  })

  it('reports an inconsistent correlation set', () => {
    const model = readModel({
      inputs: ['a', 'b', 'c'].map((id, i) => ({ id, cell: at(i, 0), distribution: { kind: 'normal', mean: 0, sd: 1 } })),
      outputs: [{ id: 'o', cell: at(9, 0) }],
      correlations: [{ a: 'a', b: 'b', r: 0.9 }, { a: 'b', b: 'c', r: 0.9 }, { a: 'a', b: 'c', r: -0.9 }],
    })
    expect(correlationMatrix(model).members).toEqual([0, 1, 2])
    expect(modelProblems(model).join(' ')).toMatch(/not positive semi-definite/)
    expect(modelProblems({ ...model, correlations: [] })).toEqual([])
  })
})
