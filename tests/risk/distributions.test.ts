import { describe, expect, it } from 'vitest'
import {
  betaInverse, cdf, type Distribution, distributionMean, distributionProblem, distributionSd, inverseCdf, pertShape, sample, truncationProblem,
} from '../../src/risk/distributions'
import { createRandom, keyedUniform } from '../../src/risk/random'
import { moments } from '../../src/risk/stats'

const N = 200_000

function draws(d: Distribution, seed = 7, truncation?: { lower?: number | null; upper?: number | null }): Float64Array {
  const random = createRandom(seed)
  const out = new Float64Array(N)
  for (let i = 0; i < N; i++) {
    let u = random()
    while (u === 0) u = random()
    out[i] = sample(d, u, truncation)
  }
  return out
}

describe('distribution formulas', () => {
  it('triangular mean and sd', () => {
    const d: Distribution = { kind: 'triangular', min: 2, mode: 5, max: 11 }
    expect(distributionMean(d)).toBeCloseTo(6, 12)
    // (a²+b²+c²−ab−ac−bc)/18 = (4+121+25−22−10−55)/18 = 63/18
    expect(distributionSd(d)).toBeCloseTo(Math.sqrt(63 / 18), 12)
  })

  it('PERT mean, shape and sd', () => {
    const d: Distribution = { kind: 'pert', min: 0, mode: 3, max: 12 }
    expect(distributionMean(d)).toBeCloseTo((0 + 12 + 12) / 6, 12)
    const { alpha, beta } = pertShape(0, 3, 12)
    expect(alpha).toBeCloseTo(2, 12)
    expect(beta).toBeCloseTo(4, 12)
    // Beta(2,4) variance = αβ/((α+β)²(α+β+1)) = 8/(36·7), scaled by the range 12.
    expect(distributionSd(d)).toBeCloseTo(12 * Math.sqrt(8 / 252), 12)
  })

  it('discrete moments with probabilities scaled to 1', () => {
    const d: Distribution = { kind: 'discrete', values: [1, 2, 10], probabilities: [2, 1, 1] }
    expect(distributionMean(d)).toBeCloseTo((2 + 2 + 10) / 4, 12)
    expect(inverseCdf(d, 0.4)).toBe(1)
    expect(inverseCdf(d, 0.6)).toBe(2)
    expect(inverseCdf(d, 0.9)).toBe(10)
  })

  it('inverse CDF undoes the CDF', () => {
    const list: Distribution[] = [
      { kind: 'normal', mean: 3, sd: 2 },
      { kind: 'lognormal', mean: 10, sd: 4 },
      { kind: 'triangular', min: -1, mode: 0, max: 4 },
      { kind: 'uniform', min: 5, max: 9 },
      { kind: 'pert', min: 1, mode: 2, max: 9 },
    ]
    for (const d of list) {
      for (const u of [0.001, 0.05, 0.3, 0.5, 0.77, 0.999]) expect(cdf(d, inverseCdf(d, u))).toBeCloseTo(u, 9)
    }
  })

  it('beta inverse matches known quantiles', () => {
    // Beta(2,2) median is 0.5; Beta(1,1) is uniform; Beta(2,1) has F(x)=x², so F⁻¹(0.25)=0.5.
    expect(betaInverse(0.5, 2, 2)).toBeCloseTo(0.5, 12)
    expect(betaInverse(0.3, 1, 1)).toBeCloseTo(0.3, 12)
    expect(betaInverse(0.25, 2, 1)).toBeCloseTo(0.5, 10)
  })

  it('rejects bad parameters', () => {
    expect(distributionProblem({ kind: 'normal', mean: 0, sd: -1 })).toMatch(/negative/)
    expect(distributionProblem({ kind: 'lognormal', mean: 0, sd: 1 })).toMatch(/greater than zero/)
    expect(distributionProblem({ kind: 'triangular', min: 3, mode: 1, max: 5 })).toMatch(/min ≤ most likely ≤ max/)
    expect(distributionProblem({ kind: 'discrete', values: [1, 2], probabilities: [1] })).toMatch(/one probability per value/)
    expect(truncationProblem({ kind: 'uniform', min: 0, max: 1 }, { lower: 2, upper: 3 })).toMatch(/no values/)
    expect(truncationProblem({ kind: 'uniform', min: 0, max: 1 }, { lower: 0.8, upper: 0.2 })).toMatch(/below the upper/)
  })
})

describe('samplers reproduce known moments (N = 200,000, fixed seed)', () => {
  const cases: Array<[string, Distribution]> = [
    ['normal', { kind: 'normal', mean: 100, sd: 15 }],
    ['lognormal', { kind: 'lognormal', mean: 50, sd: 20 }],
    ['triangular', { kind: 'triangular', min: 2, mode: 5, max: 11 }],
    ['uniform', { kind: 'uniform', min: -3, max: 7 }],
    ['PERT', { kind: 'pert', min: 0, mode: 3, max: 12 }],
    ['discrete', { kind: 'discrete', values: [1, 2, 10], probabilities: [0.5, 0.25, 0.25] }],
  ]
  for (const [name, d] of cases) {
    it(name, () => {
      const { mean, sd } = moments(draws(d))
      const expectedSd = distributionSd(d)
      // Standard error of the mean is sd/√N ≈ 0.0022 sd; allow 5 standard errors.
      expect(Math.abs(mean - distributionMean(d))).toBeLessThan(5 * expectedSd / Math.sqrt(N))
      expect(Math.abs(sd / expectedSd - 1)).toBeLessThan(0.01)
    })
  }

  it('truncation keeps draws inside the bounds and gives the truncated mean', () => {
    // A standard normal cut at 0 is the half-normal: mean √(2/π).
    const x = draws({ kind: 'normal', mean: 0, sd: 1 }, 3, { lower: 0 })
    expect(x.reduce((a, b) => Math.min(a, b), Infinity)).toBeGreaterThanOrEqual(0)
    expect(moments(x).mean).toBeCloseTo(Math.sqrt(2 / Math.PI), 2)
    const y = draws({ kind: 'uniform', min: 0, max: 10 }, 4, { lower: 2, upper: 3 })
    expect(y.reduce((a, b) => Math.min(a, b), Infinity)).toBeGreaterThanOrEqual(2)
    expect(y.reduce((a, b) => Math.max(a, b), -Infinity)).toBeLessThanOrEqual(3)
    expect(moments(y).mean).toBeCloseTo(2.5, 2)
  })

  it('a seed gives the same draws again', () => {
    const d: Distribution = { kind: 'pert', min: 1, mode: 4, max: 6 }
    expect(Array.from(draws(d, 11).subarray(0, 50))).toEqual(Array.from(draws(d, 11).subarray(0, 50)))
    expect(Array.from(draws(d, 12).subarray(0, 50))).not.toEqual(Array.from(draws(d, 11).subarray(0, 50)))
  })

  it('keyed uniforms are uniform and depend only on their key', () => {
    const values = Array.from({ length: 50_000 }, (_, t) => keyedUniform(5, t, 123))
    const { mean, sd } = moments(values)
    expect(mean).toBeCloseTo(0.5, 2)
    expect(sd).toBeCloseTo(Math.sqrt(1 / 12), 2)
    expect(keyedUniform(5, 9, 123)).toBe(values[9])
    expect(keyedUniform(6, 9, 123)).not.toBe(values[9])
    expect(values.every((u) => u > 0 && u < 1)).toBe(true)
  })
})
