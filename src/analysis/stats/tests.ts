/**
 * Two-sample tests of the ToolPak: three t-tests, the two-sample z-test and the
 * F-test for variances, each returning exactly the rows Excel prints.
 *
 * Excel's one-tail probabilities are for the tail the statistic falls in (they
 * never exceed 0.5), and its unequal-variance t-test rounds the Welch degrees of
 * freedom to a whole number before using them.
 */
import { correlation, mean, variance } from './basic'
import { fCdf, fInv, fInvRight, fRight, normCdf, normInv, tInv, tInv2, tRight } from './distributions'

interface Tails {
  pOneTail: number
  criticalOneTail: number
  pTwoTail: number
  criticalTwoTail: number
}

const tTails = (t: number, df: number, alpha: number): Tails => {
  const one = tRight(Math.abs(t), df)
  return { pOneTail: one, criticalOneTail: tInv(1 - alpha, df), pTwoTail: 2 * one, criticalTwoTail: tInv2(alpha, df) }
}

export interface SampleSummary {
  mean: number
  variance: number
  observations: number
}

const describe = (values: readonly number[]): SampleSummary => ({ mean: mean(values), variance: variance(values), observations: values.length })

export interface PairedTTest extends Tails {
  samples: [SampleSummary, SampleSummary]
  pearson: number
  hypothesized: number
  df: number
  t: number
}

export function tTestPaired(a: readonly number[], b: readonly number[], hypothesized = 0, alpha = 0.05): PairedTTest {
  const differences = a.map((value, i) => value - b[i])
  const n = differences.length
  const t = (mean(differences) - hypothesized) / Math.sqrt(variance(differences) / n)
  const df = n - 1
  return { samples: [describe(a), describe(b)], pearson: correlation(a, b), hypothesized, df, t, ...tTails(t, df, alpha) }
}

export interface EqualVarianceTTest extends Tails {
  samples: [SampleSummary, SampleSummary]
  pooledVariance: number
  hypothesized: number
  df: number
  t: number
}

export function tTestEqualVariance(a: readonly number[], b: readonly number[], hypothesized = 0, alpha = 0.05): EqualVarianceTTest {
  const [x, y] = [describe(a), describe(b)]
  const df = x.observations + y.observations - 2
  const pooled = ((x.observations - 1) * x.variance + (y.observations - 1) * y.variance) / df
  const t = (x.mean - y.mean - hypothesized) / Math.sqrt(pooled * (1 / x.observations + 1 / y.observations))
  return { samples: [x, y], pooledVariance: pooled, hypothesized, df, t, ...tTails(t, df, alpha) }
}

export interface UnequalVarianceTTest extends Tails {
  samples: [SampleSummary, SampleSummary]
  hypothesized: number
  /** Welch-Satterthwaite degrees of freedom, rounded as Excel does. */
  df: number
  t: number
}

export function tTestUnequalVariance(a: readonly number[], b: readonly number[], hypothesized = 0, alpha = 0.05): UnequalVarianceTTest {
  const [x, y] = [describe(a), describe(b)]
  const u = x.variance / x.observations
  const v = y.variance / y.observations
  const welch = (u + v) ** 2 / (u * u / (x.observations - 1) + v * v / (y.observations - 1))
  const df = Math.round(welch)
  const t = (x.mean - y.mean - hypothesized) / Math.sqrt(u + v)
  return { samples: [x, y], hypothesized, df, t, ...tTails(t, df, alpha) }
}

export interface ZTest {
  samples: [{ mean: number; knownVariance: number; observations: number }, { mean: number; knownVariance: number; observations: number }]
  hypothesized: number
  z: number
  pOneTail: number
  criticalOneTail: number
  pTwoTail: number
  criticalTwoTail: number
}

export function zTest(a: readonly number[], b: readonly number[], varianceA: number, varianceB: number, hypothesized = 0, alpha = 0.05): ZTest {
  const ma = mean(a)
  const mb = mean(b)
  const z = (ma - mb - hypothesized) / Math.sqrt(varianceA / a.length + varianceB / b.length)
  const one = 1 - normCdf(Math.abs(z))
  return {
    samples: [{ mean: ma, knownVariance: varianceA, observations: a.length }, { mean: mb, knownVariance: varianceB, observations: b.length }],
    hypothesized,
    z,
    pOneTail: one,
    criticalOneTail: normInv(1 - alpha),
    pTwoTail: 2 * one,
    criticalTwoTail: normInv(1 - alpha / 2),
  }
}

export interface FTest {
  samples: [SampleSummary & { df: number }, SampleSummary & { df: number }]
  f: number
  pOneTail: number
  criticalOneTail: number
}

/** Excel tests in the tail F falls in: below 1 the left tail, otherwise the right. */
export function fTest(a: readonly number[], b: readonly number[], alpha = 0.05): FTest {
  const [x, y] = [describe(a), describe(b)]
  const d1 = x.observations - 1
  const d2 = y.observations - 1
  const f = x.variance / y.variance
  const left = f < 1
  return {
    samples: [{ ...x, df: d1 }, { ...y, df: d2 }],
    f,
    pOneTail: left ? fCdf(f, d1, d2) : fRight(f, d1, d2),
    criticalOneTail: left ? fInv(alpha, d1, d2) : fInvRight(alpha, d1, d2),
  }
}

