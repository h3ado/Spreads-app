/**
 * The input distributions of risk analysis: their parameters, moments,
 * cumulative distribution and its inverse. Pure and free of DOM imports: the
 * formula worker loads this for the RISK.* functions.
 *
 * Every draw goes through the inverse of the cumulative distribution
 * (x = F⁻¹(u) for a uniform u), which is what lets one mechanism serve plain
 * sampling, truncation (u is squeezed into [F(lower), F(upper)]) and
 * correlation (u comes from a Gaussian copula, see correlation.ts).
 */
import { betaInc, normCdf, normInv } from '../analysis/stats/distributions'

export type Distribution =
  | { kind: 'normal'; mean: number; sd: number }
  /** Parameterised by the mean and standard deviation of the distribution itself (not of its logarithm). */
  | { kind: 'lognormal'; mean: number; sd: number }
  | { kind: 'triangular'; min: number; mode: number; max: number }
  | { kind: 'uniform'; min: number; max: number }
  | { kind: 'pert'; min: number; mode: number; max: number }
  | { kind: 'discrete'; values: number[]; probabilities: number[] }

export type DistributionKind = Distribution['kind']

export interface Truncation {
  lower?: number | null
  upper?: number | null
}

export const DISTRIBUTION_LABELS: Record<DistributionKind, string> = {
  normal: 'Normal',
  lognormal: 'Lognormal',
  triangular: 'Triangular',
  uniform: 'Uniform',
  pert: 'PERT',
  discrete: 'Discrete',
}

/** The parameters of each kind, in the order the RISK.* functions take them. */
export const DISTRIBUTION_PARAMETERS: Record<Exclude<DistributionKind, 'discrete'>, string[]> = {
  normal: ['mean', 'sd'],
  lognormal: ['mean', 'sd'],
  triangular: ['min', 'mode', 'max'],
  uniform: ['min', 'max'],
  pert: ['min', 'mode', 'max'],
}

const finite = (...values: number[]) => values.every((value) => typeof value === 'number' && Number.isFinite(value))

/** What is wrong with a distribution's parameters, or null. */
export function distributionProblem(d: Distribution): string | null {
  switch (d.kind) {
    case 'normal':
      if (!finite(d.mean, d.sd)) return 'Normal: the mean and standard deviation must be numbers.'
      return d.sd < 0 ? 'Normal: the standard deviation cannot be negative.' : null
    case 'lognormal':
      if (!finite(d.mean, d.sd)) return 'Lognormal: the mean and standard deviation must be numbers.'
      if (d.mean <= 0) return 'Lognormal: the mean must be greater than zero.'
      return d.sd < 0 ? 'Lognormal: the standard deviation cannot be negative.' : null
    case 'triangular':
    case 'pert': {
      const name = d.kind === 'pert' ? 'PERT' : 'Triangular'
      if (!finite(d.min, d.mode, d.max)) return `${name}: min, most likely and max must be numbers.`
      return d.min <= d.mode && d.mode <= d.max ? null : `${name}: needs min ≤ most likely ≤ max.`
    }
    case 'uniform':
      if (!finite(d.min, d.max)) return 'Uniform: min and max must be numbers.'
      return d.min <= d.max ? null : 'Uniform: min cannot be greater than max.'
    case 'discrete': {
      if (!d.values.length) return 'Discrete: give at least one value.'
      if (d.values.length !== d.probabilities.length) return 'Discrete: give one probability per value.'
      if (!finite(...d.values, ...d.probabilities)) return 'Discrete: values and probabilities must be numbers.'
      if (d.probabilities.some((p) => p < 0)) return 'Discrete: probabilities cannot be negative.'
      const total = d.probabilities.reduce((a, b) => a + b, 0)
      if (!(total > 0)) return 'Discrete: the probabilities add up to zero.'
      return null
    }
  }
}

export function truncationProblem(d: Distribution, t: Truncation | undefined): string | null {
  if (!t) return null
  const lower = t.lower ?? -Infinity
  const upper = t.upper ?? Infinity
  if (Number.isNaN(lower) || Number.isNaN(upper)) return 'Truncation bounds must be numbers.'
  if (lower >= upper) return 'Truncation: the lower bound must be below the upper bound.'
  const mass = cdf(d, upper) - cdf(d, lower) + (d.kind === 'discrete' ? pointMass(d, lower) : 0)
  return mass > 1e-12 ? null : 'Truncation: no values of the distribution fall between the bounds.'
}

/** Parameters of the normal distribution of ln(x) for a lognormal with this mean and sd. */
export function lognormalParameters(mean: number, sd: number): { mu: number; sigma: number } {
  const sigma2 = Math.log(1 + (sd * sd) / (mean * mean))
  return { mu: Math.log(mean) - sigma2 / 2, sigma: Math.sqrt(sigma2) }
}

/** Shape parameters of the beta distribution behind PERT (the classic λ = 4). */
export function pertShape(min: number, mode: number, max: number): { alpha: number; beta: number } {
  const range = max - min
  if (range <= 0) return { alpha: 1, beta: 1 }
  return { alpha: 1 + (4 * (mode - min)) / range, beta: 1 + (4 * (max - mode)) / range }
}

function normalisedProbabilities(d: Extract<Distribution, { kind: 'discrete' }>): number[] {
  const total = d.probabilities.reduce((a, b) => a + b, 0)
  return d.probabilities.map((p) => p / total)
}

/** The mean of an untruncated distribution; what RISK.* functions return in an ordinary recalculation. */
export function distributionMean(d: Distribution): number {
  switch (d.kind) {
    case 'normal':
    case 'lognormal':
      return d.mean
    case 'triangular':
      return (d.min + d.mode + d.max) / 3
    case 'uniform':
      return (d.min + d.max) / 2
    case 'pert':
      return (d.min + 4 * d.mode + d.max) / 6
    case 'discrete': {
      const p = normalisedProbabilities(d)
      return d.values.reduce((sum, value, i) => sum + value * p[i], 0)
    }
  }
}

/** The standard deviation of an untruncated distribution. */
export function distributionSd(d: Distribution): number {
  switch (d.kind) {
    case 'normal':
    case 'lognormal':
      return d.sd
    case 'triangular': {
      const { min: a, mode: c, max: b } = d
      return Math.sqrt((a * a + b * b + c * c - a * b - a * c - b * c) / 18)
    }
    case 'uniform':
      return (d.max - d.min) / Math.sqrt(12)
    case 'pert': {
      const { alpha, beta } = pertShape(d.min, d.mode, d.max)
      const range = d.max - d.min
      return range * Math.sqrt((alpha * beta) / ((alpha + beta) ** 2 * (alpha + beta + 1)))
    }
    case 'discrete': {
      const p = normalisedProbabilities(d)
      const mean = distributionMean(d)
      return Math.sqrt(d.values.reduce((sum, value, i) => sum + p[i] * (value - mean) ** 2, 0))
    }
  }
}

function pointMass(d: Extract<Distribution, { kind: 'discrete' }>, x: number): number {
  const p = normalisedProbabilities(d)
  return d.values.reduce((sum, value, i) => sum + (value === x ? p[i] : 0), 0)
}

/** P(X ≤ x). */
export function cdf(d: Distribution, x: number): number {
  if (x === Infinity) return 1
  if (x === -Infinity) return 0
  switch (d.kind) {
    case 'normal':
      if (d.sd === 0) return x >= d.mean ? 1 : 0
      return normCdf((x - d.mean) / d.sd)
    case 'lognormal': {
      if (x <= 0) return 0
      const { mu, sigma } = lognormalParameters(d.mean, d.sd)
      if (sigma === 0) return x >= d.mean ? 1 : 0
      return normCdf((Math.log(x) - mu) / sigma)
    }
    case 'triangular': {
      const { min: a, mode: c, max: b } = d
      if (x <= a) return x < a || b > a ? 0 : 1
      if (x >= b) return 1
      if (x <= c) return ((x - a) ** 2) / ((b - a) * (c - a))
      return 1 - ((b - x) ** 2) / ((b - a) * (b - c))
    }
    case 'uniform':
      if (x < d.min) return 0
      if (x >= d.max) return 1
      return (x - d.min) / (d.max - d.min)
    case 'pert': {
      if (x <= d.min) return x < d.min || d.max > d.min ? 0 : 1
      if (x >= d.max) return 1
      const { alpha, beta } = pertShape(d.min, d.mode, d.max)
      return betaInc((x - d.min) / (d.max - d.min), alpha, beta)
    }
    case 'discrete': {
      const p = normalisedProbabilities(d)
      return d.values.reduce((sum, value, i) => sum + (value <= x ? p[i] : 0), 0)
    }
  }
}

/** The smallest x with F(x) ≥ u, for u in (0, 1). */
export function inverseCdf(d: Distribution, u: number): number {
  switch (d.kind) {
    case 'normal':
      return d.mean + d.sd * normInv(u)
    case 'lognormal': {
      const { mu, sigma } = lognormalParameters(d.mean, d.sd)
      return Math.exp(mu + sigma * normInv(u))
    }
    case 'triangular': {
      const { min: a, mode: c, max: b } = d
      if (b === a) return a
      const split = (c - a) / (b - a)
      return u < split ? a + Math.sqrt(u * (b - a) * (c - a)) : b - Math.sqrt((1 - u) * (b - a) * (b - c))
    }
    case 'uniform':
      return d.min + u * (d.max - d.min)
    case 'pert': {
      if (d.max === d.min) return d.min
      const { alpha, beta } = pertShape(d.min, d.mode, d.max)
      return d.min + (d.max - d.min) * betaInverse(u, alpha, beta)
    }
    case 'discrete': {
      // Values in ascending order, so the inverse is monotone (needed for truncation and copulas).
      const p = normalisedProbabilities(d)
      const order = d.values.map((_, i) => i).sort((i, j) => d.values[i] - d.values[j])
      let running = 0
      for (const i of order) {
        running += p[i]
        if (u <= running + 1e-15) return d.values[i]
      }
      return d.values[order[order.length - 1]]
    }
  }
}

/** Inverse of the regularised incomplete beta function: Newton steps kept inside a shrinking bracket. */
export function betaInverse(u: number, a: number, b: number): number {
  if (u <= 0) return 0
  if (u >= 1) return 1
  let lo = 0
  let hi = 1
  // Start from the mean; every step either lands inside the bracket or is replaced by bisection.
  let x = a / (a + b)
  const logB = logBeta(a, b)
  for (let i = 0; i < 100; i++) {
    const f = betaInc(x, a, b) - u
    if (Math.abs(f) < 1e-14) return x
    if (f > 0) hi = x
    else lo = x
    const density = Math.exp((a - 1) * Math.log(x) + (b - 1) * Math.log1p(-x) - logB)
    let next = density > 0 && Number.isFinite(density) ? x - f / density : Number.NaN
    if (!(next > lo && next < hi)) next = (lo + hi) / 2
    if (Math.abs(next - x) < 1e-15) return next
    x = next
  }
  return x
}

function logBeta(a: number, b: number): number {
  return lnGamma(a) + lnGamma(b) - lnGamma(a + b)
}

// Lanczos (g = 7), as in src/functions/numeric.ts; repeated here to keep this module's imports small.
const LANCZOS = [
  0.99999999999980993, 676.5203681218851, -1259.1392167224028, 771.32342877765313, -176.61502916214059,
  12.507343278686905, -0.13857109526572012, 9.9843695780195716e-6, 1.5056327351493116e-7,
]
function lnGamma(x: number): number {
  if (x < 0.5) return Math.log(Math.PI / Math.abs(Math.sin(Math.PI * x))) - lnGamma(1 - x)
  const z = x - 1
  let sum = LANCZOS[0]
  for (let i = 1; i < 9; i++) sum += LANCZOS[i] / (z + i)
  const t = z + 7.5
  return 0.5 * Math.log(2 * Math.PI) + (z + 0.5) * Math.log(t) - t + Math.log(sum)
}

/**
 * One value for a uniform `u` in (0, 1), honouring truncation: u is mapped into the
 * slice of probability between the bounds, then through the inverse.
 */
export function sample(d: Distribution, u: number, truncation?: Truncation): number {
  if (!truncation || (truncation.lower == null && truncation.upper == null)) return inverseCdf(d, u)
  const lower = truncation.lower ?? -Infinity
  const upper = truncation.upper ?? Infinity
  // For a discrete distribution the lower bound itself is allowed: start just below its mass.
  const below = d.kind === 'discrete' ? cdf(d, lower) - pointMass(d, lower) : cdf(d, lower)
  const top = cdf(d, upper)
  const x = inverseCdf(d, Math.min(1 - 1e-16, Math.max(1e-16, below + u * (top - below))))
  return Math.min(upper, Math.max(lower, x))
}

/** A short description such as `Normal(100, 15)`, for report sheets. */
export function describeDistribution(d: Distribution, truncation?: Truncation): string {
  const n = (value: number) => String(Number(value.toPrecision(6)))
  let body: string
  switch (d.kind) {
    case 'normal':
    case 'lognormal':
      body = `${n(d.mean)}, ${n(d.sd)}`
      break
    case 'triangular':
    case 'pert':
      body = `${n(d.min)}, ${n(d.mode)}, ${n(d.max)}`
      break
    case 'uniform':
      body = `${n(d.min)}, ${n(d.max)}`
      break
    case 'discrete':
      body = `{${d.values.map(n).join(',')}}, {${d.probabilities.map(n).join(',')}}`
      break
  }
  const lower = truncation?.lower
  const upper = truncation?.upper
  const cut = lower != null || upper != null ? ` truncated to [${lower ?? '−∞'}, ${upper ?? '∞'}]` : ''
  return `${DISTRIBUTION_LABELS[d.kind]}(${body})${cut}`
}

/** Reads a distribution out of saved JSON; null if it is not one. */
export function readDistribution(raw: unknown): Distribution | null {
  if (!raw || typeof raw !== 'object') return null
  const r = raw as Record<string, unknown>
  const num = (key: string) => (typeof r[key] === 'number' ? (r[key] as number) : Number.NaN)
  const nums = (key: string) => (Array.isArray(r[key]) ? (r[key] as unknown[]).map((v) => (typeof v === 'number' ? v : Number.NaN)) : [])
  switch (r.kind) {
    case 'normal':
    case 'lognormal':
      return { kind: r.kind, mean: num('mean'), sd: num('sd') }
    case 'triangular':
    case 'pert':
      return { kind: r.kind, min: num('min'), mode: num('mode'), max: num('max') }
    case 'uniform':
      return { kind: 'uniform', min: num('min'), max: num('max') }
    case 'discrete':
      return { kind: 'discrete', values: nums('values'), probabilities: nums('probabilities') }
    default:
      return null
  }
}
