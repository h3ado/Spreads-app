/**
 * Random Number Generation for the ToolPak: a seedable generator and the seven
 * distributions Excel's tool offers. Excel's own generator is not documented,
 * so a given seed gives a different (but repeatable) sequence here.
 */
import { logGamma } from '../../functions/numeric'
import { normInv } from './distributions'

/** A seeded uniform generator on [0, 1) (xoshiro128**, seeded through splitmix32). Without a seed, one is drawn. */
export function createRandom(seed?: number | null): () => number {
  let s = (seed === undefined || seed === null || !Number.isFinite(seed) ? Math.floor(Math.random() * 2 ** 32) : Math.floor(seed)) >>> 0
  const splitmix = () => {
    s = (s + 0x9e3779b9) >>> 0
    let z = s
    z = Math.imul(z ^ (z >>> 16), 0x85ebca6b) >>> 0
    z = Math.imul(z ^ (z >>> 13), 0xc2b2ae35) >>> 0
    return (z ^ (z >>> 16)) >>> 0
  }
  let a = splitmix()
  let b = splitmix()
  let c = splitmix()
  let d = splitmix()
  return () => {
    const result = Math.imul(rotl(Math.imul(b, 5), 7), 9) >>> 0
    const t = b << 9
    c ^= a
    d ^= b
    b ^= c
    a ^= d
    c ^= t
    d = rotl(d, 11)
    return result / 2 ** 32
  }
}

const rotl = (x: number, k: number) => ((x << k) | (x >>> (32 - k))) >>> 0

export type Distribution =
  | { kind: 'uniform'; from: number; to: number }
  | { kind: 'normal'; mean: number; sd: number }
  | { kind: 'bernoulli'; p: number }
  | { kind: 'binomial'; p: number; trials: number }
  | { kind: 'poisson'; lambda: number }
  | { kind: 'patterned'; from: number; to: number; step: number; repeatNumber: number; repeatSequence: number }
  | { kind: 'discrete'; values: number[]; probabilities: number[] }

export function distributionProblem(d: Distribution): string | null {
  switch (d.kind) {
    case 'uniform': return d.from <= d.to ? null : 'Between: the first value must not be larger than the second.'
    case 'normal': return d.sd >= 0 ? null : 'Standard deviation must not be negative.'
    case 'bernoulli': return d.p >= 0 && d.p <= 1 ? null : 'p Value must be between 0 and 1.'
    case 'binomial': return d.p >= 0 && d.p <= 1 && Number.isInteger(d.trials) && d.trials >= 0 ? null : 'Enter p between 0 and 1 and a whole number of trials.'
    case 'poisson': return d.lambda > 0 ? null : 'Lambda must be greater than 0.'
    case 'patterned': {
      if (!(d.step !== 0 && Number.isInteger(d.repeatNumber) && d.repeatNumber >= 1 && Number.isInteger(d.repeatSequence) && d.repeatSequence >= 1)) {
        return 'Enter a non-zero step and repeat counts of at least 1.'
      }
      return (d.to - d.from) / d.step >= 0 ? null : 'The step goes the wrong way for the From and To values.'
    }
    case 'discrete': {
      if (!d.values.length || d.values.length !== d.probabilities.length) return 'The value and probability input range must have two columns of numbers.'
      if (d.probabilities.some((p) => p < 0)) return 'Probabilities must not be negative.'
      const total = d.probabilities.reduce((a, b) => a + b, 0)
      return Math.abs(total - 1) < 1e-9 ? null : 'Probabilities in the value and probability input range must add up to 1.'
    }
  }
}

/** The patterned sequence, once: each number repeated, the whole repeated. */
export function patternedSequence(d: Extract<Distribution, { kind: 'patterned' }>): number[] {
  const once: number[] = []
  const count = Math.floor((d.to - d.from) / d.step + 1e-9)
  for (let i = 0; i <= count; i++) {
    const value = d.from + i * d.step
    for (let r = 0; r < d.repeatNumber; r++) once.push(value)
  }
  const out: number[] = []
  for (let r = 0; r < d.repeatSequence; r++) out.push(...once)
  return out
}

/** One draw. */
export function draw(d: Distribution, random: () => number): number {
  switch (d.kind) {
    case 'uniform': return d.from + (d.to - d.from) * random()
    case 'normal': {
      // Inverse transform keeps one uniform per draw, so a seed maps to one sequence.
      let u = random()
      while (u === 0) u = random()
      return d.mean + d.sd * normInv(u)
    }
    case 'bernoulli': return random() < d.p ? 1 : 0
    case 'binomial': {
      if (d.trials <= 1000) {
        let successes = 0
        for (let i = 0; i < d.trials; i++) if (random() < d.p) successes++
        return successes
      }
      return inverseDiscrete(random(), (k) => binomialPmf(k, d.trials, d.p), d.trials)
    }
    case 'poisson': {
      if (d.lambda < 30) {
        // Knuth's product method.
        const limit = Math.exp(-d.lambda)
        let k = 0
        let p = random()
        while (p > limit) {
          k++
          p *= random()
        }
        return k
      }
      return inverseDiscrete(random(), (k) => Math.exp(k * Math.log(d.lambda) - d.lambda - logFactorial(k)), Infinity)
    }
    case 'discrete': {
      const u = random()
      let running = 0
      for (let i = 0; i < d.values.length; i++) {
        running += d.probabilities[i]
        if (u < running) return d.values[i]
      }
      return d.values[d.values.length - 1]
    }
    case 'patterned': return d.from
  }
}

function inverseDiscrete(u: number, pmf: (k: number) => number, max: number): number {
  let running = 0
  for (let k = 0; k <= max; k++) {
    running += pmf(k)
    if (u < running) return k
    if (k > 1e7) return k
  }
  return max
}

const logFactorial = (k: number): number => (k < 2 ? 0 : logGamma(k + 1))

function binomialPmf(k: number, n: number, p: number): number {
  return Math.exp(logFactorial(n) - logFactorial(k) - logFactorial(n - k) + k * Math.log(p) + (n - k) * Math.log1p(-p))
}

/** `rows` x `columns` values. Patterned output fills each column with the sequence (cut or cycled to `rows`). */
export function generate(d: Distribution, rows: number, columns: number, seed?: number | null): number[][] {
  if (d.kind === 'patterned') {
    const sequence = patternedSequence(d)
    return Array.from({ length: rows }, (_, i) => Array.from({ length: columns }, () => sequence[i % sequence.length]))
  }
  const random = createRandom(seed)
  // Excel fills column by column.
  const out = Array.from({ length: rows }, () => new Array<number>(columns).fill(0))
  for (let c = 0; c < columns; c++) for (let r = 0; r < rows; r++) out[r][c] = draw(d, random)
  return out
}
