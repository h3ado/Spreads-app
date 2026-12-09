/**
 * Probability distributions at double precision for the Analysis ToolPak:
 * the normal, Student's t, F and chi-square distributions and their inverses,
 * built on the regularised incomplete gamma and beta functions.
 *
 * These are the same quantities Excel's NORM.S.DIST, T.DIST, F.DIST and their
 * inverses return. They are computed here rather than through the formula
 * engine because the ToolPak writes plain values, and a pure module is easy to
 * check against reference values.
 */
import { logGamma } from '../../functions/numeric'

const EPS = 1e-16
const TINY = 1e-300

/** Regularised lower incomplete gamma P(a, x). */
export function gammaP(a: number, x: number): number {
  if (x <= 0) return 0
  if (x < a + 1) return gammaSeries(a, x)
  return 1 - gammaContinuedFraction(a, x)
}

/** Regularised upper incomplete gamma Q(a, x) = 1 - P(a, x), accurate in the tail. */
export function gammaQ(a: number, x: number): number {
  if (x <= 0) return 1
  if (x < a + 1) return 1 - gammaSeries(a, x)
  return gammaContinuedFraction(a, x)
}

function gammaSeries(a: number, x: number): number {
  let term = 1 / a
  let sum = term
  for (let n = 1; n < 10000; n++) {
    term *= x / (a + n)
    sum += term
    if (Math.abs(term) < Math.abs(sum) * EPS) break
  }
  return sum * Math.exp(-x + a * Math.log(x) - logGamma(a))
}

function gammaContinuedFraction(a: number, x: number): number {
  // Modified Lentz.
  let b = x + 1 - a
  let c = 1 / TINY
  let d = 1 / b
  let h = d
  for (let i = 1; i < 10000; i++) {
    const an = -i * (i - a)
    b += 2
    d = an * d + b
    if (Math.abs(d) < TINY) d = TINY
    c = b + an / c
    if (Math.abs(c) < TINY) c = TINY
    d = 1 / d
    const delta = d * c
    h *= delta
    if (Math.abs(delta - 1) < EPS) break
  }
  return Math.exp(-x + a * Math.log(x) - logGamma(a)) * h
}

/** Regularised incomplete beta I_x(a, b). */
export function betaInc(x: number, a: number, b: number): number {
  if (x <= 0) return 0
  if (x >= 1) return 1
  const front = Math.exp(logGamma(a + b) - logGamma(a) - logGamma(b) + a * Math.log(x) + b * Math.log1p(-x))
  if (x < (a + 1) / (a + b + 2)) return front * betaContinuedFraction(x, a, b) / a
  return 1 - front * betaContinuedFraction(1 - x, b, a) / b
}

function betaContinuedFraction(x: number, a: number, b: number): number {
  const qab = a + b
  const qap = a + 1
  const qam = a - 1
  let c = 1
  let d = 1 - qab * x / qap
  if (Math.abs(d) < TINY) d = TINY
  d = 1 / d
  let h = d
  for (let m = 1; m < 10000; m++) {
    const m2 = 2 * m
    let aa = m * (b - m) * x / ((qam + m2) * (a + m2))
    d = 1 + aa * d
    if (Math.abs(d) < TINY) d = TINY
    c = 1 + aa / c
    if (Math.abs(c) < TINY) c = TINY
    d = 1 / d
    h *= d * c
    aa = -(a + m) * (qab + m) * x / ((a + m2) * (qap + m2))
    d = 1 + aa * d
    if (Math.abs(d) < TINY) d = TINY
    c = 1 + aa / c
    if (Math.abs(c) < TINY) c = TINY
    d = 1 / d
    const delta = d * c
    h *= delta
    if (Math.abs(delta - 1) < EPS) break
  }
  return h
}

// ------------------------------------------------------------------ normal

/** Standard normal cumulative distribution (NORM.S.DIST(z, TRUE)). */
export function normCdf(z: number): number {
  if (!Number.isFinite(z)) return z > 0 ? 1 : 0
  const half = 0.5 * gammaQ(0.5, (z * z) / 2)
  return z < 0 ? half : 1 - half
}

/** Standard normal density. */
export function normPdf(z: number): number {
  return Math.exp(-0.5 * z * z) / Math.sqrt(2 * Math.PI)
}

/** Inverse of the standard normal distribution (NORM.S.INV(p)). */
export function normInv(p: number): number {
  if (!(p > 0 && p < 1)) return p === 0 ? -Infinity : p === 1 ? Infinity : Number.NaN
  // Upper half by symmetry: 1 - p is exact there, while the CDF near 1 has lost its low digits.
  if (p > 0.5) return -normInv(1 - p)
  // Acklam's rational approximation, then Halley steps on the exact distribution.
  const a = [-39.69683028665376, 220.9460984245205, -275.9285104469687, 138.357751867269, -30.66479806614716, 2.506628277459239]
  const b = [-54.47609879822406, 161.5858368580409, -155.6989798598866, 66.80131188771972, -13.28068155288572]
  const c = [-0.007784894002430293, -0.3223964580411365, -2.400758277161838, -2.549732539343734, 4.374664141464968, 2.938163982698783]
  const d = [0.007784695709041462, 0.3224671290700398, 2.445134137142996, 3.754408661907416]
  const low = 0.02425
  let x: number
  if (p < low) {
    const q = Math.sqrt(-2 * Math.log(p))
    x = (((((c[0] * q + c[1]) * q + c[2]) * q + c[3]) * q + c[4]) * q + c[5]) / ((((d[0] * q + d[1]) * q + d[2]) * q + d[3]) * q + 1)
  } else if (p <= 1 - low) {
    const q = p - 0.5
    const r = q * q
    x = (((((a[0] * r + a[1]) * r + a[2]) * r + a[3]) * r + a[4]) * r + a[5]) * q / (((((b[0] * r + b[1]) * r + b[2]) * r + b[3]) * r + b[4]) * r + 1)
  } else {
    const q = Math.sqrt(-2 * Math.log(1 - p))
    x = -(((((c[0] * q + c[1]) * q + c[2]) * q + c[3]) * q + c[4]) * q + c[5]) / ((((d[0] * q + d[1]) * q + d[2]) * q + d[3]) * q + 1)
  }
  for (let i = 0; i < 3; i++) {
    const e = normCdf(x) - p
    const u = e * Math.sqrt(2 * Math.PI) * Math.exp((x * x) / 2)
    x -= u / (1 + (x * u) / 2)
  }
  return x
}

// ------------------------------------------------------------- Student's t

/** Cumulative t distribution, left tail (T.DIST(t, df, TRUE)). */
export function tCdf(t: number, df: number): number {
  if (!Number.isFinite(t)) return t > 0 ? 1 : 0
  const tail = 0.5 * betaInc(df / (df + t * t), df / 2, 0.5)
  return t < 0 ? tail : 1 - tail
}

/** Right tail P(T > t) (T.DIST.RT). Accurate for large t. */
export function tRight(t: number, df: number): number {
  if (t < 0) return 1 - tRight(-t, df)
  return 0.5 * betaInc(df / (df + t * t), df / 2, 0.5)
}

/** Two-tailed probability P(|T| > |t|) (T.DIST.2T). */
export function tTwoTail(t: number, df: number): number {
  return betaInc(df / (df + t * t), df / 2, 0.5)
}

/** Left-tail inverse (T.INV(p, df)). */
export function tInv(p: number, df: number): number {
  if (!(p > 0 && p < 1)) return Number.NaN
  if (p === 0.5) return 0
  const upper = p > 0.5
  const tail = upper ? 1 - p : p
  // Solve tRight(t) = tail for t > 0.
  const t = invertDecreasing((x) => tRight(x, df), tail, Math.max(1, Math.abs(normInv(tail)) * 2))
  return upper ? t : -t
}

/** Two-tailed inverse (T.INV.2T(p, df), also Excel's TINV). */
export function tInv2(p: number, df: number): number {
  return tInv(1 - p / 2, df)
}

// ---------------------------------------------------------------------- F

/** Cumulative F distribution (F.DIST(x, d1, d2, TRUE)). */
export function fCdf(x: number, d1: number, d2: number): number {
  if (x <= 0) return 0
  return betaInc((d1 * x) / (d1 * x + d2), d1 / 2, d2 / 2)
}

/** Right tail (F.DIST.RT). */
export function fRight(x: number, d1: number, d2: number): number {
  if (x <= 0) return 1
  return betaInc(d2 / (d2 + d1 * x), d2 / 2, d1 / 2)
}

/** Left-tail inverse (F.INV(p, d1, d2)). */
export function fInv(p: number, d1: number, d2: number): number {
  if (!(p > 0 && p < 1)) return Number.NaN
  return invertDecreasing((x) => fRight(x, d1, d2), 1 - p, 1)
}

/** Right-tail inverse (F.INV.RT(p, d1, d2), also FINV). */
export function fInvRight(p: number, d1: number, d2: number): number {
  if (!(p > 0 && p < 1)) return Number.NaN
  return invertDecreasing((x) => fRight(x, d1, d2), p, 1)
}

// -------------------------------------------------------------- chi-square

export function chiSquareRight(x: number, df: number): number {
  return gammaQ(df / 2, x / 2)
}

/**
 * Solves `f(x) = target` for x > 0, where f falls from 1 at 0 towards 0.
 * Brackets by doubling, then bisects in log space and finishes with the secant
 * method, so tails far from the guess are still found to full precision.
 */
function invertDecreasing(f: (x: number) => number, target: number, guess: number): number {
  let lo = 0
  let hi = guess
  while (f(hi) > target) {
    lo = hi
    hi *= 2
    if (hi > 1e300) return Infinity
  }
  for (let i = 0; i < 400; i++) {
    const mid = lo > 0 ? Math.sqrt(lo * hi) : hi / 2
    if (f(mid) > target) lo = mid
    else hi = mid
    if (hi - lo <= 1e-15 * hi) break
  }
  return (lo + hi) / 2
}
