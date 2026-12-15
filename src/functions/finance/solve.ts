/**
 * Root finding for the finance functions: Brent's method on a bracket, and the dated
 * cash-flow (XIRR) solver used by XIRR.ROBUST and by XIRR with a negative guess.
 * Pure; no engine imports.
 */

/** Brent's method on [a, b] with f(a), f(b) of opposite signs (or one zero). Null if not bracketed. */
export function brent(f: (x: number) => number, a: number, b: number, tolerance = 1e-14, maxIterations = 200): number | null {
  let fa = f(a)
  let fb = f(b)
  if (!Number.isFinite(fa) || !Number.isFinite(fb)) return null
  if (fa === 0) return a
  if (fb === 0) return b
  if (fa * fb > 0) return null
  let c = a
  let fc = fa
  let d = b - a
  let e = d
  for (let i = 0; i < maxIterations; i++) {
    if (fb * fc > 0) {
      c = a
      fc = fa
      d = b - a
      e = d
    }
    if (Math.abs(fc) < Math.abs(fb)) {
      a = b
      b = c
      c = a
      fa = fb
      fb = fc
      fc = fa
    }
    const tol = 2 * Number.EPSILON * Math.abs(b) + tolerance / 2
    const m = (c - b) / 2
    if (Math.abs(m) <= tol || fb === 0) return b
    if (Math.abs(e) >= tol && Math.abs(fa) > Math.abs(fb)) {
      // Inverse quadratic interpolation, or the secant step when only two points differ.
      const s = fb / fa
      let p: number
      let q: number
      if (a === c) {
        p = 2 * m * s
        q = 1 - s
      } else {
        const qq = fa / fc
        const r = fb / fc
        p = s * (2 * m * qq * (qq - r) - (b - a) * (r - 1))
        q = (qq - 1) * (r - 1) * (s - 1)
      }
      if (p > 0) q = -q
      else p = -p
      if (2 * p < Math.min(3 * m * q - Math.abs(tol * q), Math.abs(e * q))) {
        e = d
        d = p / q
      } else {
        d = m
        e = d
      }
    } else {
      d = m
      e = d
    }
    a = b
    fa = fb
    b += Math.abs(d) > tol ? d : m > 0 ? tol : -tol
    fb = f(b)
    if (!Number.isFinite(fb)) return null
  }
  return b
}

export interface DatedFlows {
  values: number[]
  /** Years from the first date: (date - first) / 365, as XIRR counts them. */
  times: number[]
}

export function datedFlows(values: number[], dates: number[]): DatedFlows {
  return { values, times: dates.map((d) => (d - dates[0]) / 365) }
}

/** XNPV of the flows at a rate. */
export function xnpv({ values, times }: DatedFlows, rate: number): number {
  let sum = 0
  for (let i = 0; i < values.length; i++) sum += values[i] / (1 + rate) ** times[i]
  return sum
}

function xnpvDerivative({ values, times }: DatedFlows, rate: number): number {
  let sum = 0
  for (let i = 0; i < values.length; i++) sum -= (times[i] * values[i]) / (1 + rate) ** (times[i] + 1)
  return sum
}

/** Newton's method from the guess, as Excel's XIRR does (at most 100 steps). Null when it does not converge. */
export function xirrNewton(flows: DatedFlows, guess: number): number | null {
  const scale = flows.values.reduce((s, v) => s + Math.abs(v), 0)
  let rate = guess
  for (let i = 0; i < 100; i++) {
    const value = xnpv(flows, rate)
    const slope = xnpvDerivative(flows, rate)
    if (!Number.isFinite(value) || !Number.isFinite(slope) || slope === 0) return null
    let next = rate - value / slope
    // Stay inside the domain: halve the way to -1 instead of stepping past it.
    if (next <= -1) next = (rate - 1) / 2
    if (Math.abs(next - rate) <= 1e-12 * Math.max(1, Math.abs(rate))) {
      return Math.abs(xnpv(flows, next)) <= 1e-9 * scale ? next : null
    }
    rate = next
  }
  return null
}

/**
 * Every bracket of a sign change of XNPV over rates from just above -100% to about
 * 2,200,000%, sampled evenly in log(1 + rate).
 */
export function xirrBrackets(flows: DatedFlows): Array<[number, number]> {
  const brackets: Array<[number, number]> = []
  const SAMPLES = 800
  const LOW = -18 // log(1 + rate): rate = -0.99999998
  const HIGH = 10 // rate = e^10 - 1
  let previous: { rate: number, value: number } | null = null
  for (let i = 0; i <= SAMPLES; i++) {
    const rate = Math.expm1(LOW + ((HIGH - LOW) * i) / SAMPLES)
    const value = xnpv(flows, rate)
    if (!Number.isFinite(value)) {
      previous = null
      continue
    }
    if (value === 0) brackets.push([rate, rate])
    else if (previous && previous.value !== 0 && Math.sign(previous.value) !== Math.sign(value)) brackets.push([previous.rate, rate])
    previous = { rate, value }
  }
  return brackets
}

/**
 * XIRR that does not give up when Newton's method does. Candidates are the root Newton's
 * method reaches from the guess (what XIRR returns when it converges) and every sign change
 * of XNPV, bracketed and solved with Brent's method; the candidate nearest the guess wins.
 * With a single root that is XIRR's answer; flows that change sign more than once can have
 * several roots, and then the guess chooses. Null when there is none.
 */
export function robustXirr(flows: DatedFlows, guess: number): number | null {
  const newton = xirrNewton(flows, guess)
  let best: number | null = newton !== null && newton > -1 ? newton : null
  for (const [a, b] of xirrBrackets(flows)) {
    const root = a === b ? a : brent((r) => xnpv(flows, r), a, b, 1e-15)
    if (root === null) continue
    // The same root as Newton's (to rounding) keeps Newton's digits, so results equal XIRR's.
    if (best !== null && Math.abs(root - best) <= 1e-9 * Math.max(1, Math.abs(best))) continue
    if (best === null || Math.abs(root - guess) < Math.abs(best - guess)) best = root
  }
  return best
}
