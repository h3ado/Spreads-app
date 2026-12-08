/**
 * One-dimensional root finding for Goal Seek. Pure: the function to solve is
 * handed in, so this file knows nothing about spreadsheets.
 *
 * The function may be expensive (each call recalculates part of a workbook),
 * may be undefined in places (a formula error), may jump, and may have several
 * roots or none. So the search is in three stages:
 *  1. Bracket: step outwards from the start value in both directions with
 *     geometrically growing steps until the residual changes sign. Going both
 *     ways at the same pace finds the root nearest the start first.
 *  2. Brent's method inside the bracket: guaranteed to converge, and fast on
 *     smooth functions. A sign change across a jump or a pole is not a root;
 *     that is noticed (the residual never gets small), and bracketing resumes
 *     further out.
 *  3. If no sign change exists (the curve only touches the target, or never
 *     reaches it), a secant iteration from the best point seen, and then a
 *     golden-section search for the nearest approach.
 * Whatever happens, the best point seen is returned, so "could not solve"
 * still reports the closest value.
 */

/** Residual `f(x) - target`, or null where the function has no numeric value. */
export type Residual = (x: number) => Promise<number | null> | number | null

export interface SolvePoint {
  x: number
  residual: number | null
  evaluations: number
  /** The closest point so far. */
  best: { x: number; residual: number } | null
}

export interface SolveOptions {
  start: number
  /** The search succeeds when |residual| is at or below this. */
  tolerance: number
  /** Budget of function evaluations. Default 400. */
  maxEvaluations?: number
  /** Called after every evaluation. It may wait (pause) or throw (cancel). */
  onEvaluation?: (point: SolvePoint) => Promise<void> | void
}

export interface SolveResult {
  solved: boolean
  /** The root, or the closest point found. The start value if nothing could be evaluated. */
  x: number
  /** Residual at `x`; null if the function had no value anywhere it was tried. */
  residual: number | null
  evaluations: number
  method: 'start' | 'brent' | 'secant' | 'none'
}

const EPSILON = 2.220446049250313e-16
const GROWTH = 1.6
const MAX_EXPANSIONS = 90
/** A side of the search is abandoned after this many undefined values in a row. */
const MAX_UNDEFINED_RUN = 12

class OutOfBudget extends Error {}

interface Point { x: number; r: number }

export async function findRoot(residual: Residual, options: SolveOptions): Promise<SolveResult> {
  const { start, tolerance } = options
  const budget = options.maxEvaluations ?? 400
  const seen = new Map<number, number | null>()
  let evaluations = 0
  // Held in an object so the compiler does not narrow it to null across the closures below.
  const state: { best: Point | null } = { best: null }

  const better = (candidate: Point) => {
    const best = state.best
    if (!best) return true
    const a = Math.abs(candidate.r)
    const b = Math.abs(best.r)
    // Among equally good points, the one nearer the start is the less surprising answer.
    return a < b || (a === b && Math.abs(candidate.x - start) < Math.abs(best.x - start))
  }

  const at = async (x: number): Promise<number | null> => {
    if (!Number.isFinite(x)) return null
    if (seen.has(x)) return seen.get(x)!
    if (evaluations >= budget) throw new OutOfBudget()
    evaluations++
    const raw = await residual(x)
    const r = typeof raw === 'number' && Number.isFinite(raw) ? raw : null
    seen.set(x, r)
    if (r !== null && better({ x, r })) state.best = { x, r }
    await options.onEvaluation?.({ x, residual: r, evaluations, best: state.best && { x: state.best.x, residual: state.best.r } })
    return r
  }

  const solved = () => state.best !== null && Math.abs(state.best.r) <= tolerance
  const finish = (method: SolveResult['method']): SolveResult => ({
    solved: solved(),
    x: state.best ? state.best.x : start,
    residual: state.best ? state.best.r : null,
    evaluations,
    method: state.best ? method : 'none',
  })
  /** Distance from the start to where a straight line through the bracket's ends crosses zero. */
  const crossing = ([inner, outer]: [Point, Point]): number => {
    const t = inner.r / (inner.r - outer.r)
    return Math.abs(inner.x + t * (outer.x - inner.x) - start)
  }

  /** Brent's method on a bracket whose ends have residuals of opposite sign. Returns when it has converged or cannot go on. */
  const brent = async (lower: Point, upper: Point): Promise<void> => {
    let a = lower.x
    let fa = lower.r
    let b = upper.x
    let fb = upper.r
    let c = b
    let fc = fb
    let d = b - a
    let e = d
    for (let i = 0; i < 200; i++) {
      if ((fb > 0 && fc > 0) || (fb < 0 && fc < 0)) {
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
      const tol = 2 * EPSILON * Math.abs(b) + Number.MIN_VALUE
      const xm = 0.5 * (c - b)
      if (Math.abs(fb) <= tolerance || Math.abs(xm) <= tol) return
      if (Math.abs(e) >= tol && Math.abs(fa) > Math.abs(fb)) {
        // Inverse quadratic interpolation, or the secant when only two points are distinct.
        const s = fb / fa
        let p: number
        let q: number
        if (a === c) {
          p = 2 * xm * s
          q = 1 - s
        } else {
          const qq = fa / fc
          const r = fb / fc
          p = s * (2 * xm * qq * (qq - r) - (b - a) * (r - 1))
          q = (qq - 1) * (r - 1) * (s - 1)
        }
        if (p > 0) q = -q
        p = Math.abs(p)
        if (2 * p < Math.min(3 * xm * q - Math.abs(tol * q), Math.abs(e * q))) {
          e = d
          d = p / q
        } else {
          d = xm
          e = d
        }
      } else {
        d = xm
        e = d
      }
      a = b
      fa = fb
      let next = Math.abs(d) > tol ? b + d : b + (xm > 0 ? tol : -tol)
      let value = await at(next)
      if (value === null) {
        // Undefined at the interpolated point: fall back to the midpoint of the bracket.
        next = a + xm
        value = await at(next)
        if (value === null) return
        d = xm
        e = d
      }
      b = next
      fb = value
    }
  }

  try {
    // A start value where the formula is an error: look around for somewhere it is not.
    let origin: Point | null = null
    const r0 = await at(start)
    if (r0 !== null) origin = { x: start, r: r0 }
    const h0 = Math.abs(start) > 0 ? Math.abs(start) * 0.01 : 0.01
    for (let k = 0; !origin && k < 40; k++) {
      for (const x of [start + h0 * GROWTH ** k, start - h0 * GROWTH ** k]) {
        const r = await at(x)
        if (r !== null) {
          origin = { x, r }
          break
        }
      }
    }
    if (!origin) return finish('none')
    if (solved()) return finish('start')

    // Stage 1 and 2: expand outwards, solving inside each sign change as it appears.
    const h = Math.abs(origin.x) > 0 ? Math.abs(origin.x) * 0.01 : 0.01
    const sides = [
      { direction: 1, last: origin, undefinedRun: 0 },
      { direction: -1, last: origin, undefinedRun: 0 },
    ]
    const expansionBudget = Math.floor(budget * 0.7)
    for (let k = 0; k < MAX_EXPANSIONS && evaluations < expansionBudget; k++) {
      const brackets: Array<[Point, Point]> = []
      for (const side of sides) {
        if (side.undefinedRun >= MAX_UNDEFINED_RUN) continue
        const x = origin.x + side.direction * h * GROWTH ** k
        const r = await at(x)
        if (r === null) {
          side.undefinedRun++
          continue
        }
        side.undefinedRun = 0
        const point = { x, r }
        if (solved()) return finish('brent')
        if (Math.sign(r) !== Math.sign(side.last.r)) brackets.push([side.last, point])
        side.last = point
      }
      // Both directions crossed at the same distance: take the crossing that looks nearer first.
      brackets.sort((p, q) => crossing(p) - crossing(q))
      for (const [inner, outer] of brackets) {
        await brent(inner, outer)
        if (solved()) return finish('brent')
      }
    }

    // Stage 3: no sign change anywhere. Secant steps from the best point may still close in on a touching root.
    let p1: Point = state.best!
    let p0: Point = { x: p1.x + (Math.abs(p1.x) > 0 ? Math.abs(p1.x) * 1e-4 : 1e-4), r: 0 }
    const first = await at(p0.x)
    if (first === null) return finish('secant')
    p0.r = first
    for (let i = 0; i < 60 && !solved(); i++) {
      if (p1.r === p0.r) break
      let step = -p1.r * (p1.x - p0.x) / (p1.r - p0.r)
      let next: number | null = null
      let x = p1.x
      for (let shrink = 0; shrink < 6; shrink++) {
        x = p1.x + step
        if (x === p1.x) break
        next = await at(x)
        if (next !== null) break
        step /= 2
      }
      if (next === null) break
      p0 = p1
      p1 = { x, r: next }
      // Once steps stop improving on the best point the iteration is wandering, not converging.
      if (i > 8 && Math.abs(p1.r) > 4 * Math.abs(state.best!.r) && Math.abs(p0.r) > 4 * Math.abs(state.best!.r)) break
    }
    if (solved()) return finish('secant')

    // Still unsolved: the target is out of reach. Close in on the nearest approach so the
    // value reported as "closest" really is, by golden-section search between the best
    // point's neighbours among everything evaluated so far.
    const points = [...seen.entries()].filter((entry): entry is [number, number] => entry[1] !== null).sort((p, q) => p[0] - q[0])
    const index = points.findIndex(([x]) => x === state.best!.x)
    let lo = points[Math.max(index - 1, 0)][0]
    let hi = points[Math.min(index + 1, points.length - 1)][0]
    const ratio = (Math.sqrt(5) - 1) / 2
    const miss = async (x: number) => Math.abs((await at(x)) ?? Infinity)
    let x1 = hi - ratio * (hi - lo)
    let x2 = lo + ratio * (hi - lo)
    let f1 = await miss(x1)
    let f2 = await miss(x2)
    for (let i = 0; i < 60 && hi - lo > 1e-10 * Math.max(1, Math.abs(lo), Math.abs(hi)); i++) {
      if (f1 <= f2) {
        hi = x2
        x2 = x1
        f2 = f1
        x1 = hi - ratio * (hi - lo)
        f1 = await miss(x1)
      } else {
        lo = x1
        x1 = x2
        f1 = f2
        x2 = lo + ratio * (hi - lo)
        f2 = await miss(x2)
      }
    }
    return finish('secant')
  } catch (error) {
    if (error instanceof OutOfBudget) return finish('secant')
    throw error
  }
}
