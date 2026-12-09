/**
 * The Limits Report: for each variable, how far it can move down and up with
 * the others held at the solution while every constraint still holds, and the
 * objective at those two points. Exact for a linear model; for others a
 * ladder of step sizes and then bisection, every step batched across all
 * variables and both directions.
 */
import { type Problem, type SolveResult, violation } from './problem'

export interface Limit {
  lower: number | null
  lowerObjective: number | null
  upper: number | null
  upperObjective: number | null
}

const FEASIBLE = 1e-6

export async function computeLimits(problem: Problem, result: SolveResult): Promise<Limit[]> {
  const x = result.x
  const n = problem.n
  if (result.linear) {
    const { c, c0, A, b } = result.linear
    const objective = c.reduce((s, v, j) => s + v * x[j], c0)
    const rows = A.map((row, i) => row.reduce((s, v, j) => s + v * x[j], b[i]))
    return x.map((value, j) => {
      let lo = problem.lower[j] - value
      let hi = problem.upper[j] - value
      problem.rows.forEach((kind, i) => {
        const a = A[i][j]
        if (Math.abs(a) < 1e-15) return
        // Row value along the move: rows[i] + a t. A row already at its limit (within rounding) stays there.
        const r = Math.abs(rows[i]) <= 1e-9 * (problem.rowScale?.[i] ?? 1) ? 0 : rows[i]
        const toZero = -r / a
        if (kind === 'eq') {
          lo = Math.max(lo, 0)
          hi = Math.min(hi, 0)
        } else if ((kind === 'le') === a > 0) hi = Math.min(hi, toZero)
        else lo = Math.max(lo, toZero)
      })
      const at = (t: number) => (Number.isFinite(t) ? value + t : null)
      const objectiveAt = (t: number) => (Number.isFinite(t) ? objective + c[j] * t : null)
      return { lower: at(lo) ?? -Infinity, lowerObjective: objectiveAt(lo), upper: at(hi) ?? Infinity, upperObjective: objectiveAt(hi) }
    })
  }

  // One search per variable and direction.
  const searches = Array.from({ length: 2 * n }, (_, k) => ({ j: k >> 1, direction: k % 2 ? 1 : -1 }))
  const room = (j: number, direction: number) => (direction > 0 ? problem.upper[j] - x[j] : x[j] - problem.lower[j])
  const point = (j: number, t: number) => x.map((v, k) => (k === j ? v + t : v))
  const ok = (value: Awaited<ReturnType<Problem['evaluate']>>[number], p: number[]) => value !== null && violation(problem, p, value.rows) <= FEASIBLE * 10

  // Ladder: steps from tiny to huge, capped at the bound.
  const ladder = Array.from({ length: 61 }, (_, k) => 2 ** (k - 20))
  const steps = searches.map(({ j, direction }) => {
    const limit = room(j, direction)
    const scale = Math.max(1, Math.abs(x[j]))
    const list = ladder.map((s) => s * scale).filter((t) => t < limit)
    if (Number.isFinite(limit)) list.push(limit)
    return list
  })
  const points = searches.flatMap(({ j, direction }, k) => steps[k].map((t) => point(j, direction * t)))
  const values = await problem.evaluate(points)
  let p = 0
  const brackets = searches.map((_, k) => {
    let good = 0
    let bad: number | null = null
    for (const t of steps[k]) {
      const value = values[p]
      const at = points[p++]
      if (bad !== null) continue
      if (ok(value, at)) good = t
      else bad = t
    }
    return { good, bad }
  })
  for (let round = 0; round < 40; round++) {
    const open = brackets.map((b, k) => (b.bad !== null && b.bad - b.good > 1e-9 * Math.max(1, Math.abs(x[searches[k].j])) ? k : -1)).filter((k) => k >= 0)
    if (!open.length) break
    const probes = open.map((k) => point(searches[k].j, searches[k].direction * (brackets[k].good + brackets[k].bad!) / 2))
    const results = await problem.evaluate(probes)
    open.forEach((k, i) => {
      const middle = (brackets[k].good + brackets[k].bad!) / 2
      if (ok(results[i], probes[i])) brackets[k].good = middle
      else brackets[k].bad = middle
    })
  }
  const ends = searches.map(({ j, direction }, k) => (brackets[k].bad === null && !Number.isFinite(room(j, direction)) ? null : x[j] + direction * brackets[k].good))
  const finite = ends.map((end, k) => (end === null ? null : point(searches[k].j, end - x[searches[k].j])))
  const objectives = await problem.evaluate(finite.filter((v): v is number[] => v !== null))
  let q = 0
  const objectiveAt = finite.map((v) => (v === null ? null : objectives[q++]?.objective ?? null))
  return Array.from({ length: n }, (_, j) => ({
    lower: ends[2 * j] ?? -Infinity,
    lowerObjective: objectiveAt[2 * j],
    upper: ends[2 * j + 1] ?? Infinity,
    upperObjective: objectiveAt[2 * j + 1],
  }))
}
