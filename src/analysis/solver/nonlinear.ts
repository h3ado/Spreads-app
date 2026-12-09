/**
 * GRG Nonlinear: a smooth local optimiser in the role of Excel's GRG2 engine.
 *
 * Method: an augmented Lagrangian (Powell-Hestenes-Rockafellar) outer loop for
 * the general constraints around a projected quasi-Newton (BFGS) inner loop
 * that keeps the variables inside their bounds. Derivatives are finite
 * differences of the spreadsheet itself. Every evaluation the method needs at
 * one step is sent as one batch: the n (or 2n, central) gradient points
 * together, and a whole ladder of line-search step lengths together, so a
 * step costs two round trips to the formula worker however many variables
 * there are.
 *
 * Also here: multistart (random starting points within the bounds) and branch
 * and bound for int/bin constraints, both on top of the local optimiser.
 */
import { createRandom } from '../stats/random'
import type { SolverOptions } from './model'
import {
  type Control, type Evaluation, groupsHold, integral, type NonlinearSensitivity, type Problem, type SolveResult, SolverStatus, StoppedError, violation,
} from './problem'

interface Standard {
  F: number
  /** Constraints in standard form: `g <= 0` for inequalities, `h = 0` for equalities, scaled. */
  c: number[]
}

interface Point {
  x: number[]
  value: Standard
  raw: Evaluation
}

class LimitError extends Error {
  constructor(readonly status: SolverStatus) {
    super(String(status))
  }
}

const LINE_SEARCH = [1, 0.5, 0.25, 0.125, 0.0625, 0.03125, 0.015625, 0.0078125, 0.00390625, 0.001953125, 0.0009765625, 0.00024414, 0.00006104, 0.00001526]

export async function solveNonlinear(problem: Problem, options: SolverOptions, control: Control, overrides: { start?: number[]; lower?: number[]; upper?: number[] } = {}): Promise<SolveResult> {
  const n = problem.n
  const lower = overrides.lower ?? problem.lower
  const upper = overrides.upper ?? problem.upper
  const clip = (x: number[]) => x.map((v, j) => Math.min(upper[j], Math.max(lower[j], v)))
  const now = control.now ?? (() => performance.now())
  const started = now()
  const sign = problem.sense === 'max' ? -1 : 1
  const valueRow = problem.sense === 'value'
  const kinds: Array<'ineq' | 'eq'> = [...problem.rows.map((kind) => (kind === 'eq' ? 'eq' as const : 'ineq' as const)), ...(valueRow ? ['eq' as const] : [])]
  const m = kinds.length
  const rowScale = [...problem.rows.map((_, i) => 1 / Math.max(1e-12, problem.rowScale?.[i] ?? 1)), ...(valueRow ? [1 / Math.max(1, Math.abs(problem.target))] : [])]
  let fScale = 1
  let evaluations = 0
  let iterations = 0

  const standard = (raw: Evaluation): Standard => ({
    F: valueRow ? 0 : sign * fScale * raw.objective,
    c: kinds.map((_, i) => {
      if (i < problem.rows.length) {
        const value = raw.rows[i] * rowScale[i]
        return problem.rows[i] === 'ge' ? -value : value
      }
      return (raw.objective - problem.target) * rowScale[i]
    }),
  })

  const check = () => {
    if (control.stopped()) throw new StoppedError()
    if (options.maxTime && now() - started > options.maxTime * 1000) throw new LimitError(SolverStatus.TimeLimit)
  }

  const evaluate = async (points: number[][]): Promise<Array<Evaluation | null>> => {
    check()
    evaluations += points.length
    const values = await problem.evaluate(points)
    check()
    return values.map((value) => (value && Number.isFinite(value.objective) && value.rows.every(Number.isFinite) ? value : null))
  }

  const start = clip((overrides.start ?? problem.start).map((v) => (Number.isFinite(v) ? v : 0)))
  const [first] = await evaluate([start])
  if (!first) return { status: SolverStatus.ErrorValue, x: start, objective: null, iterations: 0, subproblems: 0, feasible: false }
  let current: Point = { x: start, raw: first, value: standard(first) }

  /** Gradient of F and Jacobian of c by finite differences, in one batch. */
  const derivatives = async (point: Point): Promise<{ gF: number[]; J: number[][] }> => {
    const central = options.derivatives === 'central'
    const steps = point.x.map((v) => (central ? 6e-6 : 1.5e-8) * Math.max(1, Math.abs(v)))
    const points: number[][] = []
    const plan: Array<{ j: number; h: number }> = []
    for (let j = 0; j < n; j++) {
      const h = steps[j]
      // Stay inside the bounds: step backwards from an upper bound.
      const forward = point.x[j] + h <= upper[j] ? h : -h
      if (central && point.x[j] - h >= lower[j] && point.x[j] + h <= upper[j]) {
        points.push(point.x.map((v, k) => (k === j ? v + h : v)), point.x.map((v, k) => (k === j ? v - h : v)))
        plan.push({ j, h: 0 })
      } else {
        points.push(point.x.map((v, k) => (k === j ? v + forward : v)))
        plan.push({ j, h: forward })
      }
    }
    const values = await evaluate(points)
    const gF = new Array<number>(n).fill(0)
    const J = Array.from({ length: m }, () => new Array<number>(n).fill(0))
    let p = 0
    for (const { j, h } of plan) {
      if (h === 0) {
        const plus = values[p++]
        const minus = values[p++]
        if (!plus || !minus) throw new LimitError(SolverStatus.ErrorValue)
        const a = standard(plus)
        const b = standard(minus)
        const width = 2 * steps[j]
        gF[j] = (a.F - b.F) / width
        for (let i = 0; i < m; i++) J[i][j] = (a.c[i] - b.c[i]) / width
      } else {
        const plus = values[p++]
        if (!plus) throw new LimitError(SolverStatus.ErrorValue)
        const a = standard(plus)
        gF[j] = (a.F - point.value.F) / h
        for (let i = 0; i < m; i++) J[i][j] = (a.c[i] - point.value.c[i]) / h
      }
    }
    return { gF, J }
  }

  const lambda = new Array<number>(m).fill(0)
  let rho = 10

  /**
   * Automatic scaling: the objective is divided by its typical size (its value, or its change across
   * the variables' range when the value is near zero), so the tests below mean the same for a
   * portfolio variance of 0.01 as for a profit of 1e6.
   */
  const scaleObjective = async () => {
    if (!options.scaling || valueRow) return
    try {
      const { gF } = await derivatives(current)
      const typicalX = Math.max(1, ...current.x.map(Math.abs))
      const size = Math.max(Math.abs(first.objective), Math.max(...gF.map(Math.abs)) * typicalX * 1e-2, 1e-10)
      fScale = 1 / size
    } catch (error) {
      if (!(error instanceof LimitError)) throw error
    }
    current = { ...current, value: standard(current.raw) }
  }

  const multipliers = (value: Standard) => value.c.map((c, i) => (kinds[i] === 'eq' ? lambda[i] + rho * c : Math.max(0, lambda[i] + rho * c)))
  const merit = (value: Standard) => {
    let total = value.F
    value.c.forEach((c, i) => {
      if (kinds[i] === 'eq') total += lambda[i] * c + (rho / 2) * c * c
      else total += (Math.max(0, lambda[i] + rho * c) ** 2 - lambda[i] ** 2) / (2 * rho)
    })
    return total
  }
  const meritGradient = (value: Standard, d: { gF: number[]; J: number[][] }) => {
    const mu = multipliers(value)
    return d.gF.map((g, j) => g + mu.reduce((sum, u, i) => sum + u * d.J[i][j], 0))
  }
  const maxViolation = (value: Standard) => value.c.reduce((worst, c, i) => Math.max(worst, kinds[i] === 'eq' ? Math.abs(c) : Math.max(0, c)), 0)
  const projectedGradientNorm = (x: number[], g: number[]) => x.reduce((worst, v, j) => Math.max(worst, Math.abs(Math.min(upper[j], Math.max(lower[j], v - g[j])) - v)), 0)

  /** Bound-constrained minimisation of the merit function from `current`. Returns whether it met the gradient test. */
  let lastDerivatives: { gF: number[]; J: number[][] } | null = null
  const inner = async (): Promise<'kkt' | 'converged' | 'stalled'> => {
    const outcome = await minimise()
    if (outcome === 'kkt' || !lastDerivatives) return outcome
    // Finite differences limit how small the gradient can be measured: forward ~1e-8, central ~1e-11.
    const tolerance = options.derivatives === 'central' ? 1e-7 : 1e-5
    const g = meritGradient(current.value, lastDerivatives)
    return projectedGradientNorm(current.x, g) <= tolerance * Math.max(1, Math.abs(merit(current.value))) ? 'kkt' : outcome
  }
  const minimise = async (): Promise<'kkt' | 'converged' | 'stalled'> => {
    let H: number[][] = identity(n)
    let scaled = false
    let d = await derivatives(current)
    let g = meritGradient(current.value, d)
    let L = merit(current.value)
    let quiet = 0
    let lastAlpha = 1
    for (let k = 0; k < 500; k++) {
      lastDerivatives = d
      const pg = projectedGradientNorm(current.x, g)
      // Keep going while steps still pay; `finish` below accepts a looser test once they stop.
      if (pg <= 1e-11 * Math.max(1, Math.abs(L))) return 'kkt'
      iterations++
      if (options.iterations && iterations > options.iterations) throw new LimitError(SolverStatus.IterationLimit)
      control.progress?.({ iteration: iterations, objective: valueRow ? current.raw.objective : current.raw.objective, subproblems: 0, feasible: maxViolation(current.value) <= options.precision })
      const eps = 1e-12
      const active = current.x.map((v, j) => (v <= lower[j] + eps * Math.max(1, Math.abs(v)) && g[j] > 0) || (v >= upper[j] - eps * Math.max(1, Math.abs(v)) && g[j] < 0))
      let direction = new Array<number>(n).fill(0)
      for (let i = 0; i < n; i++) {
        if (active[i]) continue
        let s = 0
        for (let j = 0; j < n; j++) if (!active[j]) s -= H[i][j] * g[j]
        direction[i] = s
      }
      let slope = dot(g, direction)
      if (!(slope < 0)) {
        H = identity(n)
        scaled = false
        direction = g.map((v, j) => (active[j] ? 0 : -v))
        slope = dot(g, direction)
        if (!(slope < 0)) return 'kkt'
      }
      // Keep a first, unscaled step from leaping across the whole number line.
      const size = Math.max(...direction.map(Math.abs))
      const limit = 1e3 * Math.max(1, ...current.x.map(Math.abs))
      if (size > limit) direction = direction.map((v) => (v * limit) / size)
      const alphas = lastAlpha === 1 ? [4, 2, ...LINE_SEARCH] : LINE_SEARCH
      const trials = alphas.map((alpha) => clip(current.x.map((v, j) => v + alpha * direction[j])))
      const values = await evaluate(trials)
      let best: { point: Point; L: number; alpha: number } | null = null
      let fallback: { point: Point; L: number; alpha: number } | null = null
      for (let t = 0; t < trials.length; t++) {
        const raw = values[t]
        if (!raw) continue
        const value = standard(raw)
        const Lt = merit(value)
        const point = { x: trials[t], raw, value }
        if (!fallback || Lt < fallback.L) fallback = { point, L: Lt, alpha: alphas[t] }
        const decrease = dot(g, trials[t].map((v, j) => v - current.x[j]))
        if (Lt <= L + 1e-4 * decrease && (!best || Lt < best.L)) best = { point, L: Lt, alpha: alphas[t] }
        // The ladder is ordered long to short: the first acceptable step below 1 is taken, as in backtracking.
        if (best && alphas[t] <= 1) break
      }
      const chosen = best ?? (fallback && fallback.L < L - 1e-15 * Math.max(1, Math.abs(L)) ? fallback : null)
      if (!chosen) return 'stalled'
      if (Math.abs(chosen.point.raw.objective) > 1e30 || chosen.point.x.some((v) => Math.abs(v) > 1e30)) throw new LimitError(SolverStatus.Unbounded)
      lastAlpha = chosen.alpha
      const s = chosen.point.x.map((v, j) => v - current.x[j])
      const previousL = L
      current = chosen.point
      L = chosen.L
      d = await derivatives(current)
      lastDerivatives = d
      const gNew = meritGradient(current.value, d)
      const y = gNew.map((v, j) => v - g[j])
      const sy = dot(s, y)
      if (sy > 1e-12 * Math.sqrt(dot(s, s) * dot(y, y))) {
        if (!scaled) {
          H = identity(n).map((row) => row.map((v) => (v * sy) / dot(y, y)))
          scaled = true
        }
        H = bfgs(H, s, y, sy)
      }
      g = gNew
      // Excel's convergence test: the objective barely moves for five iterations.
      if (Math.abs(L - previousL) <= options.convergence * 1e-4 * Math.max(1, Math.abs(L))) {
        if (++quiet >= 5) return 'converged'
      } else quiet = 0
    }
    return 'converged'
  }

  let outcome: 'kkt' | 'converged' | 'stalled' = 'converged'
  let status: SolverStatus
  try {
    await scaleObjective()
    let previousViolation = Infinity
    for (let outer = 0; outer < 60; outer++) {
      outcome = await inner()
      if (m === 0) break
      const v = maxViolation(current.value)
      if (v <= options.precision && (outcome === 'kkt' || outer > 0) && multipliersSettled(current.value)) break
      current.value.c.forEach((c, i) => {
        lambda[i] = kinds[i] === 'eq' ? lambda[i] + rho * c : Math.max(0, lambda[i] + rho * c)
      })
      if (v > 0.25 * previousViolation) rho = Math.min(rho * 10, 1e12)
      previousViolation = v
      if (v <= options.precision * 1e-3 && outcome !== 'stalled' && outer > 2) break
    }
    const feasible = violation(problem, current.x, current.raw.rows) <= Math.max(options.precision, 1e-9) * 10
      && (!valueRow || Math.abs(current.raw.objective - problem.target) <= options.precision * Math.max(1, Math.abs(problem.target)) * 10)
    status = !feasible ? SolverStatus.Infeasible : outcome === 'kkt' ? SolverStatus.Optimal : SolverStatus.Converged
  } catch (error) {
    if (error instanceof StoppedError) status = SolverStatus.Stopped
    else if (error instanceof LimitError) status = error.status
    else throw error
  }

  function multipliersSettled(value: Standard): boolean {
    // Complementarity: an inactive inequality must not keep a multiplier.
    return value.c.every((c, i) => kinds[i] === 'eq' || c > -options.precision || Math.max(0, lambda[i] + rho * c) === 0 || lambda[i] < 1e-9)
  }

  const feasible = violation(problem, current.x, current.raw.rows) <= Math.max(options.precision, 1e-9) * 10
  const result: SolveResult = { status, x: current.x, objective: current.raw.objective, iterations, subproblems: 0, feasible }
  if ((status === SolverStatus.Optimal || status === SolverStatus.Converged) && lastDerivatives) {
    result.sensitivity = nonlinearSensitivity(lastDerivatives, multipliers(current.value))
  }
  void evaluations
  return result

  function nonlinearSensitivity(d: { gF: number[]; J: number[][] }, mu: number[]): NonlinearSensitivity {
    const unscale = valueRow ? 1 : sign * fScale
    const reducedGradient = d.gF.map((g, j) => (g + mu.reduce((sum, u, i) => sum + u * d.J[i][j], 0)) / unscale)
    // d(objective)/d(right-hand side) of each original row, Excel's sign convention.
    const lagrangeMultiplier = problem.rows.map((kind, i) => {
      const perRhs = mu[i] * rowScale[i]
      return (kind === 'ge' ? perRhs : -perRhs) / unscale
    })
    return { kind: 'nonlinear', reducedGradient, lagrangeMultiplier }
  }
}

function identity(n: number): number[][] {
  return Array.from({ length: n }, (_, i) => Array.from({ length: n }, (_, j) => (i === j ? 1 : 0)))
}

const dot = (a: number[], b: number[]) => a.reduce((sum, v, i) => sum + v * b[i], 0)

/** Inverse-Hessian BFGS update. */
function bfgs(H: number[][], s: number[], y: number[], sy: number): number[][] {
  const n = s.length
  const Hy = H.map((row) => dot(row, y))
  const yHy = dot(y, Hy)
  const out = H.map((row) => row.slice())
  for (let i = 0; i < n; i++) {
    for (let j = 0; j < n; j++) {
      out[i][j] += ((sy + yHy) * s[i] * s[j]) / (sy * sy) - (Hy[i] * s[j] + s[i] * Hy[j]) / sy
    }
  }
  return out
}

// ------------------------------------------------------------- multistart

/** GRG from several random starting points within the bounds; the best feasible result wins. */
export async function solveMultistart(problem: Problem, options: SolverOptions, control: Control): Promise<SolveResult> {
  if (problem.lower.some((v) => !Number.isFinite(v)) || problem.upper.some((v) => !Number.isFinite(v))) {
    if (options.requireBounds) return { status: SolverStatus.BoundsRequired, x: problem.start.slice(), objective: null, iterations: 0, subproblems: 0, feasible: false }
  }
  const random = createRandom(options.seed || undefined)
  const sample = () => problem.start.map((v, j) => {
    const lo = Number.isFinite(problem.lower[j]) ? problem.lower[j] : v - 10 * Math.max(1, Math.abs(v))
    const hi = Number.isFinite(problem.upper[j]) ? problem.upper[j] : v + 10 * Math.max(1, Math.abs(v))
    return lo + (hi - lo) * random()
  })
  const better = (a: SolveResult, b: SolveResult | null) => {
    if (!b) return true
    if (a.feasible !== b.feasible) return a.feasible
    if (a.objective === null) return false
    if (b.objective === null) return true
    if (problem.sense === 'max') return a.objective > b.objective
    if (problem.sense === 'min') return a.objective < b.objective
    return Math.abs(a.objective - problem.target) < Math.abs(b.objective - problem.target)
  }
  let best: SolveResult | null = null
  let iterations = 0
  let sinceImprovement = 0
  const runs = Math.max(2, Math.min(options.population, 200))
  for (let run = 0; run < runs; run++) {
    const result = await solveNonlinear(problem, options, control, { start: run === 0 ? problem.start : sample() })
    iterations += result.iterations
    if ([SolverStatus.Stopped, SolverStatus.TimeLimit, SolverStatus.IterationLimit].includes(result.status)) {
      return { ...(best && best.feasible ? best : result), status: result.status, iterations, subproblems: run + 1 }
    }
    if (better(result, best)) {
      const improved = !best || !best.feasible || Math.abs((result.objective ?? 0) - (best.objective ?? 0)) > options.convergence * Math.max(1, Math.abs(best.objective ?? 0))
      best = result
      sinceImprovement = improved ? 0 : sinceImprovement + 1
    } else sinceImprovement++
    // Stop once several starts in a row have found nothing better.
    if (sinceImprovement >= 10) break
    control.progress?.({ iteration: iterations, objective: best?.objective ?? null, subproblems: run + 1, feasible: !!best?.feasible })
  }
  return { ...best!, iterations }
}

// --------------------------------------------------------- branch and bound

/**
 * Integer constraints over any relaxation solver: depth first, branching on the most fractional
 * variable, pruning nodes that cannot beat the incumbent by more than the integer optimality.
 */
export async function branchAndBound(
  problem: Problem,
  options: SolverOptions,
  control: Control,
  relax: (lower: number[], upper: number[], start: number[]) => Promise<SolveResult>,
): Promise<SolveResult> {
  const tolerance = options.integerOptimality / 100
  const better = (a: number, b: number) => (problem.sense === 'max' ? a > b : a < b)
  let incumbent: SolveResult | null = null
  let nodes = 0
  let iterations = 0
  let feasibleFound = 0
  let prunedByTolerance = false
  const stack: Array<{ lower: number[]; upper: number[]; start: number[] }> = [{ lower: problem.lower.slice(), upper: problem.upper.slice(), start: problem.start.slice() }]
  const finish = (status: SolverStatus): SolveResult => incumbent
    ? { ...incumbent, status, iterations, subproblems: nodes }
    : { status: status === SolverStatus.Optimal ? SolverStatus.Infeasible : status, x: problem.start.slice(), objective: null, iterations, subproblems: nodes, feasible: false }
  while (stack.length) {
    if (control.stopped()) return finish(SolverStatus.Stopped)
    if (options.maxSubproblems && nodes >= options.maxSubproblems) return finish(SolverStatus.SubproblemLimit)
    const node = stack.pop()!
    nodes++
    const result = await relax(node.lower, node.upper, node.start)
    iterations += result.iterations
    if (result.status === SolverStatus.Stopped || result.status === SolverStatus.TimeLimit) return finish(result.status)
    if (result.status === SolverStatus.Unbounded) return finish(SolverStatus.Unbounded)
    if (!result.feasible || result.objective === null) continue
    if (incumbent && incumbent.objective !== null && problem.sense !== 'value') {
      const gapRoom = tolerance * Math.max(1, Math.abs(incumbent.objective))
      const bound = result.objective
      if (!better(bound, incumbent.objective)) continue
      if (problem.sense === 'max' ? bound <= incumbent.objective + gapRoom : bound >= incumbent.objective - gapRoom) {
        prunedByTolerance = true
        continue
      }
    }
    // Most fractional variable.
    let branch = -1
    let worst = 1e-6
    result.x.forEach((v, j) => {
      if (!problem.integer[j]) return
      const fraction = Math.abs(v - Math.round(v))
      if (fraction > worst) {
        worst = fraction
        branch = j
      }
    })
    if (branch < 0) {
      const x = result.x.map((v, j) => (problem.integer[j] ? Math.round(v) : v))
      if (!incumbent || incumbent.objective === null || better(result.objective, incumbent.objective) || problem.sense === 'value') {
        incumbent = { ...result, x }
      }
      feasibleFound++
      control.progress?.({ iteration: iterations, objective: incumbent.objective, subproblems: nodes, feasible: true })
      if (options.maxFeasible && feasibleFound >= options.maxFeasible) return finish(SolverStatus.FeasibleLimit)
      if (problem.sense === 'value') return finish(SolverStatus.Optimal)
      continue
    }
    const v = result.x[branch]
    const down = { lower: node.lower.slice(), upper: node.upper.slice(), start: result.x.slice() }
    down.upper[branch] = Math.floor(v)
    const up = { lower: node.lower.slice(), upper: node.upper.slice(), start: result.x.slice() }
    up.lower[branch] = Math.ceil(v)
    // Explore the nearer side first.
    if (v - Math.floor(v) < 0.5) stack.push(up, down)
    else stack.push(down, up)
  }
  return finish(prunedByTolerance && tolerance > 0 ? SolverStatus.IntegerWithinTolerance : SolverStatus.Optimal)
}

export { groupsHold, integral }
