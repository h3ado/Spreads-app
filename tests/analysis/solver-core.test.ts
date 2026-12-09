/**
 * The Solver's methods on problems written as plain functions (no workbook):
 * Simplex LP through HiGHS with its sensitivity values, integer and binary
 * models, infeasible and unbounded models, GRG Nonlinear on Rosenbrock and a
 * constrained minimum-variance portfolio, multistart, branch and bound, and the
 * Evolutionary method on AllDifferent and non-smooth models.
 */
import { describe, expect, it } from 'vitest'
import { defaultOptions, type Method, type SolverOptions } from '../../src/analysis/solver/model'
import { type Evaluation, type Problem, type RowKind, SolverStatus } from '../../src/analysis/solver/problem'
import { solveProblem } from '../../src/analysis/solver/solve'

interface Spec {
  n: number
  start?: number[]
  lower?: number[]
  upper?: number[]
  integer?: boolean[]
  groups?: number[][]
  sense?: 'max' | 'min' | 'value'
  target?: number
  objective: (x: number[]) => number
  rows?: Array<{ kind: RowKind; f: (x: number[]) => number }>
}

function problem(spec: Spec): Problem & { calls: number; batches: number } {
  const rows = spec.rows ?? []
  const p = {
    n: spec.n,
    start: spec.start ?? new Array<number>(spec.n).fill(0),
    lower: spec.lower ?? new Array<number>(spec.n).fill(0),
    upper: spec.upper ?? new Array<number>(spec.n).fill(Infinity),
    integer: spec.integer ?? new Array<boolean>(spec.n).fill(false),
    groups: spec.groups ?? [],
    sense: spec.sense ?? 'max',
    target: spec.target ?? 0,
    rows: rows.map((row) => row.kind),
    calls: 0,
    batches: 0,
    async evaluate(points: number[][]): Promise<Array<Evaluation | null>> {
      p.batches++
      p.calls += points.length
      return points.map((x) => {
        const objective = spec.objective(x)
        return Number.isFinite(objective) ? { objective, rows: rows.map((row) => row.f(x)) } : null
      })
    },
  }
  return p
}

const run = (p: Problem, method: Method, options: Partial<SolverOptions> = {}) => solveProblem(p, method, { ...defaultOptions(), ...options }, { stopped: () => false })

/** Excel's Solver sample "product mix", linear version: TV sets, stereos, speakers from shared parts. */
const productMix = () => {
  const usage = [[1, 1, 0], [1, 0, 0], [2, 2, 1], [1, 1, 0], [2, 1, 1]]
  const stock = [450, 250, 800, 450, 600]
  const profit = [75, 50, 35]
  return problem({
    n: 3,
    objective: (x) => profit.reduce((s, c, j) => s + c * x[j], 0),
    rows: usage.map((row, i) => ({ kind: 'le' as const, f: (x: number[]) => row.reduce((s, a, j) => s + a * x[j], 0) - stock[i] })),
  })
}

describe('Simplex LP', () => {
  it('solves the product-mix model and reports Excel\'s sensitivity values', async () => {
    const p = productMix()
    const result = await run(p, 'simplex')
    expect(result.status).toBe(SolverStatus.Optimal)
    expect(result.objective).toBeCloseTo(25000, 6)
    expect(result.x.map((v) => Math.round(v * 1e6) / 1e6)).toEqual([200, 200, 0])
    // The model was read with one batch of n + 2 probes.
    expect(p.batches).toBe(1)
    const s = result.sensitivity
    expect(s?.kind).toBe('linear')
    if (s?.kind !== 'linear') return
    expect(s.reducedCost.map((v) => +v.toFixed(9))).toEqual([0, 0, -2.5])
    expect(s.objectiveCoefficient).toEqual([75, 50, 35])
    expect(s.costIncrease.map((v) => +v.toFixed(9))).toEqual([25, 25, 2.5])
    expect(s.costDecrease.map((v) => (Number.isFinite(v) ? +v.toFixed(9) : v))).toEqual([5, 12.5, Infinity])
    expect(s.shadowPrice.map((v) => +v.toFixed(9))).toEqual([0, 0, 12.5, 0, 25])
    expect(s.rhsIncrease.map((v) => (Number.isFinite(v) ? +v.toFixed(9) : v))).toEqual([Infinity, Infinity, 100, Infinity, 50])
    expect(s.rhsDecrease.map((v) => +v.toFixed(9))).toEqual([50, 50, 100, 50, 200])
  })

  it('shadow prices are d(objective)/d(right-hand side), checked by re-solving (minimisation)', async () => {
    // Diet: minimise 2x + 3y with x + y >= 4 and x + 3y >= 6. Optimum (3, 1), cost 9; duals 1.5 and 0.5.
    const diet = (r1: number, r2: number) => problem({
      n: 2, sense: 'min', objective: (x) => 2 * x[0] + 3 * x[1],
      rows: [{ kind: 'ge', f: (x) => x[0] + x[1] - r1 }, { kind: 'ge', f: (x) => x[0] + 3 * x[1] - r2 }],
    })
    const base = await run(diet(4, 6), 'simplex')
    expect(base.objective).toBeCloseTo(9, 9)
    const s = base.sensitivity!
    if (s.kind !== 'linear') throw new Error('expected linear sensitivity')
    expect(s.shadowPrice[0]).toBeCloseTo(1.5, 9)
    expect(s.shadowPrice[1]).toBeCloseTo(0.5, 9)
    expect((await run(diet(4.01, 6), 'simplex')).objective! - 9).toBeCloseTo(0.015, 9)
    expect((await run(diet(4, 6.01), 'simplex')).objective! - 9).toBeCloseTo(0.005, 9)
    // Allowable range for rhs 1: the basis holds while 2 <= r1 <= 6.
    expect(s.rhsIncrease[0]).toBeCloseTo(2, 9)
    expect(s.rhsDecrease[0]).toBeCloseTo(2, 9)
  })

  it('binary knapsack matches brute force', async () => {
    const values = [10, 13, 7, 8, 9, 4]
    const weights = [5, 6, 3, 4, 4, 2]
    const capacity = 12
    let best = 0
    for (let mask = 0; mask < 64; mask++) {
      let w = 0
      let v = 0
      for (let j = 0; j < 6; j++) if (mask & (1 << j)) { w += weights[j]; v += values[j] }
      if (w <= capacity) best = Math.max(best, v)
    }
    const p = problem({
      n: 6, upper: new Array(6).fill(1), integer: new Array(6).fill(true),
      objective: (x) => values.reduce((s, c, j) => s + c * x[j], 0),
      rows: [{ kind: 'le', f: (x) => weights.reduce((s, c, j) => s + c * x[j], 0) - capacity }],
    })
    const result = await run(p, 'simplex', { integerOptimality: 0 })
    expect(result.status).toBe(SolverStatus.Optimal)
    expect(result.objective).toBeCloseTo(best, 9)
    expect(result.x.every((v) => Math.abs(v - Math.round(v)) < 1e-9)).toBe(true)
    expect(result.sensitivity).toBeUndefined()
  })

  it('general integers: Excel\'s workshop example', async () => {
    const p = problem({
      n: 2, integer: [true, true], objective: (x) => 30 * x[0] + 50 * x[1],
      rows: [{ kind: 'le', f: (x) => x[0] + 2 * x[1] - 40 }, { kind: 'le', f: (x) => 2 * x[0] + x[1] - 50 }],
    })
    const result = await run(p, 'simplex', { integerOptimality: 0 })
    expect(result.objective).toBeCloseTo(1100, 9)
    expect(result.x.map(Math.round)).toEqual([20, 10])
  })

  it('reports infeasible and unbounded models with Excel\'s codes', async () => {
    const infeasible = problem({ n: 2, objective: (x) => x[0] + x[1], rows: [{ kind: 'le', f: (x) => x[0] + x[1] - 1 }, { kind: 'ge', f: (x) => x[0] + x[1] - 2 }] })
    expect((await run(infeasible, 'simplex')).status).toBe(SolverStatus.Infeasible)
    const unbounded = problem({ n: 2, objective: (x) => x[0] + x[1], rows: [{ kind: 'le', f: (x) => x[0] - x[1] - 1 }] })
    expect((await run(unbounded, 'simplex')).status).toBe(SolverStatus.Unbounded)
  })

  it('refuses a model that is not linear', async () => {
    const p = problem({ n: 2, start: [1, 2], objective: (x) => x[0] * x[1], rows: [{ kind: 'le', f: (x) => x[0] + x[1] - 4 }] })
    expect((await run(p, 'simplex')).status).toBe(SolverStatus.NotLinear)
    const constraintOnly = problem({ n: 2, start: [1, 2], objective: (x) => x[0] + x[1], rows: [{ kind: 'le', f: (x) => x[0] ** 2 + x[1] - 4 }] })
    expect((await run(constraintOnly, 'simplex')).status).toBe(SolverStatus.NotLinear)
  })

  it('"Value Of" finds a point where the objective equals the target', async () => {
    const p = problem({ n: 2, sense: 'value', target: 30, objective: (x) => 3 * x[0] + 2 * x[1], rows: [{ kind: 'le', f: (x) => x[0] - 4 }] })
    const result = await run(p, 'simplex')
    expect(result.status).toBe(SolverStatus.Optimal)
    expect(3 * result.x[0] + 2 * result.x[1]).toBeCloseTo(30, 9)
  })
})

describe('GRG Nonlinear', () => {
  it('minimises the Rosenbrock function from (-1.2, 1), in few round trips', async () => {
    const p = problem({
      n: 2, start: [-1.2, 1], lower: [-Infinity, -Infinity], sense: 'min',
      objective: ([x, y]) => (1 - x) ** 2 + 100 * (y - x * x) ** 2,
    })
    const result = await run(p, 'grg')
    expect(result.status).toBe(SolverStatus.Optimal)
    // Excel's GRG stops about this close in the curved valley too.
    expect(result.x[0]).toBeCloseTo(1, 4)
    expect(result.x[1]).toBeCloseTo(1, 4)
    expect(result.objective!).toBeLessThan(1e-9)
    // Two batches per iteration (gradient, line search), not one per evaluation.
    expect(p.batches).toBeLessThan(2 * result.iterations + 10)
    expect(p.calls / p.batches).toBeGreaterThan(3)
  })

  it('central derivatives work too', async () => {
    const p = problem({ n: 2, start: [-1.2, 1], lower: [-Infinity, -Infinity], sense: 'min', objective: ([x, y]) => (1 - x) ** 2 + 100 * (y - x * x) ** 2 })
    const result = await run(p, 'grg', { derivatives: 'central' })
    expect(result.x[0]).toBeCloseTo(1, 5)
  })

  it('handles inequality constraints and reports Lagrange multipliers', async () => {
    // min (x-2)^2 + (y-1)^2 with x^2 <= y and x + y <= 2: optimum (1, 1), both multipliers 2/3.
    const p = problem({
      n: 2, start: [0, 0], lower: [-Infinity, -Infinity], sense: 'min',
      objective: ([x, y]) => (x - 2) ** 2 + (y - 1) ** 2,
      rows: [{ kind: 'le', f: ([x, y]) => x * x - y }, { kind: 'le', f: ([x, y]) => x + y - 2 }],
    })
    const result = await run(p, 'grg')
    expect([SolverStatus.Optimal, SolverStatus.Converged]).toContain(result.status)
    expect(result.x[0]).toBeCloseTo(1, 5)
    expect(result.x[1]).toBeCloseTo(1, 5)
    const s = result.sensitivity
    if (s?.kind !== 'nonlinear') throw new Error('expected nonlinear sensitivity')
    // Excel's sign: relaxing a binding <= constraint lowers a minimum.
    expect(s.lagrangeMultiplier[0]).toBeCloseTo(-2 / 3, 3)
    expect(s.lagrangeMultiplier[1]).toBeCloseTo(-2 / 3, 3)
    expect(Math.abs(s.reducedGradient[0])).toBeLessThan(1e-3)
  })

  it('finds the minimum-variance portfolio for a target return (KKT solution from NumPy)', async () => {
    const S = [[0.04, 0.006, 0.0024], [0.006, 0.09, 0.0108], [0.0024, 0.0108, 0.0144]]
    const mu = [0.1, 0.15, 0.06]
    const variance = (w: number[]) => w.reduce((s, wi, i) => s + wi * w.reduce((t, wj, j) => t + S[i][j] * wj, 0), 0)
    const p = problem({
      n: 3, start: [1 / 3, 1 / 3, 1 / 3], sense: 'min', objective: variance,
      rows: [{ kind: 'eq', f: (w) => w[0] + w[1] + w[2] - 1 }, { kind: 'ge', f: (w) => mu[0] * w[0] + mu[1] * w[1] + mu[2] * w[2] - 0.09 }],
    })
    const result = await run(p, 'grg')
    expect([SolverStatus.Optimal, SolverStatus.Converged]).toContain(result.status)
    ;[0.34029850746268653, 0.18208955223880594, 0.4776119402985075].forEach((w, i) => expect(result.x[i]).toBeCloseTo(w, 4))
    // Within the constraint precision (1e-6) of the true optimum.
    expect(result.objective!).toBeCloseTo(0.01430328358208955, 6)
    const s = result.sensitivity
    if (s?.kind !== 'nonlinear') throw new Error('expected nonlinear sensitivity')
    // d(variance)/d(required return) and d(variance)/d(budget).
    expect(s.lagrangeMultiplier[1]).toBeCloseTo(0.30949254, 3)
    expect(s.lagrangeMultiplier[0]).toBeCloseTo(0.00075224, 3)
  })

  it('maximises with a bound active and reports it feasible', async () => {
    const p = problem({ n: 1, start: [0], upper: [3], objective: ([x]) => -((x - 5) ** 2) })
    const result = await run(p, 'grg')
    expect(result.x[0]).toBeCloseTo(3, 7)
    expect(result.feasible).toBe(true)
  })

  it('reports an infeasible model', async () => {
    const p = problem({ n: 1, start: [0], sense: 'min', objective: ([x]) => x * x, rows: [{ kind: 'ge', f: ([x]) => -(x * x) - 1 }] })
    expect((await run(p, 'grg')).status).toBe(SolverStatus.Infeasible)
  })

  it('reports error values', async () => {
    const p = problem({ n: 1, start: [0], sense: 'min', objective: ([x]) => (x === 0 ? Number.NaN : x) })
    expect((await run(p, 'grg')).status).toBe(SolverStatus.ErrorValue)
  })

  it('branch and bound for integer variables', async () => {
    const p = problem({
      n: 2, start: [0, 0], upper: [5, 5], integer: [true, true], sense: 'min',
      objective: ([x, y]) => (x - 2.6) ** 2 + (y - 1.3) ** 2 + 0.1 * x * y,
    })
    const result = await run(p, 'grg', { integerOptimality: 0 })
    // Brute force over the grid.
    let best = Infinity
    let at = [0, 0]
    for (let x = 0; x <= 5; x++) for (let y = 0; y <= 5; y++) {
      const v = (x - 2.6) ** 2 + (y - 1.3) ** 2 + 0.1 * x * y
      if (v < best) [best, at] = [v, [x, y]]
    }
    expect(result.x).toEqual(at)
    expect(result.objective).toBeCloseTo(best, 9)
    expect(result.subproblems).toBeGreaterThan(1)
  })

  it('multistart finds the global minimum of a function with several local ones', async () => {
    const f = ([x]: number[]) => Math.sin(3 * x) + 0.1 * x * x
    const p = problem({ n: 1, start: [2], lower: [-3], upper: [3], sense: 'min', objective: f })
    const local = await run(p, 'grg')
    let best = Infinity
    for (let x = -3; x <= 3; x += 1e-4) best = Math.min(best, f([x]))
    expect(local.objective!).toBeGreaterThan(best + 0.1)
    const global = await run(p, 'grg', { multistart: true, population: 30, seed: 11 })
    expect(global.objective!).toBeCloseTo(best, 6)
    // Multistart needs bounds on every variable.
    const unbounded = problem({ n: 1, start: [2], lower: [-Infinity], sense: 'min', objective: f })
    expect((await run(unbounded, 'grg', { multistart: true })).status).toBe(SolverStatus.BoundsRequired)
  })
})

describe('Evolutionary', () => {
  it('solves an assignment with an AllDifferent constraint', async () => {
    const cost = [[9, 2, 7, 8], [6, 4, 3, 7], [5, 8, 1, 8], [7, 6, 9, 4]]
    let best = Infinity
    const permute = (rest: number[], chosen: number[]) => {
      if (!rest.length) best = Math.min(best, chosen.reduce((s, c, i) => s + cost[i][c - 1], 0))
      rest.forEach((v, k) => permute(rest.filter((_, i) => i !== k), [...chosen, v]))
    }
    permute([1, 2, 3, 4], [])
    const p = problem({ n: 4, upper: [4, 4, 4, 4], groups: [[0, 1, 2, 3]], sense: 'min', objective: (x) => x.reduce((s, c, i) => s + cost[i][Math.round(c) - 1], 0) })
    const result = await run(p, 'evolutionary', { seed: 3, population: 40, maxTimeWithoutImprovement: 5 })
    expect(result.objective).toBe(best)
    expect([...result.x].sort()).toEqual([1, 2, 3, 4])
    expect(result.feasible).toBe(true)
  })

  it('minimises a non-smooth function with constraints, integers kept whole', async () => {
    const p = problem({
      n: 2, start: [0, 0], lower: [-10, -10], upper: [10, 10], integer: [false, true], sense: 'min',
      objective: ([x, y]) => Math.abs(x - 3.5) + Math.abs(y + 1.4),
      rows: [{ kind: 'ge', f: ([x]) => x - 1 }],
    })
    const result = await run(p, 'evolutionary', { seed: 7, population: 40, maxTimeWithoutImprovement: 5 })
    expect(result.x[0]).toBeCloseTo(3.5, 2)
    expect(result.x[1]).toBe(-1)
    expect(result.feasible).toBe(true)
  })

  it('requires bounds', async () => {
    const p = problem({ n: 1, lower: [-Infinity], sense: 'min', objective: ([x]) => x * x })
    expect((await run(p, 'evolutionary')).status).toBe(SolverStatus.BoundsRequired)
  })

  it('checks AllDifferent bounds', async () => {
    const p = problem({ n: 3, upper: [2, 3, 3], groups: [[0, 1, 2]], sense: 'min', objective: (x) => x[0] })
    expect((await run(p, 'evolutionary')).status).toBe(SolverStatus.BoundsConflict)
  })
})
