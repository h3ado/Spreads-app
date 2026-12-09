/**
 * Simplex LP: reads the linear model off the spreadsheet by probing it (the
 * objective and every constraint at a base point and one unit along each
 * variable), checks that the formulas really are linear at a further point, and
 * solves the result with HiGHS, which also handles int and bin constraints by
 * branch and bound. For a pure LP the duals and HiGHS's ranging give Excel's
 * Sensitivity Report.
 */
import type { Highs } from 'highs'
import { loadHighs } from './highs'
import {
  type Control, type LinearModel, type LinearSensitivity, type Problem, type SolveResult, SolverStatus,
} from './problem'
import type { SolverOptions } from './model'

/** A deterministic spread of offsets for the linearity check point. */
const CHECK_OFFSETS = [0.731, 1.413, 0.377, 2.119, 0.953, 1.687, 0.211, 1.249]

export type Extracted = { model: LinearModel } | { status: SolverStatus.NotLinear | SolverStatus.ErrorValue }

/** Probes `problem` for its linear coefficients. `n + 2` evaluations, in one batch. */
export async function extractLinear(problem: Problem): Promise<Extracted> {
  const n = problem.n
  const x0 = problem.start.map((v) => (Number.isFinite(v) ? v : 0))
  const points: number[][] = [x0]
  for (let j = 0; j < n; j++) points.push(x0.map((v, k) => (k === j ? v + 1 : v)))
  const check = x0.map((v, j) => v + CHECK_OFFSETS[j % CHECK_OFFSETS.length] * Math.max(1, Math.abs(v)) * (j % 2 ? -1 : 1))
  points.push(check)
  const values = await problem.evaluate(points)
  if (values.some((value) => value === null)) return { status: SolverStatus.ErrorValue }
  const [base, ...rest] = values as NonNullable<(typeof values)[number]>[]
  const probes = rest.slice(0, n)
  const checked = rest[n]
  const c = probes.map((p) => p.objective - base.objective)
  const A = problem.rows.map((_, i) => probes.map((p) => p.rows[i] - base.rows[i]))
  const c0 = base.objective - dot(c, x0)
  const b = A.map((row, i) => base.rows[i] - dot(row, x0))
  const linearAt = (coefficients: number[], constant: number, actual: number) => {
    const predicted = dot(coefficients, check) + constant
    const size = Math.max(1, Math.abs(actual), Math.abs(predicted), ...coefficients.map((a, j) => Math.abs(a * check[j])))
    return Math.abs(predicted - actual) <= 1e-8 * size
  }
  if (!linearAt(c, c0, checked.objective)) return { status: SolverStatus.NotLinear }
  for (let i = 0; i < A.length; i++) if (!linearAt(A[i], b[i], checked.rows[i])) return { status: SolverStatus.NotLinear }
  return { model: { c, c0, A, b } }
}

const dot = (a: number[], b: number[]) => a.reduce((sum, v, i) => sum + v * b[i], 0)

/** Excel prints this for "no limit" in reports. */
export const EXCEL_INFINITY = 1e30

export async function solveLinear(problem: Problem, options: SolverOptions, control: Control, highsInstance?: Highs): Promise<SolveResult> {
  const fail = (status: SolverStatus): SolveResult => ({ status, x: problem.start.slice(), objective: null, iterations: 0, subproblems: 0, feasible: false })
  const extracted = await extractLinear(problem)
  if (!('model' in extracted)) return fail(extracted.status)
  if (control.stopped()) return fail(SolverStatus.Stopped)
  const linear = extracted.model
  const highs = highsInstance ?? await loadHighs()
  const inf = highs.infinity
  const n = problem.n
  const integer = problem.integer.some(Boolean) && !options.ignoreIntegers
  const rows = problem.rows.map((kind, i) => ({ kind, a: linear.A[i], rhs: -linear.b[i] }))
  if (problem.sense === 'value') rows.push({ kind: 'eq', a: linear.c, rhs: problem.target - linear.c0 })
  const starts = [0]
  const indices: number[] = []
  const coefficients: number[] = []
  for (const row of rows) {
    row.a.forEach((value, j) => {
      if (value !== 0) {
        indices.push(j)
        coefficients.push(value)
      }
    })
    starts.push(indices.length)
  }
  const bound = (value: number) => (value === Infinity ? inf : value === -Infinity ? -inf : value)
  const C = highs.constants
  const model = highs.createModel({
    numCols: n,
    numRows: rows.length,
    sense: problem.sense === 'min' ? C.objectiveSense.minimize : C.objectiveSense.maximize,
    offset: problem.sense === 'value' ? 0 : linear.c0,
    colCost: problem.sense === 'value' ? new Array<number>(n).fill(0) : linear.c,
    colLower: problem.lower.map(bound),
    colUpper: problem.upper.map(bound),
    rowLower: rows.map((row) => (row.kind === 'le' ? -inf : row.rhs)),
    rowUpper: rows.map((row) => (row.kind === 'ge' ? inf : row.rhs)),
    matrix: { format: 'csr', numRows: rows.length, numCols: n, starts, indices, values: coefficients },
    ...(integer ? { integrality: problem.integer.map((flag) => (flag ? C.variableType.integer : C.variableType.continuous)) } : {}),
  })
  try {
    model.options.set({
      output_flag: false,
      ...(options.maxTime ? { time_limit: options.maxTime } : {}),
      ...(options.iterations ? { simplex_iteration_limit: options.iterations } : {}),
      ...(integer ? { mip_rel_gap: options.integerOptimality / 100 } : {}),
      ...(integer && options.maxSubproblems ? { mip_max_nodes: options.maxSubproblems } : {}),
      ...(integer && options.maxFeasible ? { mip_max_improving_sols: options.maxFeasible } : {}),
      primal_feasibility_tolerance: Math.min(1e-7, options.precision),
    })
    model.run()
    let code = model.getModelStatus()
    const S = C.modelStatus
    if (code === S.unboundedOrInfeasible) {
      // Tell the two apart: is there any feasible point at all?
      model.changeColsCost({ kind: 'range', from: 0, to: n - 1 }, new Array<number>(n).fill(0))
      model.run()
      code = model.getModelStatus() === S.optimal ? S.unbounded : S.infeasible
    }
    const iterations = Number(model.info.get('simplex_iteration_count') ?? 0)
    const nodes = integer ? Number(model.info.get('mip_node_count') ?? 0) : 0
    const status = (() => {
      switch (code) {
        case S.optimal: {
          const gap = integer ? Number(model.info.get('mip_gap') ?? 0) : 0
          return integer && gap > 1e-9 ? SolverStatus.IntegerWithinTolerance : SolverStatus.Optimal
        }
        case S.infeasible: return SolverStatus.Infeasible
        case S.unbounded: return SolverStatus.Unbounded
        case S.timeLimit: return SolverStatus.TimeLimit
        case S.iterationLimit: return SolverStatus.IterationLimit
        case S.interrupted: return SolverStatus.Stopped
        default: return code === 16 ? SolverStatus.FeasibleLimit : SolverStatus.ModelError
      }
    })()
    const hasPoint = status === SolverStatus.Optimal || status === SolverStatus.IntegerWithinTolerance
      || ((status === SolverStatus.TimeLimit || status === SolverStatus.IterationLimit || status === SolverStatus.FeasibleLimit) && Number(model.info.get('primal_solution_status') ?? 0) === 2)
    const solution = hasPoint ? model.getSolution() : null
    const x = solution ? Array.from(solution.colValue) : problem.start.slice()
    const result: SolveResult = {
      status,
      x,
      objective: hasPoint ? dot(linear.c, x) + linear.c0 : null,
      iterations,
      subproblems: nodes,
      feasible: hasPoint,
      linear,
    }
    if (solution && status === SolverStatus.Optimal && !integer) result.sensitivity = sensitivity(model, problem, linear, Array.from(solution.rowValue))
    return result
  } finally {
    model.dispose()
  }
}

type HighsModel = ReturnType<Highs['createModel']>

/** Excel's Sensitivity Report columns, from HiGHS's duals and ranging. */
function sensitivity(model: HighsModel, problem: Problem, linear: LinearModel, activity: number[]): LinearSensitivity {
  const solution = model.getSolution()
  const basis = model.getBasis()
  let ranging: ReturnType<HighsModel['getRanging']> | null = null
  try {
    ranging = model.getRanging()
  } catch {
    // Ranging needs a simplex basis; without one the allowable ranges stay unknown.
  }
  const toExcel = (value: number) => (Number.isFinite(value) ? value : Infinity)
  const n = problem.n
  const BASIC = 1
  const costIncrease: number[] = []
  const costDecrease: number[] = []
  for (let j = 0; j < n; j++) {
    const c = problem.sense === 'value' ? 0 : linear.c[j]
    costIncrease.push(ranging ? toExcel(ranging.colCostUp.value[j] - c) : NaN)
    costDecrease.push(ranging ? toExcel(c - ranging.colCostDown.value[j]) : NaN)
  }
  const rhsIncrease: number[] = []
  const rhsDecrease: number[] = []
  const rows = problem.rows.length
  for (let i = 0; i < rows; i++) {
    const kind = problem.rows[i]
    const bound = -linear.b[i]
    if (basis.rowStatus[i] === BASIC) {
      // Not binding: the right-hand side can move freely on the slack side, and as far as the slack on the other.
      const slack = Math.abs(activity[i] - bound)
      if (kind === 'le') {
        rhsIncrease.push(Infinity)
        rhsDecrease.push(slack)
      } else if (kind === 'ge') {
        rhsIncrease.push(slack)
        rhsDecrease.push(Infinity)
      } else {
        rhsIncrease.push(Infinity)
        rhsDecrease.push(Infinity)
      }
    } else {
      rhsIncrease.push(ranging ? toExcel(ranging.rowBoundUp.value[i] - bound) : NaN)
      rhsDecrease.push(ranging ? toExcel(bound - ranging.rowBoundDown.value[i]) : NaN)
    }
  }
  return {
    kind: 'linear',
    reducedCost: Array.from(solution.colDual).map((v) => (Object.is(v, -0) ? 0 : v)),
    objectiveCoefficient: problem.sense === 'value' ? new Array<number>(n).fill(0) : linear.c.slice(),
    costIncrease,
    costDecrease,
    shadowPrice: Array.from(solution.rowDual).slice(0, rows).map((v) => (Object.is(v, -0) ? 0 : v)),
    rhsIncrease,
    rhsDecrease,
  }
}
