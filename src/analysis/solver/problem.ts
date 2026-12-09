/**
 * The optimisation problem as the solving methods see it: numbered variables
 * with bounds and integer marks, general constraint rows, and a function that
 * evaluates many trial points in one go (in the app, one round trip to the
 * formula worker). Plus Excel's result codes and messages.
 */

export type RowKind = 'le' | 'ge' | 'eq'

export interface Evaluation {
  objective: number
  /** `lhs - rhs` for each row. */
  rows: number[]
}

export interface Problem {
  n: number
  /** Where the variables start (their current values). */
  start: number[]
  lower: number[]
  upper: number[]
  /** int and bin constraints. */
  integer: boolean[]
  /** AllDifferent groups: variable indexes whose values must be a permutation of 1..k. */
  groups: number[][]
  sense: 'max' | 'min' | 'value'
  /** For 'value'. */
  target: number
  /** General constraints: `rows[i]` is how row i's value (lhs - rhs) must compare with 0. */
  rows: RowKind[]
  /** Typical size of each row's sides, for scaling; 1 when unknown. */
  rowScale?: number[]
  /** Evaluates points; `null` for a point where the objective or a constraint is an error or not a number. */
  evaluate(points: number[][]): Promise<Array<Evaluation | null>>
}

/** Excel's Solver result codes (the values SolverSolve returns in VBA). */
export enum SolverStatus {
  Optimal = 0,
  Converged = 1,
  NoImprovement = 2,
  IterationLimit = 3,
  Unbounded = 4,
  Infeasible = 5,
  Stopped = 6,
  NotLinear = 7,
  TooLarge = 8,
  ErrorValue = 9,
  TimeLimit = 10,
  ModelError = 13,
  IntegerWithinTolerance = 14,
  FeasibleLimit = 15,
  SubproblemLimit = 16,
  ConvergedInProbability = 17,
  BoundsRequired = 18,
  BoundsConflict = 19,
  NoFeasibleBounds = 20,
}

export const STATUS_MESSAGES: Record<SolverStatus, string> = {
  [SolverStatus.Optimal]: 'Solver found a solution.  All Constraints and optimality conditions are satisfied.',
  [SolverStatus.Converged]: 'Solver has converged to the current solution.  All Constraints are satisfied.',
  [SolverStatus.NoImprovement]: 'Solver cannot improve the current solution.  All Constraints are satisfied.',
  [SolverStatus.IterationLimit]: 'Stop chosen when the maximum iteration limit was reached.',
  [SolverStatus.Unbounded]: 'The Objective Cell values do not converge.',
  [SolverStatus.Infeasible]: 'Solver could not find a feasible solution.',
  [SolverStatus.Stopped]: 'Solver stopped at user\'s request.',
  [SolverStatus.NotLinear]: 'The linearity conditions required by this LP Solver are not satisfied.',
  [SolverStatus.TooLarge]: 'The problem is too large for Solver to handle.',
  [SolverStatus.ErrorValue]: 'Solver encountered an error value in the Objective Cell or a Constraint cell.',
  [SolverStatus.TimeLimit]: 'Stop chosen when the maximum time limit was reached.',
  [SolverStatus.ModelError]: 'Error in model. Please verify that all cells and constraints are valid.',
  [SolverStatus.IntegerWithinTolerance]: 'Solver found an integer solution within tolerance.  All Constraints are satisfied.',
  [SolverStatus.FeasibleLimit]: 'Stop chosen when the maximum number of feasible [integer] solutions was reached.',
  [SolverStatus.SubproblemLimit]: 'Stop chosen when the maximum number of feasible [integer] subproblems was reached.',
  [SolverStatus.ConvergedInProbability]: 'Solver converged in probability to a global solution.',
  [SolverStatus.BoundsRequired]: 'All Variable Cells must have both upper and lower bounds.',
  [SolverStatus.BoundsConflict]: 'Variable bounds conflict in binary or alldifferent constraint.',
  [SolverStatus.NoFeasibleBounds]: 'Lower and upper bounds on variables allow no feasible solution.',
}

/** The second line of Excel's result dialog, when it has one. */
export function statusDetail(status: SolverStatus, method: 'grg' | 'simplex' | 'evolutionary'): string {
  switch (status) {
    case SolverStatus.Optimal:
      return method === 'simplex'
        ? 'When Simplex LP is used, this means Solver has found a global optimal solution.'
        : method === 'grg' ? 'When the GRG engine is used, Solver has found at least a local optimal solution.' : ''
    case SolverStatus.Converged:
      return 'Solver has performed 5 iterations for which the objective did not move significantly. Try a smaller convergence setting, or a different starting point.'
    case SolverStatus.Unbounded: return 'Solver can make the Objective Cell as large (or small) as desired.'
    case SolverStatus.Infeasible: return 'Solver cannot find a point for which all Constraints are satisfied.'
    case SolverStatus.NotLinear: return 'Select GRG Nonlinear as the Solving Method, or check that the formulas in the model are linear.'
    case SolverStatus.NoImprovement: return method === 'evolutionary' ? 'Solver found no better solution in the time allowed without improvement.' : ''
    default: return ''
  }
}

/** Statuses after which the solution satisfies the constraints and reports make sense. */
export const isSuccess = (status: SolverStatus): boolean =>
  [SolverStatus.Optimal, SolverStatus.Converged, SolverStatus.NoImprovement, SolverStatus.IntegerWithinTolerance, SolverStatus.ConvergedInProbability].includes(status)

export interface Progress {
  iteration: number
  objective: number | null
  /** Subproblems (branch and bound) or generations. */
  subproblems: number
  feasible: boolean
}

/** What a running solve consults: whether to stop, where to report progress. */
export interface Control {
  stopped(): boolean
  progress?(progress: Progress): void
  /** Milliseconds clock; injectable for tests. */
  now?(): number
}

/** Sensitivity of a linear program at its optimum (Excel's Sensitivity Report, Simplex LP). */
export interface LinearSensitivity {
  kind: 'linear'
  reducedCost: number[]
  objectiveCoefficient: number[]
  /** Infinity where Excel prints 1E+30. */
  costIncrease: number[]
  costDecrease: number[]
  shadowPrice: number[]
  rhsIncrease: number[]
  rhsDecrease: number[]
}

/** Sensitivity at a local optimum of a nonlinear model (Excel's GRG Sensitivity Report). */
export interface NonlinearSensitivity {
  kind: 'nonlinear'
  reducedGradient: number[]
  lagrangeMultiplier: number[]
}

export interface SolveResult {
  status: SolverStatus
  x: number[]
  /** The objective at `x` (null when it is an error). */
  objective: number | null
  iterations: number
  subproblems: number
  feasible: boolean
  sensitivity?: LinearSensitivity | NonlinearSensitivity
  /** The linear model, when one was extracted (Simplex LP): for the Limits report. */
  linear?: LinearModel
}

/** objective = c.x + c0; row i = A[i].x + b[i]. */
export interface LinearModel {
  c: number[]
  c0: number
  A: number[][]
  b: number[]
}

/** Largest violation of the general constraints and the bounds at `x`, each relative to the row scale. */
export function violation(problem: Problem, x: number[], rows: number[]): number {
  let worst = 0
  rows.forEach((value, i) => {
    const scaled = value / (problem.rowScale?.[i] ?? 1)
    const kind = problem.rows[i]
    const v = kind === 'le' ? Math.max(0, scaled) : kind === 'ge' ? Math.max(0, -scaled) : Math.abs(scaled)
    worst = Math.max(worst, v)
  })
  x.forEach((value, j) => {
    worst = Math.max(worst, problem.lower[j] - value, value - problem.upper[j])
  })
  return worst
}

/** Whether `x` takes whole values where it must, within `tolerance`. */
export function integral(problem: Problem, x: number[], tolerance = 1e-6): boolean {
  return x.every((value, j) => !problem.integer[j] || Math.abs(value - Math.round(value)) <= tolerance)
}

/** Whether the AllDifferent groups hold. */
export function groupsHold(problem: Problem, x: number[]): boolean {
  return problem.groups.every((group) => {
    const values = group.map((j) => Math.round(x[j]))
    return new Set(values).size === group.length && values.every((v) => v >= 1 && v <= group.length)
  })
}

export class StoppedError extends Error {}
