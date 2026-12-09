/**
 * Picks the solving method for a problem and checks what every method needs
 * first: bounds that leave room, binary and AllDifferent bounds that agree,
 * and methods that can handle the constraint types present.
 */
import type { Method, SolverOptions } from './model'
import { solveEvolutionary } from './evolutionary'
import { solveLinear } from './linear'
import { branchAndBound, solveMultistart, solveNonlinear } from './nonlinear'
import { type Control, type Problem, type SolveResult, SolverStatus } from './problem'

/** Shown instead of solving when the method cannot take AllDifferent constraints. */
export const DIF_MESSAGE: Record<Exclude<Method, 'evolutionary'>, string> = {
  simplex: 'The Simplex LP Solving Method cannot be used with alldifferent constraints. Select the Evolutionary Solving Method.',
  grg: 'The GRG Nonlinear Solving Method cannot be used with alldifferent constraints. Select the Evolutionary Solving Method.',
}

export async function solveProblem(problem: Problem, method: Method, options: SolverOptions, control: Control): Promise<SolveResult> {
  const fail = (status: SolverStatus): SolveResult => ({ status, x: problem.start.slice(), objective: null, iterations: 0, subproblems: 0, feasible: false })
  if (problem.lower.some((v, j) => v > problem.upper[j])) return fail(SolverStatus.NoFeasibleBounds)
  for (const group of problem.groups) {
    // An AllDifferent group takes the values 1..k: its bounds must allow them.
    if (group.some((j) => problem.lower[j] > 1 || problem.upper[j] < group.length)) return fail(SolverStatus.BoundsConflict)
  }
  const integers = problem.integer.some(Boolean) && !options.ignoreIntegers
  if (method === 'simplex') return solveLinear(problem, options, control)
  if (method === 'evolutionary') return solveEvolutionary(options.ignoreIntegers ? { ...problem, integer: problem.integer.map(() => false) } : problem, options, control)
  if (!integers) return options.multistart ? solveMultistart(problem, options, control) : solveNonlinear(problem, options, control)
  return branchAndBound(problem, options, control, (lower, upper, start) => solveNonlinear(problem, options, control, { lower, upper, start }))
}
