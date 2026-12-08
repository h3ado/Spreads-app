/**
 * Goal Seek: find the value of one cell that makes a formula cell equal a
 * target. The search itself is in rootfinder.ts; this file states the problem
 * in terms of cells and reports the outcome the way Excel does.
 */
import type { Evaluator } from './evaluator'
import type { CellRef, CellValue } from './refs'
import { findRoot, type SolvePoint } from './rootfinder'

/** Excel's Goal Seek stops when the result is within this of the target ("Maximum Change"). */
export const EXCEL_MAX_CHANGE = 0.001
/** Excel's iteration limit. Reported for comparison; this solver counts evaluations instead. */
export const EXCEL_MAX_ITERATIONS = 100
/** The solver aims much closer than Excel does: this, relative to the size of the target. */
const RELATIVE_TOLERANCE = 1e-9

export interface GoalSeekRequest {
  setCell: CellRef
  toValue: number
  changingCell: CellRef
  /** The changing cell's present value; the search starts here. */
  startValue: number
}

export interface GoalSeekStep {
  iteration: number
  /** The value just tried in the changing cell, and what the set cell came to. */
  value: number
  result: number | null
  /** The closest so far. */
  bestValue: number | null
  bestResult: number | null
}

export interface GoalSeekResult {
  /** True when the set cell is within Excel's tolerance of the target. */
  found: boolean
  /** True when it also met this solver's tighter tolerance. */
  precise: boolean
  /** Value for the changing cell: the solution, or the closest value found. */
  value: number
  /** The set cell's value with that input; null if the formula never produced a number. */
  result: number | null
  target: number
  iterations: number
}

export interface GoalSeekOptions {
  /** Called after each trial. It may wait (pause, single-step) or throw (cancel). */
  onStep?: (step: GoalSeekStep) => Promise<void> | void
  maxEvaluations?: number
}

const asNumber = (value: CellValue): number | null => (typeof value === 'number' && Number.isFinite(value) ? value : null)

export async function goalSeek(evaluator: Evaluator, request: GoalSeekRequest, options: GoalSeekOptions = {}): Promise<GoalSeekResult> {
  const { setCell, toValue, changingCell, startValue } = request
  const tolerance = RELATIVE_TOLERANCE * Math.max(1, Math.abs(toValue))
  const input = [changingCell]
  const target = [setCell]

  const outcome = await findRoot(
    async (x) => {
      const { values, cancelled } = await evaluator.evaluateBatch(input, [[x]], target)
      if (cancelled || !values.length) throw new Error('The calculation was stopped.')
      // Errors and text are "no value here": the search steers around them.
      const value = asNumber(values[0][0])
      return value === null ? null : value - toValue
    },
    {
      start: startValue,
      tolerance,
      maxEvaluations: options.maxEvaluations,
      onEvaluation: options.onStep && ((point: SolvePoint) => options.onStep!({
        iteration: point.evaluations,
        value: point.x,
        result: point.residual === null ? null : point.residual + toValue,
        bestValue: point.best ? point.best.x : null,
        bestResult: point.best ? point.best.residual + toValue : null,
      })),
    },
  )

  const miss = outcome.residual === null ? Infinity : Math.abs(outcome.residual)
  return {
    found: miss <= Math.max(tolerance, EXCEL_MAX_CHANGE),
    precise: outcome.solved,
    value: outcome.x,
    result: outcome.residual === null ? null : outcome.residual + toValue,
    target: toValue,
    iterations: outcome.evaluations,
  }
}

export interface GoalSeekInputs {
  /** What the set cell holds. */
  setCellHasFormula: boolean
  changingCellHasFormula: boolean
  changingCellValue: CellValue
  /** Whether the set cell's formula is downstream of the changing cell. */
  depends: boolean
  setCellName: string
  changingCellName: string
}

/** The message to show instead of starting, or null when the request makes sense. Wording follows Excel where it has one. */
export function goalSeekProblem(inputs: GoalSeekInputs): string | null {
  if (!inputs.setCellHasFormula) return `Set cell: ${inputs.setCellName} must contain a formula.`
  if (inputs.changingCellHasFormula) return `By changing cell: ${inputs.changingCellName} must contain a value, not a formula.`
  const value = inputs.changingCellValue
  if (value !== null && typeof value !== 'number') return `By changing cell: ${inputs.changingCellName} must contain a number.`
  if (!inputs.depends) return `${inputs.setCellName} does not depend on ${inputs.changingCellName}, so changing it cannot reach the target.`
  return null
}

/** Excel's status line. */
export function goalSeekStatus(cellName: string, result: GoalSeekResult): string {
  return result.found
    ? `Goal Seeking with Cell ${cellName} found a solution.`
    : `Goal Seeking with Cell ${cellName} may not have found a solution.`
}
