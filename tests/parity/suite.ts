import { aggregates } from './cases/aggregates'
import { arrays } from './cases/arrays'
import { arraysMore } from './cases/arrays-more'
import { dates } from './cases/dates'
import { datesMore } from './cases/dates-more'
import { errors } from './cases/errors'
import { finance } from './cases/finance'
import { financeDetail } from './cases/finance-detail'
import { lookup } from './cases/lookup'
import { lookupMore } from './cases/lookup-more'
import { rounding } from './cases/rounding'
import { statistics } from './cases/statistics'
import { text } from './cases/text'
import { textFormat } from './cases/text-format'
import { DEFAULT_TOLERANCE, FIXTURE, type ParityCase } from './cases/types'
import { createHeadlessEngine, type CellValue } from './engine'

/** The parity suite as data plus the code that runs it, shared by the test and scripts/parity-diff.mjs. */

export const GROUPS: Record<string, ParityCase[]> = { finance, financeDetail, lookup, lookupMore, arrays, arraysMore, aggregates, statistics, dates, datesMore, text, textFormat, rounding, errors }

export type Result = CellValue | CellValue[][]

function sameValue(actual: CellValue, expected: CellValue, tolerance: number): boolean {
  if (typeof expected === 'number') {
    if (typeof actual !== 'number') return false
    // Relative, as the suite's contract says; an expected zero has no scale, so it is absolute there.
    return expected === 0 ? Math.abs(actual) <= tolerance : Math.abs(actual - expected) <= tolerance * Math.abs(expected)
  }
  return actual === expected
}

/** True when the engine's result is Excel's, within the case's tolerance. */
export function matches(actual: Result, parityCase: ParityCase): boolean {
  const tolerance = parityCase.tolerance ?? DEFAULT_TOLERANCE
  const { expected } = parityCase
  if (!Array.isArray(expected)) return !Array.isArray(actual) && sameValue(actual, expected, tolerance)
  // A 1x1 spill reads back as a grid of one cell.
  const grid = Array.isArray(actual) ? actual : [[actual]]
  return (
    grid.length === expected.length
    && grid.every((row, r) => row.length === expected[r].length && row.every((value, col) => sameValue(value, expected[r][col], tolerance)))
  )
}

/** Runs every case on a fresh engine and returns each formula's result. */
export async function evaluateSuite(cases: ParityCase[]): Promise<Map<string, Result>> {
  const engine = createHeadlessEngine()
  try {
    await engine.set(FIXTURE)
    const results = new Map<string, Result>()
    // Single values in one recalculation; spilled results one at a time, each in clear space.
    const single = cases.filter((parityCase) => !Array.isArray(parityCase.expected))
    const values = await engine.evaluateAll(single.map((parityCase) => parityCase.formula))
    single.forEach((parityCase, i) => results.set(parityCase.formula, values[i]))
    for (const parityCase of cases) {
      if (Array.isArray(parityCase.expected)) results.set(parityCase.formula, await engine.evaluateArray(parityCase.formula))
    }
    return results
  } finally {
    engine.dispose()
  }
}

export interface KnownDifference {
  formula: string
  /** What Excel returns. */
  excel: Result
  /** What this app returns today. */
  actual: Result
  note: string
}
