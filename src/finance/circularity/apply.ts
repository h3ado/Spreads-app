/**
 * Writes an interest-on-average-balance plan (./interest.ts) into the live workbook as ONE
 * undo step ("Interest on average balance (row 12)"): the breaker name and switch cell when
 * missing, the interest formulas, and, when asked, the workbook's iterative-calculation
 * settings. Facade only (no DOM): runs in headless tests.
 */
import type { FUniver, Injector } from '@univerjs/presets'
import { IUndoRedoService } from '@univerjs/presets'
import { nameUndoEntry } from '../../history/undo/recorder'
import { findBreaker } from './breaker'
import { type InterestPlan, ITERATION_DEFAULTS, planProblem, planWrites } from './interest'

let count = 0

export interface ApplyInterestOptions {
  /** Turn on iterative calculation with these settings (the user agreed in the dialog). */
  iteration?: { maxIterations: number; maxChange: number } | null
  /** The label column of the sheet's rows (default: the column left of the first period). */
  labelColumn?: number
}

export interface ApplyInterestResult {
  cells: number
  createdBreaker: string | null
  iterationTurnedOn: boolean
}

export function applyInterestPlan(injector: Injector, api: FUniver, plan: InterestPlan, options: ApplyInterestOptions = {}): ApplyInterestResult {
  const problem = planProblem(plan)
  if (problem) throw new Error(problem)
  const workbook = api.getActiveWorkbook()
  if (!workbook) throw new Error('No workbook is open.')
  const sheet = workbook.getSheetBySheetId(plan.sheetId)
  if (!sheet) throw new Error('The sheet no longer exists.')
  const existing = findBreaker(workbook)
  const effective: InterestPlan = plan.breaker && existing ? { ...plan, breaker: existing.name } : plan
  const labelColumn = options.labelColumn ?? Math.max(0, plan.columns[0] - 1)
  const label = sheet.getRange(plan.interestRow, labelColumn).getValue()
  const writes = planWrites(effective, {
    lastRow: sheet.getLastRow(),
    labelColumn,
    interestLabel: label === null || label === undefined || label === '' ? null : String(label),
    hasBreaker: !!existing,
  })
  const settings = workbook.getWorkbook().getCalculationSettings?.()
  const turnOn = !!options.iteration && !settings?.iterativeCalculation
  const undo = injector.get(IUndoRedoService)
  const group = undo.beginUndoRedoGroup(workbook.getId(), `circularity-interest-${++count}`, 'append')
  try {
    if (writes.createBreaker && !workbook.getDefinedName(writes.createBreaker.name)) {
      workbook.insertDefinedNameBuilder(workbook.newDefinedNameBuilder().setName(writes.createBreaker.name).setFormula(writes.createBreaker.ref).setComment('Circularity switch: 1 = interest on average balance, 0 = loop broken').build())
    }
    for (const edit of writes.edits) {
      const range = sheet.getRange(edit.row, edit.column)
      if (typeof edit.value === 'string' && edit.value.startsWith('=')) range.setFormula(edit.value)
      else range.setValue(edit.value)
    }
    if (options.iteration && (turnOn || settings?.maxIterations !== options.iteration.maxIterations || settings?.maxChange !== options.iteration.maxChange)) {
      const fWorkbook = workbook as unknown as { setCalculationSettings?: (s: typeof ITERATION_DEFAULTS | { iterativeCalculation: boolean; maxIterations: number; maxChange: number }) => boolean }
      fWorkbook.setCalculationSettings?.({ iterativeCalculation: true, maxIterations: options.iteration.maxIterations, maxChange: options.iteration.maxChange })
    }
  } finally {
    group.dispose()
  }
  nameUndoEntry(undo.pitchTopUndoElement() as object | null, `Interest on average balance (row ${plan.interestRow + 1})`)
  return { cells: writes.edits.length, createdBreaker: writes.createBreaker?.name ?? null, iterationTurnedOn: turnOn }
}
