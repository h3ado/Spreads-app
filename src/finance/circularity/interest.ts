/**
 * Interest on average balance (Finance › Interest on Average Balance…), pure: the formulas
 * for an interest row,
 *
 *   =IF(CircBreaker=1, rate * (opening + closing) / 2 * PERIOD.DAYS() / 365, 0)
 *
 * one per period column, where the closing balance depends on the interest (the classic
 * circularity). The opening balance is a row, or the previous period's closing balance.
 * The day fraction comes from the timeline over the columns (PERIOD.DAYS), or is left out
 * when the rate is already per period. ./apply.ts writes the plan as one undo step.
 */
import { columnLabel, parseRef, quoteSheet } from '../../audit/formula/parse'
import { DEFAULT_BREAKER } from './breaker'

export type DayCount = 'actual365' | 'actual360' | 'none'

export const DAY_COUNT_LABEL: Record<DayCount, string> = {
  actual365: 'Actual/365 from the timeline: × PERIOD.DAYS()/365',
  actual360: 'Actual/360 from the timeline: × PERIOD.DAYS()/360',
  none: 'None: the rate is per period',
}

export interface InterestPlan {
  sheetId: string
  /** Sheet name, for references to the rate on another sheet. */
  sheetName: string
  /** Period columns (0-based), left to right. */
  columns: number[]
  closeRow: number
  /** A row of opening balances, or 'previous': the closing balance one column to the left. */
  open: number | 'previous'
  interestRow: number
  /** The rate: a cell (`B2`, `Inputs!$C$4`) or a defined name (`Rate`). */
  rate: string
  dayCount: DayCount
  /** Wrap in IF(<breaker>=1, …, 0); null leaves the formulas bare. */
  breaker: string | null
}

/** Defaults the dialog starts with, and the iteration settings it offers to turn on. */
export const ITERATION_DEFAULTS = { iterativeCalculation: true, maxIterations: 100, maxChange: 0.001 } as const

/** The rate as a formula reads it: cells absolute (`$B$2`), names as they are. Null when it is neither. */
export function rateReference(text: string, sheetName: string): string | null {
  const trimmed = text.trim().replace(/^=/, '')
  if (!trimmed) return null
  const ref = parseRef(trimmed)
  if (ref) {
    if (ref.startRow !== ref.endRow || ref.startColumn !== ref.endColumn) return null
    const cell = `$${columnLabel(ref.startColumn)}$${ref.startRow + 1}`
    return ref.sheet && ref.sheet !== sheetName ? `${quoteSheet(ref.sheet)}!${cell}` : cell
  }
  return /^[A-Za-z_\\][\w.]*$/.test(trimmed) && !/^(TRUE|FALSE)$/i.test(trimmed) ? trimmed : null
}

/** What is wrong with a plan, or null. */
export function planProblem(plan: InterestPlan): string | null {
  if (!plan.columns.length) return 'Choose the period columns (a timeline, or a first and last column).'
  if (plan.columns.some((c) => !Number.isInteger(c) || c < 0)) return 'The columns are not valid.'
  if (!rateReference(plan.rate, plan.sheetName)) return 'Enter the rate as one cell (such as B2) or a defined name.'
  const rows = [plan.closeRow, plan.interestRow, ...(plan.open === 'previous' ? [] : [plan.open])]
  if (rows.some((r) => !Number.isInteger(r) || r < 0)) return 'Choose the rows by number (1 or more).'
  if (plan.interestRow === plan.closeRow || plan.interestRow === plan.open) return 'The interest row must be a row of its own, not the opening or closing balance.'
  if (plan.open === plan.closeRow) return 'The opening and closing balances must be different rows.'
  if (plan.open === 'previous' && plan.columns[0] === 0) return 'With "previous closing balance" the first period needs a column to its left.'
  if (plan.breaker !== null && !/^[A-Za-z_\\][\w.]*$/.test(plan.breaker)) return 'The circuit breaker must be a defined name.'
  return null
}

/** The interest formula for one period column. */
export function interestFormula(plan: InterestPlan, column: number): string {
  const rate = rateReference(plan.rate, plan.sheetName)!
  const close = `${columnLabel(column)}${plan.closeRow + 1}`
  const open = plan.open === 'previous' ? `${columnLabel(column - 1)}${plan.closeRow + 1}` : `${columnLabel(column)}${plan.open + 1}`
  const days = plan.dayCount === 'actual365' ? '*PERIOD.DAYS()/365' : plan.dayCount === 'actual360' ? '*PERIOD.DAYS()/360' : ''
  const body = `${rate}*(${open}+${close})/2${days}`
  return plan.breaker ? `=IF(${plan.breaker}=1,${body},0)` : `=${body}`
}

export interface InterestEdit {
  row: number
  column: number
  value: string | number
}

export interface InterestWrite {
  edits: InterestEdit[]
  /** The breaker to create (a labelled switch cell and its name), when the workbook has none. */
  createBreaker: { name: string; labelRow: number; labelColumn: number; ref: string } | null
}

/**
 * Cells to write: the interest formulas, a row label when the interest row has none, and a
 * new breaker switch under the used range when `hasBreaker` is false.
 */
export function planWrites(plan: InterestPlan, context: { lastRow: number; labelColumn: number; interestLabel: string | null; hasBreaker: boolean }): InterestWrite {
  const edits: InterestEdit[] = plan.columns.map((column) => ({ row: plan.interestRow, column, value: interestFormula(plan, column) }))
  const labelColumn = Math.max(0, Math.min(context.labelColumn, plan.columns[0] - 1))
  if (!context.interestLabel && labelColumn < plan.columns[0]) edits.unshift({ row: plan.interestRow, column: labelColumn, value: 'Interest (on average balance)' })
  let createBreaker: InterestWrite['createBreaker'] = null
  if (plan.breaker && !context.hasBreaker) {
    const row = Math.max(context.lastRow, plan.interestRow, plan.closeRow) + 2
    const valueColumn = labelColumn + 1
    edits.push({ row, column: labelColumn, value: 'Circularity breaker (1 = on, 0 = off)' }, { row, column: valueColumn, value: 1 })
    createBreaker = { name: plan.breaker, labelRow: row, labelColumn, ref: `${quoteSheet(plan.sheetName)}!$${columnLabel(valueColumn)}$${row + 1}` }
  }
  return { edits, createBreaker }
}

export const defaultBreakerName = (existing: string | null): string => existing ?? DEFAULT_BREAKER

/**
 * Closed form of the interest of one period, for checking: with interest
 * I = r·f·(O + C)/2 and closing C = O + flows − I, I = r·f·(2·O + flows) / (2 + r·f).
 */
export function closedFormInterest(rate: number, open: number, flows: number, fraction = 1): number {
  const k = rate * fraction
  return (k * (2 * open + flows)) / (2 + k)
}

export interface RowGuess {
  closeRow: number | null
  openRow: number | null
  interestRow: number | null
  rateRow: number | null
}

/** Rows of a debt schedule found by their labels ("Closing debt", "Opening balance", "Interest", "Interest rate"). */
export function guessRows(labels: ReadonlyArray<{ row: number; text: string }>): RowGuess {
  const find = (test: (text: string) => boolean) => labels.find((l) => test(l.text))?.row ?? null
  const rateRow = find((t) => /\brate\b/i.test(t))
  return {
    closeRow: find((t) => /\b(closing|ending|end of (the )?(period|year))\b/i.test(t)),
    openRow: find((t) => /\b(opening|beginning|start of (the )?(period|year))\b/i.test(t)),
    interestRow: labels.find((l) => /\binterest\b/i.test(l.text) && !/\brate\b|%|\bincome\b/i.test(l.text) && l.row !== rateRow)?.row ?? null,
    rateRow,
  }
}
