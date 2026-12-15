/**
 * Variance analysis, the pure part: matching line labels between sources, the type of a line
 * (revenue / cost / profit / other), how costs are stored, favourable or not, Var %, the
 * threshold flags and the bridge steps. Everything the block's formulas do is mirrored here, so
 * tests and the dialog's preview can check it without a workbook.
 *
 * No Univer or UI imports.
 */
import { isExpenseLabel, isProfitLabel, normalise as normaliseText, totalKind } from '../integrity/text'

export type LineType = 'revenue' | 'cost' | 'profit' | 'other'
export const LINE_TYPES: readonly LineType[] = ['revenue', 'cost', 'profit', 'other']
/** What the block's Type cells hold (and its drop-down offers). */
export const TYPE_TEXT: Record<LineType, string> = { revenue: 'Revenue', cost: 'Cost', profit: 'Profit', other: 'Other' }
export const typeOfText = (text: unknown): LineType | null => {
  const t = String(text ?? '').trim().toLowerCase()
  return (LINE_TYPES as readonly string[]).includes(t) ? t as LineType : null
}

/** The comparisons a block can have: Actual and Budget always, then Forecast or Prior year. */
export type CompareRole = 'actual' | 'budget' | 'forecast' | 'prior'
export const ROLE_HEADER: Record<CompareRole, string> = { actual: 'Actual', budget: 'Budget', forecast: 'Forecast', prior: 'Prior year' }
/** The short name in "Var vs F" / "Var vs PY". */
export const ROLE_SHORT: Record<CompareRole, string> = { actual: 'A', budget: 'B', forecast: 'F', prior: 'PY' }

export type CostStorage = 'positive' | 'negative'

// ------------------------------------------------------------------ matching

/** A label compared loosely: case, spacing and punctuation ignored ("Cost of sales:" = "cost of  sales"). */
export function normaliseLabel(label: string): string {
  return label.normalize('NFKC').toLowerCase().replace(/&/g, ' and ').replace(/[^\p{L}\p{N}]+/gu, ' ').trim()
}

export type MatchHow = 'exact' | 'normalised' | 'mapped'

export interface LabelMatch {
  /** Per line: index into the source labels, or null. */
  matches: Array<number | null>
  how: Array<MatchHow | null>
  /** Lines with no match (indexes into `lines`). */
  unmatched: number[]
  /** Source labels no line uses (indexes into `source`), blanks left out. */
  unused: number[]
}

/**
 * Matches each line label to a source label: the user's mapping first (line label → source
 * label, or null for "none"), then exact (trimmed) text, then normalised text. A label that
 * appears more than once pairs its occurrences in order (the second "Other" with the second).
 */
export function matchLabels(lines: readonly string[], source: readonly string[], mapping: Readonly<Record<string, string | null>> = {}): LabelMatch {
  const used = new Set<number>()
  const matches: Array<number | null> = lines.map(() => null)
  const how: Array<MatchHow | null> = lines.map(() => null)
  const decided = lines.map((line) => Object.prototype.hasOwnProperty.call(mapping, line))
  const take = (i: number, j: number, kind: MatchHow) => {
    matches[i] = j
    how[i] = kind
    used.add(j)
  }
  // 1. The user's mapping.
  lines.forEach((line, i) => {
    if (!decided[i]) return
    const target = mapping[line]
    if (target === null || target === undefined) return
    const free = source.findIndex((s, j) => !used.has(j) && s === target)
    const any = free >= 0 ? free : source.findIndex((s) => s === target)
    if (any >= 0) take(i, any, 'mapped')
  })
  // 2. Exact, 3. normalised, each pairing occurrences in order.
  for (const [kind, key] of [['exact', (s: string) => s.trim()], ['normalised', normaliseLabel]] as const) {
    const queues = new Map<string, number[]>()
    source.forEach((s, j) => {
      if (used.has(j)) return
      const k = key(s)
      if (!k) return
      const queue = queues.get(k)
      if (queue) queue.push(j)
      else queues.set(k, [j])
    })
    lines.forEach((line, i) => {
      if (decided[i] || matches[i] !== null) return
      const k = key(line)
      const queue = k ? queues.get(k) : undefined
      while (queue?.length) {
        const j = queue.shift()!
        if (used.has(j)) continue
        take(i, j, kind)
        break
      }
    })
  }
  return {
    matches,
    how,
    unmatched: lines.flatMap((_, i) => (matches[i] === null ? [i] : [])),
    unused: source.flatMap((s, j) => (!used.has(j) && s.trim() ? [j] : [])),
  }
}

// ------------------------------------------------------------------ line types

const REVENUE = /\b(revenues?|sales|turnover|fees?|subscriptions?|bookings|billings|royalt(y|ies)|commissions? (income|earned)|other income|interest income|investment income|dividend income|grants?|donations|income from)\b/

export interface InferredType {
  type: LineType
  /** A line item the bridge walks through (not a subtotal or a profit line). */
  driver: boolean
}

/**
 * The type of a P&L line from its label: costs as the integrity checks read them
 * (`isExpenseLabel`: COGS, SG&A, opex, depreciation, interest expense, tax…), revenue by its
 * keywords, profits and subtotals (Gross profit, EBITDA, Operating income, Net income, Total…)
 * as `profit` (higher is better). Totals ("Total operating expenses") keep their cost/revenue
 * type for the favourable test but are not bridge drivers.
 */
export function inferType(label: string): InferredType {
  const text = normaliseText(label)
  const total = totalKind(label) === 'total'
  if (isExpenseLabel(label)) return { type: 'cost', driver: !total }
  if (REVENUE.test(text) && !/\b(margin|growth|rate|%)\b|%/.test(text)) return { type: 'revenue', driver: !total }
  if (isProfitLabel(label)) return { type: 'profit', driver: false }
  return { type: 'other', driver: false }
}

/**
 * How cost lines are stored, read like the integrity check's sign convention: three quarters of
 * the non-zero cost numbers negative → `negative`; otherwise `positive` (the usual layout).
 */
export function detectCostStorage(values: ReadonlyArray<number | null | undefined>): { storage: CostStorage; clear: boolean } {
  const nonZero = values.filter((v): v is number => typeof v === 'number' && Number.isFinite(v) && v !== 0)
  if (!nonZero.length) return { storage: 'positive', clear: false }
  const positive = nonZero.filter((v) => v > 0).length / nonZero.length
  if (positive <= 0.25) return { storage: 'negative', clear: true }
  return { storage: 'positive', clear: positive >= 0.75 }
}

/**
 * The sign that turns a line's variance into its effect on profit: +1 for revenue and profit
 * (higher is better), −1 for costs stored positive, +1 for costs stored negative (−400 against
 * −500 is 100 less cost), 0 for other lines.
 */
export function profitSign(type: LineType, costs: CostStorage): -1 | 0 | 1 {
  if (type === 'other') return 0
  if (type === 'cost') return costs === 'negative' ? 1 : -1
  return 1
}

export type Favourability = 'favourable' | 'unfavourable' | 'none' | 'n/a'

/** Favourable: Actual above Budget for revenue/profit, below it for costs (sign convention applied). */
export function favourability(type: LineType, actual: number, budget: number, costs: CostStorage): Favourability {
  const sign = profitSign(type, costs)
  if (sign === 0) return 'n/a'
  const effect = sign * (actual - budget)
  return effect > 0 ? 'favourable' : effect < 0 ? 'unfavourable' : 'none'
}

/** The text the block's Favourable? column shows: markers so the meaning does not rely on colour. */
export const FAVOURABLE_TEXT: Record<Favourability, string> = {
  favourable: '▲ Favourable',
  unfavourable: '▼ Unfavourable',
  none: '● No variance',
  'n/a': '–',
}

/** Var % as the block computes it: IF(Budget=0, "n.m.", Var/ABS(Budget)). */
export function variancePercent(variance: number, budget: number): number | 'n.m.' {
  return budget === 0 ? 'n.m.' : variance / Math.abs(budget)
}

export interface Thresholds {
  /** |Var %| at or above this is flagged (0 = off). */
  percent: number
  /** |Var| at or above this is flagged (0 = off). */
  amount: number
}

export const FLAG_TEXT = '◆ Review'

/** Whether a line crosses either threshold (the Flag column). */
export function flagged(variance: number, percent: number | 'n.m.', t: Thresholds): boolean {
  return (t.percent > 0 && typeof percent === 'number' && Math.abs(percent) >= t.percent - 1e-12)
    || (t.amount > 0 && Math.abs(variance) >= t.amount - 1e-12)
}

// ------------------------------------------------------------------ periods

export type PeriodMode = 'single' | 'ytd' | 'full'
export const PERIOD_MODE_TEXT: Record<PeriodMode, string> = { single: 'Single period', ytd: 'Year to date', full: 'Full fiscal year' }

/**
 * A timeline row's value for a period choice, as the block's SUMIFS over the timeline names
 * compute it: one period (1-based `period`), the fiscal year to date through it, or its whole
 * fiscal year.
 */
export function periodValue(values: ReadonlyArray<number | null>, fiscalYears: readonly number[], mode: PeriodMode, period: number): number {
  const at = period - 1
  if (at < 0 || at >= fiscalYears.length) return 0
  const fy = fiscalYears[at]
  let sum = 0
  for (let i = 0; i < fiscalYears.length; i++) {
    const include = mode === 'single' ? i === at : mode === 'ytd' ? i <= at && fiscalYears[i] === fy : fiscalYears[i] === fy
    if (include) sum += values[i] ?? 0
  }
  return sum
}

// ------------------------------------------------------------------ bridge

export interface BridgeDriver {
  label: string
  /** Effect on the total: profit sign × variance. */
  impact: number
}

export interface BridgeStep {
  label: string
  value: number
  kind: 'start' | 'step' | 'other' | 'end'
}

/** Largest effects first (ties: the block's order), as the helper table's ranks put them. */
export function rankDrivers(drivers: readonly BridgeDriver[]): number[] {
  return drivers.map((_, i) => i).sort((a, b) => Math.abs(drivers[b].impact) - Math.abs(drivers[a].impact) || a - b)
}

/**
 * The bridge: the budget total, the `topN` drivers with the largest effect, "Other" (whatever
 * the total moved by that they do not explain, so the bars always tie), the actual total.
 */
export function bridgeSteps(drivers: readonly BridgeDriver[], budgetTotal: number, actualTotal: number, topN: number, labels: { start: string; end: string; other?: string }): BridgeStep[] {
  const order = rankDrivers(drivers).slice(0, Math.max(0, Math.min(topN, drivers.length)))
  const top = order.map((i) => ({ label: drivers[i].label, value: drivers[i].impact, kind: 'step' as const }))
  const explained = top.reduce((sum, s) => sum + s.value, 0)
  return [
    { label: labels.start, value: budgetTotal, kind: 'start' },
    ...top,
    { label: labels.other ?? 'Other', value: actualTotal - budgetTotal - explained, kind: 'other' },
    { label: labels.end, value: actualTotal, kind: 'end' },
  ]
}

// ------------------------------------------------------------------ colours

/**
 * Favourable / unfavourable colours: the Okabe–Ito blue and orange (distinct for the common
 * colour-vision deficiencies), with light fills and dark text for cells (contrast ≥ 4.5:1).
 */
export const PALETTE = {
  favourable: '#0072B2',
  unfavourable: '#E69F00',
  total: '#7D848F',
  favourableCell: { bg: '#DCEBF7', text: '#0B4F8A' },
  unfavourableCell: { bg: '#FCE7CC', text: '#7A4100' },
  flagCell: { bg: '#EFEFEF' },
} as const
