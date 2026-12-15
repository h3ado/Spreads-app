/**
 * The three-statement model builder's layout, pure: from the dialog's options and the timeline's
 * periods, every cell of the five sheets (Assumptions, IS, BS, CF, Schedules), the defined names,
 * the check rows and the rows map that later builders read. No engine: ./three-statement.ts writes
 * the plan into a live workbook as one undo step.
 *
 * Layout: every sheet uses the timeline's columns (labels in the timeline's anchor column, one
 * column per period). Actual periods read the historical figures typed on Assumptions (blue);
 * forecast periods are formulas, the same relative formula in every forecast column. Inputs blue,
 * formulas black, links to other sheets green (Finance › Colour by Type).
 *
 * Linkages: net income → retained earnings (Schedules equity roll-forward → BS); D&A → CF add-back
 * and the PP&E roll-forward; working capital balances (Schedules) → BS, their changes → CF; capex
 * → CF investing and PP&E; debt drawdowns/repayments → CF financing and BS debt; interest → IS;
 * CF ending cash → BS cash. Cash is the only thing that closes the balance sheet, and it comes from
 * the cash flow, so every forecast period balances whenever the period before it does.
 */
import type { ICellData, IStyleData } from '@univerjs/presets'
import { columnLabel } from '../../audit/formula/parse'
import { quoteSheet } from '../../refs/mover'
import { MONTHS_PER_PERIOD, type Periodicity } from '../timeline/model'
import type { Period } from '../timeline/periods'
import { cellStyle, FMT, readsOtherSheet } from './builder'

// ------------------------------------------------------------------ options

export type RevenueMethod = 'growth' | 'price-volume'
export type OpexMethod = 'percent' | 'growth'
export type DepreciationMethod = 'percent-opening' | 'straight-line'
export type InterestBasis = 'opening' | 'average'
export type Units = 'thousands' | 'millions'

export interface NewTimelineOptions {
  /** Timeline name (letters, digits, _); a free one is picked when it is taken. */
  name?: string
  firstPeriodStart: string
  periodicity: Periodicity
  fiscalYearEndMonth: number
  actualPeriods: number
  forecastPeriods: number
}

export interface ThreeStatementOptions {
  /** Workbook to build in; the active one when left out. */
  unitId?: string
  companyName: string
  currency: string
  units: Units
  /** A new timeline (written on the Assumptions sheet), or the name of one the workbook has. */
  timeline: { kind: 'new' } & NewTimelineOptions | { kind: 'existing'; name: string }
  revenue: { method: RevenueMethod; growth: number; volumeGrowth: number; priceGrowth: number }
  /** Cost of goods sold, % of revenue. */
  cogsPercent: number
  sga: { include: boolean; method: OpexMethod; value: number }
  rnd: { include: boolean; method: OpexMethod; value: number }
  capexPercent: number
  depreciation: { method: DepreciationMethod; rate: number; years: number }
  workingCapital: { dso: number; dio: number; dpo: number }
  debt: { include: boolean; opening: number; repaymentPerYear: number; rate: number; basis: InterestBasis }
  taxRate: number
  payout: number
  /** Fill the actual periods' historical inputs with example figures that balance. */
  exampleActuals: boolean
  /** Name the key drivers' forecast cells so they can become scenario inputs (./three-statement.ts registers them). */
  scenarioDrivers: boolean
}

/** Annual rates are per year; the forecast cells hold the per-period equivalent. */
export function defaultOptions(today = new Date()): ThreeStatementOptions {
  return {
    companyName: 'Company',
    currency: 'USD',
    units: 'thousands',
    timeline: { kind: 'new', firstPeriodStart: `${today.getFullYear() - 2}-01-01`, periodicity: 'year', fiscalYearEndMonth: 12, actualPeriods: 2, forecastPeriods: 5 },
    revenue: { method: 'growth', growth: 0.05, volumeGrowth: 0.03, priceGrowth: 0.02 },
    cogsPercent: 0.6,
    sga: { include: true, method: 'percent', value: 0.15 },
    rnd: { include: true, method: 'percent', value: 0.05 },
    capexPercent: 0.05,
    depreciation: { method: 'percent-opening', rate: 0.1, years: 10 },
    workingCapital: { dso: 45, dio: 60, dpo: 40 },
    debt: { include: true, opening: 400, repaymentPerYear: 50, rate: 0.06, basis: 'opening' },
    taxRate: 0.25,
    payout: 0.3,
    exampleActuals: true,
    scenarioDrivers: false,
  }
}

/** Most scenario inputs a set holds (src/finance/scenarios MAX_INPUTS). */
export const MAX_SCENARIO_CELLS = 60

const finite = (n: unknown): n is number => typeof n === 'number' && Number.isFinite(n)

/** Why the options cannot be built, in words for the user; null when they can. */
export function optionsProblem(o: ThreeStatementOptions): string | null {
  if (!o.companyName.trim()) return 'Enter the company name.'
  if (o.companyName.length > 80) return 'The company name can be at most 80 characters.'
  if (!/^[A-Za-z]{3}$/.test(o.currency.trim())) return 'Enter the currency as a three-letter code, such as USD.'
  if (o.timeline.kind === 'new') {
    const t = o.timeline
    if (!Number.isInteger(t.actualPeriods) || t.actualPeriods < 1) return 'The model needs at least one actual period: its balance sheet opens the forecast.'
    if (!Number.isInteger(t.forecastPeriods) || t.forecastPeriods < 1) return 'The model needs at least one forecast period.'
    if (t.actualPeriods + t.forecastPeriods > 240) return 'At most 240 periods in all.'
  } else if (!o.timeline.name) return 'Choose a timeline.'
  const rates: Array<[number, string, number, number]> = [
    [o.revenue.growth, 'Revenue growth', -0.99, 10],
    [o.revenue.volumeGrowth, 'Volume growth', -0.99, 10],
    [o.revenue.priceGrowth, 'Price growth', -0.99, 10],
    [o.cogsPercent, 'Cost of goods sold', 0, 10],
    [o.capexPercent, 'Capex', 0, 10],
    [o.taxRate, 'The tax rate', 0, 1],
    [o.payout, 'The dividend payout', 0, 1],
    [o.debt.rate, 'The interest rate', 0, 1],
  ]
  for (const [value, label, min, max] of rates) if (!finite(value) || value < min || value > max) return `${label} must be a percentage from ${min * 100}% to ${max * 100}%.`
  for (const [line, label] of [[o.sga, 'SG&A'], [o.rnd, 'R&D']] as const) {
    if (!line.include) continue
    if (!finite(line.value) || line.value < (line.method === 'growth' ? -0.99 : 0) || line.value > 10) return `${label} must be a percentage from ${line.method === 'growth' ? -99 : 0}% to 1000%.`
  }
  if (o.depreciation.method === 'percent-opening' && (!finite(o.depreciation.rate) || o.depreciation.rate < 0 || o.depreciation.rate > 1)) return 'Depreciation must be 0% to 100% of opening PP&E a year.'
  if (o.depreciation.method === 'straight-line' && (!finite(o.depreciation.years) || o.depreciation.years <= 0 || o.depreciation.years > 100)) return 'The useful life must be more than 0 and at most 100 years.'
  for (const [days, label] of [[o.workingCapital.dso, 'Receivable days'], [o.workingCapital.dio, 'Inventory days'], [o.workingCapital.dpo, 'Payable days']] as const) {
    if (!finite(days) || days < 0 || days > 3650) return `${label} must be 0 to 3,650.`
  }
  if (o.debt.include && (!finite(o.debt.opening) || o.debt.opening < 0 || !finite(o.debt.repaymentPerYear) || o.debt.repaymentPerYear < 0)) return 'Debt and repayments must be zero or more.'
  return null
}

// ------------------------------------------------------------------ plan types

export type SheetKey = 'assumptions' | 'is' | 'bs' | 'cf' | 'schedules'
export const SHEET_KEYS: readonly SheetKey[] = ['assumptions', 'is', 'bs', 'cf', 'schedules']
export const SHEET_TITLES: Record<SheetKey, string> = { assumptions: 'Assumptions', is: 'IS', bs: 'BS', cf: 'CF', schedules: 'Schedules' }

/** Defined names the builder creates (keys; the names themselves may carry a suffix). */
export type NameKey = 'revenue' | 'ebitda' | 'netIncome' | 'fcf' | 'netDebt' | 'balanceCheck' | 'cashCheck' | 'daysInYear' | 'checkTolerance'
export const BASE_NAMES: Record<NameKey, string> = {
  revenue: 'Revenue', ebitda: 'EBITDA', netIncome: 'NetIncome', fcf: 'FCF', netDebt: 'NetDebt',
  balanceCheck: 'BalanceCheck', cashCheck: 'CashCheck', daysInYear: 'DaysInYear', checkTolerance: 'CheckTolerance',
}

/** Where the model's period columns are and where the timeline's header rows can be read. */
export interface PlanContext {
  periods: Period[]
  periodicity: Periodicity
  /** Sheet column of each period. */
  columns: number[]
  /** The timeline's anchor column: row labels go here on every sheet. */
  labelColumn: number
  /** Sheet names to use (free in the workbook). */
  sheetNames: Record<SheetKey, string>
  /** Defined names to use (free in the workbook). */
  names: Record<NameKey, string>
  /** Suffix for driver names (`''` or `_2`…), when scenario drivers are named. */
  nameSuffix: string
  /**
   * The timeline's header block: its sheet's name, and the rows (0-based) of its End, Days,
   * Fiscal year and A/F lines. When the timeline is new it is written on Assumptions at
   * `newTimelineRow`.
   */
  header: { sheetName: string; endRow: number; daysRow: number; fyRow: number; afRow: number }
  /** Row (0-based) of a new timeline's header block on Assumptions; null when the timeline exists elsewhere. */
  newTimelineRow: number | null
}

export interface PlannedSheet {
  key: SheetKey
  name: string
  cells: Record<number, Record<number, ICellData>>
  widths: Record<number, number>
  /** Rows and columns frozen at the top and left. */
  freeze: { rows: number; columns: number }
  rowCount: number
  columnCount: number
}

export interface PlannedName { key: string; name: string; ref: string; comment: string }

export interface ScenarioDriver {
  /** The defined name of one forecast cell, e.g. `RevenueGrowth_F1`. */
  name: string
  ref: string
}

export interface Plan {
  sheets: PlannedSheet[]
  names: PlannedName[]
  /** Row (0-based) of every line, by sheet and line key (see `ROW_KEYS` in the README). */
  rows: Record<SheetKey, Record<string, number>>
  /** BS rows highlighted red when not 0 (conditional formatting), and their columns. */
  checkRows: Array<{ key: 'balanceCheck' | 'cashCheck'; row: number; startColumn: number; endColumn: number }>
  /** Spreadsheet tests (src/checks) to register: A1 ranges with the sheet. */
  tests: Array<{ name: string; range: string; message: string }>
  scenarioDrivers: ScenarioDriver[]
  /** Cells written per sheet (for the report). */
  formulaCount: number
}

// ------------------------------------------------------------------ cells

type Spec =
  | { f: string }
  | { input: number | null }

interface RowDef {
  key?: string
  label?: string
  /** Section heading (bold, no values). */
  heading?: boolean
  /** Subtotal: bold, a line above. */
  total?: boolean
  bold?: boolean
  format?: string
  /** The cell of period `p` (index into the timeline's periods), or null for none. */
  cell?: (p: number) => Spec | null
  /** A note in the label column (grey italics). */
  note?: string
}

const TOTAL_BORDER: IStyleData['bd'] = { t: { s: 1, cl: { rgb: '#000000' } } }
const ACTUAL_INPUT_NOTE = 'Actual periods: type the historical figures in the blue cells (costs as positive numbers).'

const PERCENT = '0.0%'
const PERCENT_FINE = '0.00%'
const DAYS = '0'
const MONEY = FMT.money

function styled(kind: 'input' | 'formula' | 'link' | 'label' | 'title' | 'header' | 'note', format?: string, bold = false, total = false): IStyleData {
  const style = cellStyle(kind, format, bold)
  if (total) style.bd = TOTAL_BORDER
  return style
}

const round = (value: number, digits: number) => {
  const f = 10 ** digits
  return Math.round(value * f) / f
}

// ------------------------------------------------------------------ planning

/** The full plan. `ctx` comes from the timeline (./three-statement.ts `planContext`). */
export function planThreeStatement(o: ThreeStatementOptions, ctx: PlanContext): Plan {
  const { periods, columns } = ctx
  const n = periods.length
  const actual = periods.map((p) => p.actual)
  const firstForecast = actual.indexOf(false)
  if (firstForecast < 1) throw new Error(firstForecast === 0 ? 'The timeline needs at least one actual period before the forecast: its balance sheet opens the forecast. Set the timeline’s actuals cut-off (Finance › Edit Timeline).' : 'The timeline needs at least one forecast period.')
  if (actual.slice(firstForecast).some(Boolean)) throw new Error('The timeline’s actual periods must come before its forecast periods.')
  const months = MONTHS_PER_PERIOD[ctx.periodicity]
  const perPeriod = (annual: number) => round((1 + annual) ** (months / 12) - 1, 8)
  const L = (p: number) => columnLabel(columns[p])
  const unitLabel = `(${o.currency.trim().toUpperCase()} ${o.units === 'thousands' ? '000' : 'm'})`
  const hasDebt = o.debt.include
  const pxv = o.revenue.method === 'price-volume'

  // ---- row definitions per sheet; row numbers are given out first so formulas can point anywhere
  const defs: Record<SheetKey, RowDef[]> = { assumptions: [], is: [], bs: [], cf: [], schedules: [] }
  const rows: Record<SheetKey, Record<string, number>> = { assumptions: {}, is: {}, bs: {}, cf: {}, schedules: {} }

  /** `Sheet!C12` (no sheet when it is the same sheet), period `p`, line `key`. */
  let current: SheetKey = 'assumptions'
  const at = (sheet: SheetKey, key: string, p: number): string => {
    const row = rows[sheet][key]
    if (row === undefined) throw new Error(`three-statement plan: no row ${sheet}.${key}`)
    const address = `${L(p)}${row + 1}`
    return sheet === current ? address : `${quoteSheet(ctx.sheetNames[sheet])}!${address}`
  }
  const has = (sheet: SheetKey, key: string) => rows[sheet][key] !== undefined
  const days = (p: number) => {
    const address = `${L(p)}$${ctx.header.daysRow + 1}`
    const onSheet = ctx.newTimelineRow !== null && current === 'assumptions'
    return onSheet ? address : `${quoteSheet(ctx.header.sheetName)}!${address}`
  }
  const F = (f: string): Spec => ({ f })
  const forecast = (p: number) => !actual[p]
  /** Actual: `a(p)`; forecast: `f(p)`. */
  const split = (a: ((p: number) => Spec | null) | null, f: (p: number) => Spec | null) => (p: number) => (forecast(p) ? f(p) : a ? a(p) : null)
  const afterFirst = (make: (p: number) => Spec | null) => (p: number) => (p === 0 ? null : make(p))
  const DIY = ctx.names.daysInYear
  const TOL = ctx.names.checkTolerance

  // ---- example historical figures (they balance: retained earnings closes each balance sheet)
  const example = exampleFigures(o, periods.slice(0, firstForecast), perPeriod)
  const hist = (key: keyof ExampleFigures) => (p: number): Spec => ({ input: o.exampleActuals ? example[key][p] ?? null : null })

  // ================================================================ Assumptions
  const A = defs.assumptions
  A.push({ label: 'Settings', heading: true })
  A.push({ key: 'daysInYear', label: 'Days in a year', cell: (p) => (p === 0 ? { input: 365 } : null), format: DAYS })
  A.push({ key: 'checkTolerance', label: 'Check tolerance (differences smaller than this show as 0)', cell: (p) => (p === 0 ? { input: 0.000001 } : null), format: '0.000000' })
  A.push({})
  A.push({ label: 'Forecast drivers', heading: true, note: 'Blue cells; forecast periods are filled from the builder and can differ period by period.' })
  const driver = (key: string, label: string, value: number, format: string) =>
    A.push({ key, label, format, cell: (p) => (forecast(p) ? { input: value } : null) })
  if (pxv) {
    driver('volumeGrowth', 'Volume growth (per period)', perPeriod(o.revenue.volumeGrowth), PERCENT_FINE)
    driver('priceGrowth', 'Price growth (per period)', perPeriod(o.revenue.priceGrowth), PERCENT_FINE)
  } else {
    driver('revenueGrowth', 'Revenue growth (per period)', perPeriod(o.revenue.growth), PERCENT_FINE)
  }
  driver('cogsPercent', 'Cost of goods sold (% of revenue)', o.cogsPercent, PERCENT)
  for (const [key, line, name] of [['sga', o.sga, 'SG&A'], ['rnd', o.rnd, 'R&D']] as const) {
    if (!line.include) continue
    if (line.method === 'percent') driver(`${key}Percent`, `${name} (% of revenue)`, line.value, PERCENT)
    else driver(`${key}Growth`, `${name} growth (per period)`, perPeriod(line.value), PERCENT_FINE)
  }
  driver('capexPercent', 'Capex (% of revenue)', o.capexPercent, PERCENT)
  if (o.depreciation.method === 'percent-opening') driver('depreciationRate', 'Depreciation (% of opening PP&E, per year)', o.depreciation.rate, PERCENT)
  else driver('usefulLife', 'Useful life of PP&E (years, straight line)', o.depreciation.years, '0.0')
  driver('dso', 'Receivable days (DSO, on revenue)', o.workingCapital.dso, DAYS)
  driver('dio', 'Inventory days (DIO, on cost of goods sold)', o.workingCapital.dio, DAYS)
  driver('dpo', 'Payable days (DPO, on cost of goods sold)', o.workingCapital.dpo, DAYS)
  if (hasDebt) {
    driver('newBorrowing', 'New borrowing (per period)', 0, MONEY)
    driver('repayment', 'Scheduled repayment (per period)', round(o.debt.repaymentPerYear * months / 12, 6), MONEY)
    driver('interestRate', `Interest rate (per year, on the ${o.debt.basis === 'average' ? 'average' : 'opening'} balance)`, o.debt.rate, PERCENT)
  }
  driver('taxRate', 'Tax rate (on positive pre-tax income)', o.taxRate, PERCENT)
  driver('payout', 'Dividend payout (% of positive net income)', o.payout, PERCENT)
  driver('shareIssuance', 'Share issuance (per period)', 0, MONEY)
  A.push({})
  A.push({ label: 'Historical figures (actual periods)', heading: true, note: ACTUAL_INPUT_NOTE })
  const histRow = (key: string, label: string, from: keyof ExampleFigures, format: string = MONEY) =>
    A.push({ key, label, format, cell: (p) => (forecast(p) ? null : hist(from)(p)) })
  if (pxv) {
    histRow('histUnits', 'Units sold', 'units', '#,##0.0')
    histRow('histPrice', 'Price per unit', 'price', '#,##0.00')
  } else histRow('histRevenue', 'Revenue', 'revenue')
  histRow('histCogs', 'Cost of goods sold', 'cogs')
  if (o.sga.include) histRow('histSga', 'SG&A', 'sga')
  if (o.rnd.include) histRow('histRnd', 'R&D', 'rnd')
  histRow('histDa', 'Depreciation and amortisation', 'da')
  if (hasDebt) histRow('histInterest', 'Interest expense', 'interest')
  histRow('histTax', 'Income tax', 'tax')
  A.push({ label: 'Balance sheet at period end', bold: true })
  histRow('histCash', 'Cash', 'cash')
  histRow('histAr', 'Accounts receivable', 'ar')
  histRow('histInventory', 'Inventory', 'inventory')
  histRow('histPpe', 'PP&E, net', 'ppe')
  histRow('histAp', 'Accounts payable', 'ap')
  if (hasDebt) histRow('histDebt', 'Debt', 'debt')
  histRow('histShareCapital', 'Share capital', 'shareCapital')
  histRow('histRetained', 'Retained earnings', 'retained')

  // ================================================================ IS
  const I = defs.is
  I.push({ key: 'revenue', label: 'Revenue', bold: true, format: MONEY, cell: pxv
    ? (p) => F(at('schedules', 'revenue', p))
    : split((p) => F(at('assumptions', 'histRevenue', p)), (p) => F(`${at('is', 'revenue', p - 1)}*(1+${at('assumptions', 'revenueGrowth', p)})`)) })
  I.push({ key: 'cogs', label: 'Cost of goods sold', format: MONEY, cell: split((p) => F(`-${at('assumptions', 'histCogs', p)}`), (p) => F(`-${at('is', 'revenue', p)}*${at('assumptions', 'cogsPercent', p)}`)) })
  I.push({ key: 'grossProfit', label: 'Gross profit', total: true, format: MONEY, cell: (p) => F(`SUM(${at('is', 'revenue', p)}:${at('is', 'cogs', p)})`) })
  const opexKeys: string[] = []
  for (const [key, line, label] of [['sga', o.sga, 'SG&A'], ['rnd', o.rnd, 'R&D']] as const) {
    if (!line.include) continue
    const histKey = key === 'sga' ? 'histSga' : 'histRnd'
    opexKeys.push(key)
    I.push({ key, label, format: MONEY, cell: split((p) => F(`-${at('assumptions', histKey, p)}`), line.method === 'percent'
      ? (p) => F(`-${at('is', 'revenue', p)}*${at('assumptions', `${key}Percent`, p)}`)
      : (p) => F(`${at('is', key, p - 1)}*(1+${at('assumptions', `${key}Growth`, p)})`)) })
  }
  I.push({ key: 'ebitda', label: 'EBITDA', total: true, format: MONEY, cell: (p) => F([at('is', 'grossProfit', p), ...opexKeys.map((k) => at('is', k, p))].join('+')) })
  I.push({ key: 'da', label: 'Depreciation and amortisation', format: MONEY, cell: split((p) => F(`-${at('assumptions', 'histDa', p)}`), (p) => F(`-${at('schedules', 'depreciation', p)}`)) })
  I.push({ key: 'ebit', label: 'EBIT', total: true, format: MONEY, cell: (p) => F(`${at('is', 'ebitda', p)}+${at('is', 'da', p)}`) })
  if (hasDebt) I.push({ key: 'interest', label: 'Interest expense', format: MONEY, cell: split((p) => F(`-${at('assumptions', 'histInterest', p)}`), (p) => F(`-${at('schedules', 'interest', p)}`)) })
  I.push({ key: 'pretax', label: 'Pre-tax income', total: true, format: MONEY, cell: (p) => F(hasDebt ? `${at('is', 'ebit', p)}+${at('is', 'interest', p)}` : at('is', 'ebit', p)) })
  I.push({ key: 'tax', label: 'Income tax', format: MONEY, cell: split((p) => F(`-${at('assumptions', 'histTax', p)}`), (p) => F(`-MAX(0,${at('is', 'pretax', p)})*${at('assumptions', 'taxRate', p)}`)) })
  I.push({ key: 'netIncome', label: 'Net income', total: true, format: MONEY, cell: (p) => F(`${at('is', 'pretax', p)}+${at('is', 'tax', p)}`) })

  // ================================================================ Schedules
  const S = defs.schedules
  if (pxv) {
    S.push({ label: 'Revenue build', heading: true })
    S.push({ key: 'units', label: 'Units sold', format: '#,##0.0', cell: split((p) => F(at('assumptions', 'histUnits', p)), (p) => F(`${at('schedules', 'units', p - 1)}*(1+${at('assumptions', 'volumeGrowth', p)})`)) })
    S.push({ key: 'price', label: 'Price per unit', format: '#,##0.00', cell: split((p) => F(at('assumptions', 'histPrice', p)), (p) => F(`${at('schedules', 'price', p - 1)}*(1+${at('assumptions', 'priceGrowth', p)})`)) })
    S.push({ key: 'revenue', label: 'Revenue', total: true, format: MONEY, cell: (p) => F(`${at('schedules', 'units', p)}*${at('schedules', 'price', p)}`) })
    S.push({})
  }
  S.push({ label: 'PP&E', heading: true })
  S.push({ key: 'ppeOpening', label: 'Opening PP&E, net', format: MONEY, cell: split(null, (p) => F(at('schedules', 'ppeClosing', p - 1))) })
  S.push({ key: 'capex', label: 'Capex', format: MONEY, cell: split(null, (p) => F(`${at('is', 'revenue', p)}*${at('assumptions', 'capexPercent', p)}`)) })
  if (o.depreciation.method === 'percent-opening') {
    S.push({ key: 'depreciation', label: 'Depreciation', format: MONEY, cell: split(null, (p) => F(`${at('schedules', 'ppeOpening', p)}*${at('assumptions', 'depreciationRate', p)}*${days(p)}/${DIY}`)) })
  } else {
    S.push({ key: 'depreciation', label: 'Depreciation (straight line on cost, never more than the net book value)', format: MONEY, cell: split(null, (p) => F(`MIN(${at('schedules', 'ppeOpening', p)}+${at('schedules', 'capex', p)},${at('schedules', 'ppeCost', p)}/${at('assumptions', 'usefulLife', p)}*${days(p)}/${DIY})`)) })
  }
  S.push({ key: 'ppeClosing', label: 'Closing PP&E, net', total: true, format: MONEY, cell: split((p) => F(at('assumptions', 'histPpe', p)), (p) => F(`${at('schedules', 'ppeOpening', p)}+${at('schedules', 'capex', p)}-${at('schedules', 'depreciation', p)}`)) })
  if (o.depreciation.method === 'straight-line') {
    S.push({ key: 'ppeCost', label: 'Depreciable cost (net PP&E at the last actual, plus capex since)', format: MONEY, cell: split((p) => F(at('schedules', 'ppeClosing', p)), (p) => F(`${at('schedules', 'ppeCost', p - 1)}+${at('schedules', 'capex', p)}`)) })
  }
  S.push({})
  S.push({ label: 'Working capital', heading: true, note: 'Days-based: balance = flow in the period × days ÷ days in the period.' })
  S.push({ key: 'ar', label: 'Accounts receivable', format: MONEY, cell: split((p) => F(at('assumptions', 'histAr', p)), (p) => F(`${at('is', 'revenue', p)}*${at('assumptions', 'dso', p)}/${days(p)}`)) })
  S.push({ key: 'inventory', label: 'Inventory', format: MONEY, cell: split((p) => F(at('assumptions', 'histInventory', p)), (p) => F(`-${at('is', 'cogs', p)}*${at('assumptions', 'dio', p)}/${days(p)}`)) })
  S.push({ key: 'ap', label: 'Accounts payable', format: MONEY, cell: split((p) => F(at('assumptions', 'histAp', p)), (p) => F(`-${at('is', 'cogs', p)}*${at('assumptions', 'dpo', p)}/${days(p)}`)) })
  S.push({ key: 'nwc', label: 'Net working capital', total: true, format: MONEY, cell: (p) => F(`${at('schedules', 'ar', p)}+${at('schedules', 'inventory', p)}-${at('schedules', 'ap', p)}`) })
  S.push({})
  if (hasDebt) {
    S.push({ label: 'Debt (term loan)', heading: true, note: o.debt.basis === 'average' ? 'Interest on the average balance: no circular reference here, because repayments are scheduled, not swept from cash.' : undefined })
    S.push({ key: 'debtOpening', label: 'Opening debt', format: MONEY, cell: split(null, (p) => F(at('schedules', 'debtClosing', p - 1))) })
    S.push({ key: 'drawdowns', label: 'Drawdowns', format: MONEY, cell: split(null, (p) => F(at('assumptions', 'newBorrowing', p))) })
    S.push({ key: 'repayments', label: 'Repayments', format: MONEY, cell: split(null, (p) => F(`-MIN(${at('schedules', 'debtOpening', p)}+${at('schedules', 'drawdowns', p)},${at('assumptions', 'repayment', p)})`)) })
    S.push({ key: 'debtClosing', label: 'Closing debt', total: true, format: MONEY, cell: split((p) => F(at('assumptions', 'histDebt', p)), (p) => F(`${at('schedules', 'debtOpening', p)}+${at('schedules', 'drawdowns', p)}+${at('schedules', 'repayments', p)}`)) })
    S.push({ key: 'interest', label: 'Interest expense', format: MONEY, cell: split(null, o.debt.basis === 'average'
      ? (p) => F(`AVERAGE(${at('schedules', 'debtOpening', p)},${at('schedules', 'debtClosing', p)})*${at('assumptions', 'interestRate', p)}*${days(p)}/${DIY}`)
      : (p) => F(`${at('schedules', 'debtOpening', p)}*${at('assumptions', 'interestRate', p)}*${days(p)}/${DIY}`)) })
    S.push({})
  }
  S.push({ label: 'Equity', heading: true })
  S.push({ key: 'shareCapitalOpening', label: 'Opening share capital', format: MONEY, cell: split(null, (p) => F(at('schedules', 'shareCapital', p - 1))) })
  S.push({ key: 'shareIssuance', label: 'Share issuance', format: MONEY, cell: split(null, (p) => F(at('assumptions', 'shareIssuance', p))) })
  S.push({ key: 'shareCapital', label: 'Closing share capital', total: true, format: MONEY, cell: split((p) => F(at('assumptions', 'histShareCapital', p)), (p) => F(`${at('schedules', 'shareCapitalOpening', p)}+${at('schedules', 'shareIssuance', p)}`)) })
  S.push({ key: 'reOpening', label: 'Opening retained earnings', format: MONEY, cell: split(null, (p) => F(at('schedules', 'retained', p - 1))) })
  S.push({ key: 'reNetIncome', label: 'Net income', format: MONEY, cell: split(null, (p) => F(at('is', 'netIncome', p))) })
  S.push({ key: 'dividends', label: 'Dividends', format: MONEY, cell: split(null, (p) => F(`-MAX(0,${at('schedules', 'reNetIncome', p)})*${at('assumptions', 'payout', p)}`)) })
  S.push({ key: 'retained', label: 'Closing retained earnings', total: true, format: MONEY, cell: split((p) => F(at('assumptions', 'histRetained', p)), (p) => F(`${at('schedules', 'reOpening', p)}+${at('schedules', 'reNetIncome', p)}+${at('schedules', 'dividends', p)}`)) })
  S.push({})
  S.push({ label: 'Net debt', heading: true })
  S.push({ key: 'netDebt', label: hasDebt ? 'Net debt (debt − cash)' : 'Net debt (− cash; no debt in the model)', total: true, format: MONEY, cell: (p) => F(hasDebt ? `${at('bs', 'debt', p)}-${at('bs', 'cash', p)}` : `-${at('bs', 'cash', p)}`) })

  // ================================================================ BS
  const B = defs.bs
  B.push({ label: 'Assets', heading: true })
  B.push({ key: 'cash', label: 'Cash', format: MONEY, cell: split((p) => F(at('assumptions', 'histCash', p)), (p) => F(at('cf', 'endingCash', p))) })
  B.push({ key: 'ar', label: 'Accounts receivable', format: MONEY, cell: (p) => F(at('schedules', 'ar', p)) })
  B.push({ key: 'inventory', label: 'Inventory', format: MONEY, cell: (p) => F(at('schedules', 'inventory', p)) })
  B.push({ key: 'currentAssets', label: 'Total current assets', total: true, format: MONEY, cell: (p) => F(`SUM(${at('bs', 'cash', p)}:${at('bs', 'inventory', p)})`) })
  B.push({ key: 'ppe', label: 'PP&E, net', format: MONEY, cell: (p) => F(at('schedules', 'ppeClosing', p)) })
  B.push({ key: 'totalAssets', label: 'Total assets', total: true, format: MONEY, cell: (p) => F(`${at('bs', 'currentAssets', p)}+${at('bs', 'ppe', p)}`) })
  B.push({})
  B.push({ label: 'Liabilities', heading: true })
  B.push({ key: 'ap', label: 'Accounts payable', format: MONEY, cell: (p) => F(at('schedules', 'ap', p)) })
  if (hasDebt) B.push({ key: 'debt', label: 'Debt', format: MONEY, cell: (p) => F(at('schedules', 'debtClosing', p)) })
  B.push({ key: 'totalLiabilities', label: 'Total liabilities', total: true, format: MONEY, cell: (p) => F(`SUM(${at('bs', 'ap', p)}:${at('bs', hasDebt ? 'debt' : 'ap', p)})`) })
  B.push({ label: 'Equity', heading: true })
  B.push({ key: 'shareCapital', label: 'Share capital', format: MONEY, cell: (p) => F(at('schedules', 'shareCapital', p)) })
  B.push({ key: 'retained', label: 'Retained earnings', format: MONEY, cell: (p) => F(at('schedules', 'retained', p)) })
  B.push({ key: 'totalEquity', label: 'Total equity', total: true, format: MONEY, cell: (p) => F(`SUM(${at('bs', 'shareCapital', p)}:${at('bs', 'retained', p)})`) })
  B.push({ key: 'totalLiabilitiesEquity', label: 'Total liabilities and equity', total: true, format: MONEY, cell: (p) => F(`${at('bs', 'totalLiabilities', p)}+${at('bs', 'totalEquity', p)}`) })
  B.push({})
  B.push({ label: 'Checks', heading: true, note: 'Both rows should be 0 in every period (red when not).' })
  const masked = (diff: string) => F(`IF(ABS(${diff})<${TOL},0,${diff})`)
  B.push({ key: 'balanceCheck', label: 'Balance check (assets − (liabilities + equity))', format: MONEY, cell: (p) => masked(`${at('bs', 'totalAssets', p)}-${at('bs', 'totalLiabilitiesEquity', p)}`) })
  B.push({ key: 'cashCheck', label: 'Cash check (balance sheet cash − cash flow ending cash)', format: MONEY, cell: afterFirst((p) => masked(`${at('bs', 'cash', p)}-${at('cf', 'endingCash', p)}`)) })

  // ================================================================ CF (indirect); the first period has no opening balance sheet
  const C = defs.cf
  C.push({ label: 'Operating activities', heading: true, note: 'The first period has no cash flow: there is no balance sheet before it.' })
  C.push({ key: 'netIncome', label: 'Net income', format: MONEY, cell: afterFirst((p) => F(at('is', 'netIncome', p))) })
  C.push({ key: 'da', label: 'Depreciation and amortisation', format: MONEY, cell: afterFirst((p) => F(`-${at('is', 'da', p)}`)) })
  C.push({ key: 'changeAr', label: '(Increase) / decrease in receivables', format: MONEY, cell: afterFirst((p) => F(`${at('bs', 'ar', p - 1)}-${at('bs', 'ar', p)}`)) })
  C.push({ key: 'changeInventory', label: '(Increase) / decrease in inventory', format: MONEY, cell: afterFirst((p) => F(`${at('bs', 'inventory', p - 1)}-${at('bs', 'inventory', p)}`)) })
  C.push({ key: 'changeAp', label: 'Increase / (decrease) in payables', format: MONEY, cell: afterFirst((p) => F(`${at('bs', 'ap', p)}-${at('bs', 'ap', p - 1)}`)) })
  C.push({ key: 'operating', label: 'Cash from operating activities', total: true, format: MONEY, cell: afterFirst((p) => F(`SUM(${at('cf', 'netIncome', p)}:${at('cf', 'changeAp', p)})`)) })
  C.push({ label: 'Investing activities', heading: true })
  C.push({ key: 'capex', label: 'Capital expenditure', format: MONEY, cell: afterFirst(split(
    // Actual: capex implied by the PP&E balances and depreciation.
    (p) => F(`${at('bs', 'ppe', p - 1)}-${at('bs', 'ppe', p)}+${at('is', 'da', p)}`),
    (p) => F(`-${at('schedules', 'capex', p)}`),
  )) })
  C.push({ key: 'investing', label: 'Cash from investing activities', total: true, format: MONEY, cell: afterFirst((p) => F(`SUM(${at('cf', 'capex', p)}:${at('cf', 'capex', p)})`)) })
  C.push({ label: 'Financing activities', heading: true })
  if (hasDebt) {
    C.push({ key: 'debtFlow', label: 'Debt drawn / (repaid)', format: MONEY, cell: afterFirst(split(
      (p) => F(`${at('bs', 'debt', p)}-${at('bs', 'debt', p - 1)}`),
      (p) => F(`${at('schedules', 'drawdowns', p)}+${at('schedules', 'repayments', p)}`),
    )) })
  }
  C.push({ key: 'shareIssuance', label: 'Share issuance', format: MONEY, cell: afterFirst(split(
    (p) => F(`${at('bs', 'shareCapital', p)}-${at('bs', 'shareCapital', p - 1)}`),
    (p) => F(at('schedules', 'shareIssuance', p)),
  )) })
  C.push({ key: 'dividends', label: 'Dividends paid', format: MONEY, cell: afterFirst(split(
    // Actual: whatever retained earnings did not keep of net income.
    (p) => F(`${at('bs', 'retained', p)}-${at('bs', 'retained', p - 1)}-${at('is', 'netIncome', p)}`),
    (p) => F(at('schedules', 'dividends', p)),
  )) })
  C.push({ key: 'financing', label: 'Cash from financing activities', total: true, format: MONEY, cell: afterFirst((p) => F(`SUM(${at('cf', hasDebt ? 'debtFlow' : 'shareIssuance', p)}:${at('cf', 'dividends', p)})`)) })
  C.push({})
  C.push({ key: 'netChange', label: 'Net change in cash', total: true, format: MONEY, cell: afterFirst((p) => F(`${at('cf', 'operating', p)}+${at('cf', 'investing', p)}+${at('cf', 'financing', p)}`)) })
  C.push({ key: 'openingCash', label: 'Opening cash', format: MONEY, cell: afterFirst((p) => F(at('bs', 'cash', p - 1))) })
  C.push({ key: 'endingCash', label: 'Ending cash', total: true, format: MONEY, cell: afterFirst((p) => F(`${at('cf', 'openingCash', p)}+${at('cf', 'netChange', p)}`)) })
  C.push({})
  C.push({ key: 'fcf', label: 'Free cash flow (operating cash flow + capex)', total: true, format: MONEY, cell: afterFirst((p) => F(`${at('cf', 'operating', p)}+${at('cf', 'capex', p)}`)) })

  // ---- header rows of each sheet and the first model row
  const linkHeader = ctx.newTimelineRow === null
  const firstRow: Record<SheetKey, number> = {
    assumptions: ctx.newTimelineRow !== null ? ctx.newTimelineRow + 8 : 7,
    is: 7, bs: 7, cf: 7, schedules: 7,
  }
  for (const key of SHEET_KEYS) {
    let row = firstRow[key]
    for (const def of defs[key]) {
      if (def.key) {
        if (rows[key][def.key] !== undefined) throw new Error(`three-statement plan: ${key}.${def.key} twice`)
        rows[key][def.key] = row
      }
      row++
    }
  }

  // ---- cells
  const titles: Record<SheetKey, string> = {
    assumptions: 'Assumptions', is: 'Income statement', bs: 'Balance sheet', cf: 'Cash flow statement', schedules: 'Schedules',
  }
  let formulaCount = 0
  const lastColumn = columns[n - 1]
  const sheets: PlannedSheet[] = SHEET_KEYS.map((key) => {
    current = key
    const cells: PlannedSheet['cells'] = {}
    const put = (row: number, column: number, cell: ICellData) => {
      ;(cells[row] ??= {})[column] = cell
    }
    const label = ctx.labelColumn
    put(0, label, { v: `${o.companyName.trim()} — ${titles[key]}`, t: 1, s: styled('title') })
    put(1, label, { v: `${unitLabel}${key === 'assumptions' ? '. Blue cells are inputs, black cells formulas, green cells links to other sheets.' : ''}`, t: 1, s: styled('note') })
    if (key !== 'assumptions' || linkHeader) {
      const headerRef = (row: number, p: number) => {
        const address = `${L(p)}$${row + 1}`
        return `${quoteSheet(ctx.header.sheetName)}!${address}`
      }
      const lines: Array<[string, number, string | undefined]> = [['Period ending', ctx.header.endRow, FMT.date], ['Fiscal year', ctx.header.fyRow, '"FY"0'], ['A/F', ctx.header.afRow, undefined]]
      lines.forEach(([text, headerRow, format], i) => {
        put(3 + i, label, { v: text, t: 1, s: styled('header') })
        for (let p = 0; p < n; p++) {
          put(3 + i, columns[p], { f: `=${headerRef(headerRow, p)}`, s: { ...styled('link', format, true), ht: 3 } })
          formulaCount++
        }
      })
    }
    let row = firstRow[key]
    for (const def of defs[key]) {
      if (def.label !== undefined) {
        put(row, label, { v: def.label, t: 1, s: styled('label', undefined, !!(def.heading || def.bold || def.total), !!def.total) })
      }
      if (def.cell) {
        for (let p = 0; p < n; p++) {
          const spec = def.cell(p)
          if (!spec) {
            if (def.total) put(row, columns[p], { s: styled('label', undefined, false, true) })
            continue
          }
          if ('f' in spec) {
            put(row, columns[p], { f: `=${spec.f}`, s: styled(readsOtherSheet(spec.f) ? 'link' : 'formula', def.format, !!def.total, !!def.total) })
            formulaCount++
          } else {
            put(row, columns[p], spec.input === null ? { s: styled('input', def.format) } : { v: spec.input, t: 2, s: styled('input', def.format) })
          }
        }
      }
      if (def.note) put(row, lastColumn + 2, { v: def.note, t: 1, s: styled('note') })
      row++
    }
    const widths: Record<number, number> = { [label]: 300 }
    for (const c of columns) widths[c] = 92
    widths[lastColumn + 1] = 24
    const headerBottom = key === 'assumptions' && !linkHeader ? ctx.newTimelineRow! + 7 : 6
    return {
      key,
      name: ctx.sheetNames[key],
      cells,
      widths,
      freeze: { rows: headerBottom, columns: label + 1 },
      rowCount: Math.max(200, row + 40),
      columnCount: Math.max(26, lastColumn + 12),
    }
  })

  // ---- names, checks, tests
  const rowRef = (sheet: SheetKey, key: string, from = 0) =>
    `${quoteSheet(ctx.sheetNames[sheet])}!$${L(from)}$${rows[sheet][key] + 1}:$${L(n - 1)}$${rows[sheet][key] + 1}`
  const cellRef = (sheet: SheetKey, key: string, p: number) => `${quoteSheet(ctx.sheetNames[sheet])}!$${L(p)}$${rows[sheet][key] + 1}`
  const names: PlannedName[] = [
    { key: 'revenue', name: ctx.names.revenue, ref: rowRef('is', 'revenue'), comment: 'Revenue, every period (three-statement model)' },
    { key: 'ebitda', name: ctx.names.ebitda, ref: rowRef('is', 'ebitda'), comment: 'EBITDA, every period (three-statement model)' },
    { key: 'netIncome', name: ctx.names.netIncome, ref: rowRef('is', 'netIncome'), comment: 'Net income, every period (three-statement model)' },
    { key: 'fcf', name: ctx.names.fcf, ref: rowRef('cf', 'fcf', 1), comment: 'Free cash flow, every period after the first (three-statement model)' },
    { key: 'netDebt', name: ctx.names.netDebt, ref: rowRef('schedules', 'netDebt'), comment: 'Net debt, every period (three-statement model)' },
    { key: 'balanceCheck', name: ctx.names.balanceCheck, ref: rowRef('bs', 'balanceCheck'), comment: 'Balance check: 0 when the balance sheet balances' },
    { key: 'cashCheck', name: ctx.names.cashCheck, ref: rowRef('bs', 'cashCheck', 1), comment: 'Cash check: 0 when balance sheet cash is the cash flow’s ending cash' },
    { key: 'daysInYear', name: ctx.names.daysInYear, ref: cellRef('assumptions', 'daysInYear', 0), comment: 'Days in a year (three-statement model)' },
    { key: 'checkTolerance', name: ctx.names.checkTolerance, ref: cellRef('assumptions', 'checkTolerance', 0), comment: 'Check tolerance (three-statement model)' },
  ]
  const a1 = (sheet: SheetKey, key: string, from: number) => `${quoteSheet(ctx.sheetNames[sheet])}!${L(from)}${rows[sheet][key] + 1}:${L(n - 1)}${rows[sheet][key] + 1}`
  const tests: Plan['tests'] = [
    { name: `Balance sheet balances (${ctx.sheetNames.bs})`, range: a1('bs', 'balanceCheck', 0), message: 'Total assets differ from total liabilities and equity.' },
    { name: `Cash ties to the cash flow (${ctx.sheetNames.bs})`, range: a1('bs', 'cashCheck', 1), message: 'Balance sheet cash differs from the cash flow’s ending cash.' },
  ]
  const checkRows: Plan['checkRows'] = [
    { key: 'balanceCheck', row: rows.bs.balanceCheck, startColumn: columns[0], endColumn: lastColumn },
    { key: 'cashCheck', row: rows.bs.cashCheck, startColumn: columns[1] ?? columns[0], endColumn: lastColumn },
  ]

  const scenarioDrivers: ScenarioDriver[] = []
  if (o.scenarioDrivers) {
    for (const [key, base] of keyDrivers(o)) {
      let k = 0
      for (let p = firstForecast; p < n; p++) scenarioDrivers.push({ name: `${base}_F${++k}${ctx.nameSuffix}`, ref: cellRef('assumptions', key, p) })
    }
  }
  return { sheets, names, rows, checkRows, tests, scenarioDrivers, formulaCount }
}

/** The drivers offered as scenario inputs: Assumptions row key → name stem. */
export function keyDrivers(o: Pick<ThreeStatementOptions, 'revenue' | 'sga'>): Array<[string, string]> {
  const out: Array<[string, string]> = o.revenue.method === 'price-volume'
    ? [['volumeGrowth', 'VolumeGrowth'], ['priceGrowth', 'PriceGrowth']]
    : [['revenueGrowth', 'RevenueGrowth']]
  out.push(['cogsPercent', 'COGSPercent'])
  if (o.sga.include) out.push(o.sga.method === 'percent' ? ['sgaPercent', 'SGAPercent'] : ['sgaGrowth', 'SGAGrowth'])
  return out
}

// ------------------------------------------------------------------ example historicals

type ExampleFigures = Record<'units' | 'price' | 'revenue' | 'cogs' | 'sga' | 'rnd' | 'da' | 'interest' | 'tax' | 'cash' | 'ar' | 'inventory' | 'ppe' | 'ap' | 'debt' | 'shareCapital' | 'retained', number[]>

/**
 * Plausible historical figures for the actual periods: revenue of about 1,000 a year growing at
 * the forecast rate, costs at the forecast percentages, balances from the forecast days. Retained
 * earnings is what closes each balance sheet, so every actual period balances (to rounding below
 * the check tolerance). Costs are positive, as a user types them.
 */
function exampleFigures(o: ThreeStatementOptions, periods: Period[], perPeriod: (annual: number) => number): ExampleFigures {
  const k = periods.length
  const out = {} as ExampleFigures
  for (const key of ['units', 'price', 'revenue', 'cogs', 'sga', 'rnd', 'da', 'interest', 'tax', 'cash', 'ar', 'inventory', 'ppe', 'ap', 'debt', 'shareCapital', 'retained'] as const) out[key] = []
  const g = o.revenue.method === 'price-volume' ? (1 + perPeriod(o.revenue.volumeGrowth)) * (1 + perPeriod(o.revenue.priceGrowth)) - 1 : perPeriod(o.revenue.growth)
  const r1 = (x: number) => round(x, 1)
  periods.forEach((period, i) => {
    const yf = period.days / 365
    const back = k - 1 - i
    let revenue = r1(1000 * yf / (1 + g) ** back)
    if (o.revenue.method === 'price-volume') {
      const price = round(10 / (1 + perPeriod(o.revenue.priceGrowth)) ** back, 2)
      const units = r1(revenue / price)
      out.price[i] = price
      out.units[i] = units
      revenue = units * price
    }
    out.revenue[i] = revenue
    const cogs = r1(revenue * o.cogsPercent)
    const opex = (line: ThreeStatementOptions['sga'], base: number) => (!line.include ? 0 : r1(line.method === 'percent' ? revenue * line.value : base * yf / (1 + perPeriod(line.value)) ** back))
    const sga = opex(o.sga, 150)
    const rnd = opex(o.rnd, 50)
    const ppe = r1(500 / (1 + g) ** back)
    const da = r1(o.depreciation.method === 'percent-opening' ? ppe * o.depreciation.rate * yf : ppe / o.depreciation.years * yf)
    const debt = o.debt.include ? r1(o.debt.opening) : 0
    const interest = r1(debt * o.debt.rate * yf)
    const pretax = revenue - cogs - sga - rnd - da - interest
    const tax = r1(Math.max(0, pretax) * o.taxRate)
    const ar = r1(revenue * o.workingCapital.dso / period.days)
    const inventory = r1(cogs * o.workingCapital.dio / period.days)
    const ap = r1(cogs * o.workingCapital.dpo / period.days)
    const cash = r1(100 + 20 * i)
    const shareCapital = 200
    const retained = r1(cash + ar + inventory + ppe - ap - debt - shareCapital)
    out.cogs[i] = cogs
    out.sga[i] = sga
    out.rnd[i] = rnd
    out.da[i] = da
    out.interest[i] = interest
    out.tax[i] = tax
    out.cash[i] = cash
    out.ar[i] = ar
    out.inventory[i] = inventory
    out.ppe[i] = ppe
    out.ap[i] = ap
    out.debt[i] = debt
    out.shareCapital[i] = shareCapital
    out.retained[i] = retained
  })
  return out
}
