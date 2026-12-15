/**
 * DCF valuation builder (Finance › Build Model › DCF…, and the Templates entry): unlevered free
 * cash flow on a timeline — from its own drivers (standalone) or linked to a three-statement
 * model's rows — a WACC build-up with CAPM() and WACC(), discounting with a live mid-year switch
 * and stub periods (discount times from the timeline's dates or period counts), terminal value by
 * Gordon growth AND an exit multiple with cross-checks, the EV → equity bridge, value per share, a
 * football-field summary, checks, two sensitivity grids (WACC × g, WACC × exit multiple; values
 * computed by the scenarios' grid API) and an "Audit this model" button — all written into the
 * open workbook as ONE undo step ("Build DCF valuation").
 *
 * The layout is pure (`planDcf`); `buildDcf` resolves the timeline and free names and writes it
 * with ./valuation-kit.ts. The rows, names and timeline it returns are the API (README).
 */
import type { FUniver } from '@univerjs/presets'
import { columnLabel } from '../../audit/formula/parse'
import { quoteSheet } from '../../refs/mover'
import { getTimeline, listTimelines, resolveTimeline, type ResolvedTimeline } from '../timeline/api'
import { byName, MONTHS_PER_PERIOD, type Periodicity, type TimelineInput } from '../timeline/model'
import { computePeriods, dayOf, isoOf, type Period, serialOf } from '../timeline/periods'
import { type LinkedModel, modelUnits } from './linked-model'
import {
  a1, type Cells, DATE, F, FACTOR, freeNames, headerCell, type HeaderRef, headerRows, I, injectorOf, isFiniteNumber, MONEY, MULT, newSheetId, PCT, PCT2,
  PER_SHARE, type PlannedGrid, type PlannedName, rangeProblem, renderRows, RowPlan, type Spec, styled, T, type ValuationPlan, workbookOf,
  type WriteDependencies, writeValuationPlan, YEARS, gridValuesRange,
} from './valuation-kit'

export const DCF_LABEL = 'Build DCF valuation'

export { dcfInfo } from './valuation-info'

// ------------------------------------------------------------------ options

export interface DcfOptions {
  unitId?: string
  companyName: string
  currency: string
  units: 'thousands' | 'millions'
  /** Own drivers on a new timeline (one base period, then the forecast), or a three-statement model's rows. */
  source:
    | { kind: 'standalone'; firstPeriodStart: string; periodicity: Periodicity; fiscalYearEndMonth: number; forecastPeriods: number }
    | { kind: 'linked'; model: LinkedModel }
  /** Standalone drivers (annual rates; per-period rates are the same for yearly periods). */
  drivers: { baseRevenue: number; growth: number; ebitdaMargin: number; daPercent: number; capexPercent: number; nwcPercent: number; taxRate: number }
  /** ISO date; default the end of the last actual (base) period. A date inside a forecast period makes it a stub. */
  valuationDate?: string
  midYear: boolean
  /** Discount times from the timeline's dates (days ÷ days in a year) or from period counts (stubs pro rata). */
  discounting: 'periods' | 'dates'
  wacc: {
    riskFree: number
    beta: number
    equityRiskPremium: number
    preTaxCostOfDebt: number
    taxRate: number
    weights: 'target' | 'market'
    /** Target D / (D + E). */
    targetDebtWeight: number
    /** Market values (weights = market). */
    equityValue: number
    debtValue: number
  }
  terminal: { growth: number; exitMultiple: number }
  /** Net debt typed in, or (linked) the model's net debt at the base period. */
  bridge: { netDebt: number | 'model'; minorities: number; associates: number; shares: number }
  /** Terminal value above this share of EV fails the check. */
  tvShareLimit: number
  /** Compute the two sensitivity grids (values). */
  sensitivity: boolean
}

export function defaultDcfOptions(today = new Date()): DcfOptions {
  return {
    companyName: 'Company',
    currency: 'USD',
    units: 'millions',
    source: { kind: 'standalone', firstPeriodStart: `${today.getFullYear() - 1}-01-01`, periodicity: 'year', fiscalYearEndMonth: 12, forecastPeriods: 5 },
    drivers: { baseRevenue: 1000, growth: 0.06, ebitdaMargin: 0.22, daPercent: 0.04, capexPercent: 0.05, nwcPercent: 0.12, taxRate: 0.25 },
    midYear: true,
    discounting: 'periods',
    wacc: { riskFree: 0.0425, beta: 1.1, equityRiskPremium: 0.055, preTaxCostOfDebt: 0.06, taxRate: 0.25, weights: 'target', targetDebtWeight: 0.3, equityValue: 3000, debtValue: 1000 },
    terminal: { growth: 0.025, exitMultiple: 10 },
    bridge: { netDebt: 500, minorities: 40, associates: 25, shares: 100 },
    tvShareLimit: 0.85,
    sensitivity: true,
  }
}

/** The WACC the options give (for the grids' ranges and the dialog's preview). */
export function waccOf(o: DcfOptions): number {
  const w = o.wacc
  const ke = w.riskFree + w.beta * w.equityRiskPremium
  const kd = w.preTaxCostOfDebt * (1 - w.taxRate)
  const d = w.weights === 'target' ? w.targetDebtWeight : w.debtValue / (w.debtValue + w.equityValue)
  return (1 - d) * ke + d * kd
}

/** Why the options cannot be built, in words; null when they can. */
export function dcfOptionsProblem(o: DcfOptions): string | null {
  if (!o.companyName.trim()) return 'Enter the company name.'
  if (o.companyName.length > 80) return 'The company name can be at most 80 characters.'
  if (!/^[A-Za-z]{3}$/.test(o.currency.trim())) return 'Enter the currency as a three-letter code, such as USD.'
  if (o.source.kind === 'standalone') {
    const s = o.source
    if (dayOf(s.firstPeriodStart) === null) return 'Enter the base period’s start date.'
    if (!Number.isInteger(s.forecastPeriods) || s.forecastPeriods < 1 || s.forecastPeriods > 120) return 'Forecast 1 to 120 periods.'
    const d = o.drivers
    const problem = rangeProblem(d.baseRevenue, 'Base-period revenue', 0, 1e12, false)
      ?? rangeProblem(d.growth, 'Revenue growth', -0.99, 10)
      ?? rangeProblem(d.ebitdaMargin, 'The EBITDA margin', -10, 1)
      ?? rangeProblem(d.daPercent, 'D&A', 0, 10)
      ?? rangeProblem(d.capexPercent, 'Capex', 0, 10)
      ?? rangeProblem(d.nwcPercent, 'Net working capital', -10, 10)
      ?? rangeProblem(d.taxRate, 'The tax rate', 0, 1)
    if (problem) return problem
  } else if (!o.source.model) return 'Choose the three-statement model to link to.'
  if (o.valuationDate !== undefined && o.valuationDate !== '' && dayOf(o.valuationDate) === null) return 'The valuation date is not a date.'
  const w = o.wacc
  const problem = rangeProblem(w.riskFree, 'The risk-free rate', -0.05, 0.5)
    ?? rangeProblem(w.beta, 'Beta', -5, 10, false)
    ?? rangeProblem(w.equityRiskPremium, 'The equity risk premium', 0, 0.5)
    ?? rangeProblem(w.preTaxCostOfDebt, 'The cost of debt', 0, 1)
    ?? rangeProblem(w.taxRate, 'The tax rate for the debt shield', 0, 1)
    ?? (w.weights === 'target' ? rangeProblem(w.targetDebtWeight, 'The target debt weight', 0, 0.99)
      : rangeProblem(w.equityValue, 'The market value of equity', 0.000001, 1e13, false) ?? rangeProblem(w.debtValue, 'The market value of debt', 0, 1e13, false))
    ?? rangeProblem(o.terminal.growth, 'Terminal growth', -0.5, 0.5)
    ?? rangeProblem(o.terminal.exitMultiple, 'The exit multiple', 0, 1000, false)
    ?? (o.bridge.netDebt === 'model' ? null : rangeProblem(o.bridge.netDebt, 'Net debt', -1e13, 1e13, false))
    ?? rangeProblem(o.bridge.minorities, 'Non-controlling interests', -1e13, 1e13, false)
    ?? rangeProblem(o.bridge.associates, 'Investments in associates', -1e13, 1e13, false)
    ?? rangeProblem(o.bridge.shares, 'Diluted shares', 0.000001, 1e13, false)
    ?? rangeProblem(o.tvShareLimit, 'The terminal value share limit', 0, 1)
  if (problem) return problem
  if (o.bridge.netDebt === 'model' && o.source.kind !== 'linked') return 'Net debt can come from a model only when the DCF is linked to one.'
  if (waccOf(o) <= o.terminal.growth) return `The WACC (${(waccOf(o) * 100).toFixed(2)}%) must be above terminal growth (${(o.terminal.growth * 100).toFixed(2)}%): the Gordon value would be negative or infinite.`
  return null
}

// ------------------------------------------------------------------ the plan

export const DCF_NAME_KEYS = [
  'wacc', 'costOfEquity', 'terminalGrowth', 'exitMultiple', 'midYear', 'valuationDate', 'ev', 'evExit', 'equityValue', 'equityValueExit',
  'valuePerShare', 'valuePerShareExit', 'tvShare', 'fcf',
] as const
export type DcfNameKey = typeof DCF_NAME_KEYS[number]
const BASE_NAMES: Record<DcfNameKey, string> = {
  wacc: 'DCF_WACC', costOfEquity: 'DCF_CostOfEquity', terminalGrowth: 'DCF_TerminalGrowth', exitMultiple: 'DCF_ExitMultiple', midYear: 'DCF_MidYear',
  valuationDate: 'DCF_ValuationDate', ev: 'DCF_EV', evExit: 'DCF_EV_Exit', equityValue: 'DCF_EquityValue', equityValueExit: 'DCF_EquityValue_Exit',
  valuePerShare: 'DCF_ValuePerShare', valuePerShareExit: 'DCF_ValuePerShare_Exit', tvShare: 'DCF_TVShare', fcf: 'DCF_FCF',
}

export interface DcfPlanContext {
  sheetName: string
  periods: Period[]
  periodicity: Periodicity
  columns: number[]
  labelColumn: number
  header: HeaderRef
  /** Row of a new timeline's header block on the DCF sheet (null: the timeline is elsewhere; header lines are linked). */
  newTimelineRow: number | null
  names: Record<DcfNameKey, string>
}

export interface DcfPlan extends ValuationPlan {
  rows: Record<string, number>
  /** Column of the value column and of the exit-multiple column in the valuation block. */
  valueColumn: number
  base: number
  forecast: number[]
}

const ANNUAL = 'a year'

export function planDcf(o: DcfOptions, ctx: DcfPlanContext): DcfPlan {
  const { periods, columns } = ctx
  const n = periods.length
  const base = periods.map((p) => p.actual).lastIndexOf(true)
  if (base < 0) throw new Error('The timeline needs an actual (base) period before the forecast: its end is the valuation date.')
  if (base === n - 1) throw new Error('The timeline needs at least one forecast period after the base period.')
  if (periods.slice(base + 1).some((p) => p.actual)) throw new Error('The timeline’s actual periods must come before its forecast periods.')
  const forecast = periods.map((_, i) => i).filter((i) => i > base)
  const last = n - 1
  const months = MONTHS_PER_PERIOD[ctx.periodicity]
  const linked = o.source.kind === 'linked' ? o.source.model : null
  const L = (p: number) => columnLabel(columns[p])
  const V = ctx.newTimelineRow !== null ? columns[0] : columns[0]
  const firstRow = ctx.newTimelineRow !== null ? ctx.newTimelineRow + 8 : 7
  const plan = new RowPlan(ctx.sheetName, firstRow)
  const N = ctx.names

  /** Relative A1 of a line in period p (same sheet). */
  const at = (key: string, p: number) => `${L(p)}${plan.row(key) + 1}`
  /** Absolute A1 of a line in period p. */
  const abs = (key: string, p: number) => a1(plan.row(key), columns[p])
  /** Absolute A1 of a scalar (value column, or `i` columns to its right). */
  const v = (key: string, i = 0) => a1(plan.row(key), V + i)
  const hdr = (key: 'Start' | 'End' | 'Days', p: number) => headerCell(ctx.header, key, columns[p])
  const model = (line: keyof LinkedModel['lines'], p: number) => {
    const { sheet, row } = linked!.lines[line]
    return `${quoteSheet(linked!.sheets[sheet])}!${L(p)}${row + 1}`
  }
  const fc = (make: (p: number) => Spec) => (p: number) => (p > base ? make(p) : null)
  const bf = (b: Spec | null, make: (p: number) => Spec) => (p: number) => (p === base ? b : p > base ? make(p) : null)

  // ================================================================ settings
  plan.add({ label: 'Valuation settings', heading: true })
  const valuationDay = o.valuationDate ? dayOf(o.valuationDate) : null
  plan.add({ key: 'valuationDate', label: 'Valuation date', format: DATE, value: I(serialOf(valuationDay ?? periods[base].end)), note: 'Default: the end of the base period. A date inside a forecast period makes it a stub: only the rest of that period is counted.' })
  plan.add({ key: 'midYear', label: 'Mid-year convention (1 = on, 0 = off)', format: '0', value: I(o.midYear ? 1 : 0), note: 'On: each period’s cash flow is discounted from the middle of the period (Gordon terminal value too); the exit-multiple value from the period end.' })
  plan.add({ key: 'months', label: 'Months in a period', format: '0', value: I(months) })
  if (o.discounting === 'dates') plan.add({ key: 'daysInYear', label: 'Days in a year (discount times from dates)', format: '0.00', value: I(365.25) })
  plan.add({ key: 'perYear', label: 'Periods a year (annualises the final period for the terminal value)', format: '0.00', value: I(12 / months) })
  plan.blank()

  // ================================================================ WACC
  const w = o.wacc
  plan.add({ label: 'Cost of capital (WACC)', heading: true })
  plan.add({ key: 'riskFree', label: 'Risk-free rate', format: PCT2, value: I(w.riskFree) })
  plan.add({ key: 'beta', label: 'Levered beta', format: '0.00', value: I(w.beta) })
  plan.add({ key: 'erp', label: 'Equity risk premium', format: PCT2, value: I(w.equityRiskPremium) })
  plan.add({ key: 'costOfEquity', label: 'Cost of equity (CAPM: risk-free + beta × premium)', format: PCT2, value: F(`CAPM(${v('riskFree')},${v('beta')},${v('erp')})`) })
  plan.add({ key: 'preTaxDebt', label: 'Pre-tax cost of debt', format: PCT2, value: I(w.preTaxCostOfDebt) })
  plan.add({ key: 'shieldTax', label: 'Tax rate for the debt tax shield', format: PCT, value: I(w.taxRate) })
  plan.add({ key: 'afterTaxDebt', label: 'After-tax cost of debt', format: PCT2, value: F(`${v('preTaxDebt')}*(1-${v('shieldTax')})`) })
  if (w.weights === 'target') {
    plan.add({ key: 'debtWeight', label: 'Target debt / (debt + equity)', format: PCT, value: I(w.targetDebtWeight) })
    plan.add({ key: 'equityWeight', label: 'Equity / (debt + equity)', format: PCT, value: F(`1-${v('debtWeight')}`) })
    plan.add({ key: 'wacc', label: 'WACC', bold: true, format: PCT2, value: F(`WACC(${v('equityWeight')},${v('debtWeight')},${v('costOfEquity')},${v('preTaxDebt')},${v('shieldTax')})`) })
  } else {
    plan.add({ key: 'equityMarket', label: 'Market value of equity', format: MONEY, value: I(w.equityValue) })
    plan.add({ key: 'debtMarket', label: 'Market value of debt', format: MONEY, value: I(w.debtValue) })
    plan.add({ key: 'debtWeight', label: 'Debt / (debt + equity), at market values', format: PCT, value: F(`${v('debtMarket')}/(${v('debtMarket')}+${v('equityMarket')})`) })
    plan.add({ key: 'wacc', label: 'WACC', bold: true, format: PCT2, value: F(`WACC(${v('equityMarket')},${v('debtMarket')},${v('costOfEquity')},${v('preTaxDebt')},${v('shieldTax')})`) })
  }
  plan.blank()

  // ================================================================ drivers (standalone)
  if (!linked) {
    const d = o.drivers
    plan.add({ label: 'Forecast drivers', heading: true, note: 'Blue cells, one per forecast period: change any period.' })
    const driver = (key: string, label: string, value: number, format = PCT) => plan.add({ key, label, format, cell: fc(() => I(value)) })
    driver('growth', `Revenue growth (per period)`, round((1 + d.growth) ** (months / 12) - 1, 8), PCT2)
    driver('margin', 'EBITDA margin (% of revenue)', d.ebitdaMargin)
    driver('daPct', 'D&A (% of revenue)', d.daPercent)
    driver('capexPct', 'Capex (% of revenue)', d.capexPercent)
    driver('nwcPct', 'Net working capital (% of revenue)', d.nwcPercent)
    driver('taxRate', 'Tax rate on EBIT', d.taxRate)
    plan.blank()
  }

  // ================================================================ free cash flow
  plan.add({ label: linked ? `Unlevered free cash flow (linked to ${linked.sheets.is} and ${linked.sheets.cf})` : 'Unlevered free cash flow', heading: true, note: linked ? 'Green cells read the three-statement model: change its drivers there.' : undefined })
  if (linked) {
    plan.add({ key: 'revenue', label: 'Revenue', format: MONEY, cell: bf(F(model('revenue', base)), (p) => F(model('revenue', p))) })
    plan.add({ key: 'ebitda', label: 'EBITDA', format: MONEY, bold: true, cell: bf(F(model('ebitda', base)), (p) => F(model('ebitda', p))) })
    plan.add({ key: 'da', label: 'Depreciation and amortisation', format: MONEY, cell: fc((p) => F(model('da', p))) })
    plan.add({ key: 'ebit', label: 'EBIT', total: true, format: MONEY, cell: fc((p) => F(`${at('ebitda', p)}+${at('da', p)}`)) })
    plan.add({ key: 'taxRate', label: 'Tax rate on EBIT (the model’s)', format: PCT, cell: fc((p) => F(model('taxRate', p))) })
  } else {
    plan.add({ key: 'revenue', label: 'Revenue', format: MONEY, cell: bf(I(o.drivers.baseRevenue), (p) => F(`${at('revenue', p - 1)}*(1+${at('growth', p)})`)) })
    plan.add({ key: 'ebitda', label: 'EBITDA', format: MONEY, bold: true, cell: fc((p) => F(`${at('revenue', p)}*${at('margin', p)}`)) })
    plan.add({ key: 'da', label: 'Depreciation and amortisation', format: MONEY, cell: fc((p) => F(`-${at('revenue', p)}*${at('daPct', p)}`)) })
    plan.add({ key: 'ebit', label: 'EBIT', total: true, format: MONEY, cell: fc((p) => F(`${at('ebitda', p)}+${at('da', p)}`)) })
  }
  plan.add({ key: 'taxes', label: 'Taxes on EBIT', format: MONEY, cell: fc((p) => F(`-MAX(0,${at('ebit', p)})*${at('taxRate', p)}`)) })
  plan.add({ key: 'nopat', label: 'NOPAT', total: true, format: MONEY, cell: fc((p) => F(`${at('ebit', p)}+${at('taxes', p)}`)) })
  plan.add({ key: 'addBack', label: 'Add back: depreciation and amortisation', format: MONEY, cell: fc((p) => F(`-${at('da', p)}`)) })
  if (linked) {
    plan.add({ key: 'capex', label: 'Capital expenditure', format: MONEY, cell: fc((p) => F(model('capex', p))) })
    plan.add({ key: 'changeNwc', label: '(Increase) / decrease in net working capital', format: MONEY, cell: fc((p) => F(`${model('changeAr', p)}+${model('changeInventory', p)}+${model('changeAp', p)}`)) })
  } else {
    plan.add({ key: 'capex', label: 'Capital expenditure', format: MONEY, cell: fc((p) => F(`-${at('revenue', p)}*${at('capexPct', p)}`)) })
    plan.add({ key: 'nwc', label: 'Net working capital', format: MONEY, cell: bf(I(round(o.drivers.baseRevenue * o.drivers.nwcPercent, 6)), (p) => F(`${at('revenue', p)}*${at('nwcPct', p)}`)) })
    plan.add({ key: 'changeNwc', label: '(Increase) / decrease in net working capital', format: MONEY, cell: fc((p) => F(`${at('nwc', p - 1)}-${at('nwc', p)}`)) })
  }
  plan.add({ key: 'fcf', label: 'Unlevered free cash flow', total: true, format: MONEY, cell: fc((p) => F(`${at('nopat', p)}+${at('addBack', p)}+${at('capex', p)}+${at('changeNwc', p)}`)) })
  plan.blank()

  // ================================================================ discounting
  const VD = N.valuationDate
  const MID = N.midYear
  const WACC = N.wacc
  plan.add({ label: 'Discounting', heading: true, note: o.discounting === 'dates' ? 'Discount times from the timeline’s dates: days after the valuation date ÷ days in a year.' : 'Discount times in periods (a stub period counts pro rata by days), in years.' })
  plan.add({ key: 'share', label: 'Share of the period after the valuation date', format: PCT, cell: fc((p) => F(`MAX(0,MIN(1,(${hdr('End', p)}-MAX(${hdr('Start', p)}-1,${VD}))/${hdr('Days', p)}))`)) })
  plan.add({ key: 'length', label: 'Years counted in the period', format: FACTOR, cell: fc((p) => F(o.discounting === 'dates'
    ? `MAX(0,${hdr('End', p)}-MAX(${hdr('Start', p)}-1,${VD}))/${v('daysInYear')}`
    // A full period is months/12 years; a timeline stub (fewer days than a full period) counts pro rata.
    : `${at('share', p)}*${v('months')}/12*${hdr('Days', p)}/(${hdr('End', p)}+1-EDATE(${hdr('End', p)}+1,-${v('months')}))`)) })
  plan.add({ key: 'tEnd', label: 'Discount time to the period end (years; 0 at the base period)', format: YEARS, cell: bf(I(0), (p) => F(`${at('tEnd', p - 1)}+${at('length', p)}`)) })
  plan.add({ key: 't', label: 'Discount time used (years; mid-period when on)', format: YEARS, cell: fc((p) => F(`${at('tEnd', p)}-IF(${MID}=1,${at('length', p)}/2,0)`)) })
  plan.add({ key: 'df', label: 'Discount factor', format: FACTOR, cell: fc((p) => F(`1/(1+${WACC})^${at('t', p)}`)) })
  plan.add({ key: 'pv', label: 'Present value of free cash flow', format: MONEY, cell: fc((p) => F(`${at('fcf', p)}*${at('share', p)}*${at('df', p)}`)) })
  plan.blank()

  // ================================================================ terminal value
  const G = N.terminalGrowth
  const M = N.exitMultiple
  plan.add({ label: 'Terminal value', heading: true })
  plan.add({ key: 'tg', label: 'Terminal growth rate (Gordon)', format: PCT2, value: I(o.terminal.growth) })
  plan.add({ key: 'multiple', label: 'Exit multiple (EV / EBITDA)', format: MULT, value: I(o.terminal.exitMultiple) })
  plan.add({ key: 'finalFcf', label: `Final-period free cash flow, ${ANNUAL}`, format: MONEY, value: F(`${abs('fcf', last)}*${v('perYear')}`) })
  plan.add({ key: 'finalEbitda', label: `Final-period EBITDA, ${ANNUAL}`, format: MONEY, value: F(`${abs('ebitda', last)}*${v('perYear')}`) })
  plan.add({ key: 'revenueCagr', label: 'Cross-check: revenue CAGR over the forecast', format: PCT2, value: F(`CAGR(${abs('revenue', base)},${abs('revenue', last)},COUNT(${abs('fcf', base + 1)}:${abs('fcf', last)})/${v('perYear')})`) })
  plan.add({ key: 'tvGordon', label: 'Terminal value: Gordon growth (#N/A unless WACC > g)', format: MONEY, value: F(`IF(${WACC}>${G},${v('finalFcf')}*(1+${G})/(${WACC}-${G}),NA())`) })
  plan.add({ key: 'tvExit', label: 'Terminal value: exit multiple', format: MONEY, value: F(`${v('finalEbitda')}*${M}`) })
  plan.add({ key: 'impliedMultiple', label: 'Cross-check: EV / EBITDA implied by the Gordon value', format: MULT, value: F(`IF(${v('finalEbitda')}>0,${v('tvGordon')}/${v('finalEbitda')},"n.m.")`) })
  plan.add({ key: 'impliedGrowth', label: 'Cross-check: perpetual growth implied by the exit multiple', format: PCT2, value: F(`(${v('tvExit')}*${WACC}-${v('finalFcf')})/(${v('tvExit')}+${v('finalFcf')})`) })
  plan.add({ key: 'dfGordon', label: 'Discount factor: Gordon value (final period’s discount time)', format: FACTOR, value: F(`1/(1+${WACC})^${abs('t', last)}`) })
  plan.add({ key: 'dfExit', label: 'Discount factor: exit value (final period end)', format: FACTOR, value: F(`1/(1+${WACC})^${abs('tEnd', last)}`) })
  plan.blank()

  // ================================================================ valuation and the equity bridge
  const pvRange = `${abs('pv', base + 1)}:${abs('pv', last)}`
  const both = (make: (i: 0 | 1) => string) => ({ value: F(make(0)), values: [F(make(1))] })
  plan.add({ key: 'methods', label: 'Enterprise value to equity value', heading: true, value: T('Perpetuity growth', true), values: [T('Exit multiple', true)] })
  plan.add({ key: 'pvFcf', label: 'Sum of PV of free cash flows', format: MONEY, ...both(() => `SUM(${pvRange})`) })
  plan.add({ key: 'pvTv', label: 'PV of terminal value', format: MONEY, value: F(`${v('tvGordon')}*${v('dfGordon')}`), values: [F(`${v('tvExit')}*${v('dfExit')}`)] })
  plan.add({ key: 'ev', label: 'Enterprise value', format: MONEY, bold: true, ...both((i) => `${columnLabel(V + i)}${plan.row('pvFcf') + 1}+${columnLabel(V + i)}${plan.row('pvTv') + 1}`) })
  const netDebt: Spec = o.bridge.netDebt === 'model' && linked ? F(`${quoteSheet(linked.sheets.schedules)}!$${L(base)}$${linked.lines.netDebt.row + 1}`) : I(o.bridge.netDebt === 'model' ? 0 : o.bridge.netDebt)
  plan.add({ key: 'netDebt', label: o.bridge.netDebt === 'model' ? 'Less: net debt (the model’s, at the base period)' : 'Less: net debt', format: MONEY, value: netDebt })
  plan.add({ key: 'minorities', label: 'Less: non-controlling interests', format: MONEY, value: I(o.bridge.minorities) })
  plan.add({ key: 'associates', label: 'Add: investments in associates', format: MONEY, value: I(o.bridge.associates) })
  plan.add({ key: 'equity', label: 'Equity value', format: MONEY, bold: true, ...both((i) => `${columnLabel(V + i)}${plan.row('ev') + 1}-${v('netDebt')}-${v('minorities')}+${v('associates')}`) })
  plan.add({ key: 'shares', label: 'Diluted shares outstanding', format: MONEY, value: I(o.bridge.shares) })
  plan.add({ key: 'perShare', label: 'Value per share', format: PER_SHARE, bold: true, ...both((i) => `${columnLabel(V + i)}${plan.row('equity') + 1}/${v('shares')}`) })
  plan.add({ key: 'tvShare', label: 'Terminal value as a share of enterprise value', format: PCT, ...both((i) => `${columnLabel(V + i)}${plan.row('pvTv') + 1}/${columnLabel(V + i)}${plan.row('ev') + 1}`) })
  plan.blank()

  // ================================================================ checks
  plan.add({ label: 'Checks (TRUE when fine; red when not)', heading: true })
  plan.add({ key: 'tvShareLimit', label: 'Terminal value share of EV: warning level', format: PCT, value: I(o.tvShareLimit) })
  plan.add({ key: 'checkWacc', label: 'WACC above terminal growth', value: F(`${WACC}>${G}`) })
  plan.add({ key: 'checkTvShare', label: 'Terminal value share of EV at or below the warning level', value: F(`IFERROR(MAX(${v('tvShare')},${v('tvShare', 1)})<=${v('tvShareLimit')},FALSE)`) })
  plan.add({ key: 'checkImplied', label: 'Exit multiple implies growth below the WACC', value: F(`${v('impliedGrowth')}<${WACC}`) })
  plan.blank()

  // ================================================================ football field and the audit button
  const gridRow0 = plan.nextRow + 7
  // Rows centred on the WACC the inputs give, so the middle row is the base case.
  const wacc = waccOf(o)
  const waccRows = { kind: 'list' as const, values: [-0.01, -0.005, 0, 0.005, 0.01].map((d) => round(wacc + d, 10)) }
  const steps = (start: number, step: number, count: number) => ({ kind: 'steps' as const, start: round(start, 6), step, count })
  const grids: PlannedGrid[] = o.sensitivity ? [
    {
      key: 'waccGrowth', sheet: ctx.sheetName, row: gridRow0, column: ctx.labelColumn,
      title: `Sensitivity: value per share, perpetuity growth (${N.wacc} × ${N.terminalGrowth})`,
      request: { output: N.valuePerShare, rows: { input: N.wacc, generator: waccRows }, columns: { input: N.terminalGrowth, generator: steps(o.terminal.growth - 0.01, 0.005, 5) } },
      formats: { rows: PCT2, columns: PCT2, values: PER_SHARE },
    },
    {
      key: 'waccMultiple', sheet: ctx.sheetName, row: gridRow0 + 10, column: ctx.labelColumn,
      title: `Sensitivity: value per share, exit multiple (${N.wacc} × ${N.exitMultiple})`,
      request: { output: N.valuePerShareExit, rows: { input: N.wacc, generator: waccRows }, columns: { input: N.exitMultiple, generator: steps(Math.max(0, o.terminal.exitMultiple - 2), 1, 5) } },
      formats: { rows: PCT2, columns: MULT, values: PER_SHARE },
    },
  ] : []
  const field = (grid: PlannedGrid | undefined, base: string) => {
    if (!grid) return { value: F(base), values: [F(base), F(base)] }
    const range = gridValuesRange(grid, 5, 5)
    return { value: F(`IF(COUNT(${range})=0,${base},MIN(${range}))`), values: [F(base), F(`IF(COUNT(${range})=0,${base},MAX(${range}))`)] }
  }
  plan.add({ key: 'football', label: 'Valuation summary: value per share (football field)', heading: true, value: T('Low', true), values: [T('Base', true), T('High', true)] })
  plan.add({ key: 'ffGordon', label: 'DCF, perpetuity growth', format: PER_SHARE, ...field(grids[0], v('perShare')) })
  plan.add({ key: 'ffExit', label: 'DCF, exit multiple', format: PER_SHARE, ...field(grids[1], v('perShare', 1)) })
  plan.add({ label: grids.length ? 'Low and high: the extremes of the sensitivity grids below.' : 'Low and high equal the base until a sensitivity grid is added.' })
  plan.blank()
  const auditRow = plan.add({ key: 'audit', label: 'Audit this model: Claude runs the checks and proposes fixes (the button, or Formulas › AI Review › Audit Model)' })

  // ================================================================ cells
  const cells: Cells = {}
  const put = (row: number, column: number, cell: Cells[number][number]) => {
    ;(cells[row] ??= {})[column] = cell
  }
  const unitLabel = `(${o.currency.trim().toUpperCase()} ${o.units === 'thousands' ? '000' : 'm'}, except per-share values)`
  put(0, ctx.labelColumn, { v: `${o.companyName.trim()} — DCF valuation`, t: 1, s: styled('title') })
  put(1, ctx.labelColumn, { v: `${unitLabel}. Blue cells are inputs, black cells formulas, green cells links to other sheets.`, t: 1, s: styled('note') })
  if (ctx.newTimelineRow === null) {
    const lines: Array<[string, 'End' | 'FY' | 'AF', string | undefined]> = [['Period ending', 'End', DATE], ['Fiscal year', 'FY', '"FY"0'], ['A/F', 'AF', undefined]]
    lines.forEach(([text, key, format], i) => {
      put(3 + i, ctx.labelColumn, { v: text, t: 1, s: styled('header') })
      columns.forEach((column) => put(3 + i, column, { f: `=${headerCell(ctx.header, key, column)}`, s: { ...styled('link', format, true), ht: 3 } }))
    })
  }
  const noteColumn = columns[n - 1] + 2
  renderRows(plan, { labelColumn: ctx.labelColumn, valueColumn: V, columns, noteColumn }, cells)

  // ---- names, highlights
  const name = (key: DcfNameKey, ref: string, comment: string): PlannedName => ({ key, name: N[key], ref: `${quoteSheet(ctx.sheetName)}!${ref}`, comment })
  const names: PlannedName[] = [
    name('wacc', v('wacc'), 'WACC (DCF)'),
    name('costOfEquity', v('costOfEquity'), 'Cost of equity from CAPM (DCF)'),
    name('terminalGrowth', v('tg'), 'Terminal growth rate (DCF, Gordon)'),
    name('exitMultiple', v('multiple'), 'Exit multiple, EV / EBITDA (DCF)'),
    name('midYear', v('midYear'), 'Mid-year convention switch: 1 on, 0 off (DCF)'),
    name('valuationDate', v('valuationDate'), 'Valuation date (DCF)'),
    name('ev', v('ev'), 'Enterprise value, perpetuity growth (DCF)'),
    name('evExit', v('ev', 1), 'Enterprise value, exit multiple (DCF)'),
    name('equityValue', v('equity'), 'Equity value, perpetuity growth (DCF)'),
    name('equityValueExit', v('equity', 1), 'Equity value, exit multiple (DCF)'),
    name('valuePerShare', v('perShare'), 'Value per share, perpetuity growth (DCF)'),
    name('valuePerShareExit', v('perShare', 1), 'Value per share, exit multiple (DCF)'),
    name('tvShare', v('tvShare'), 'Terminal value share of EV, perpetuity growth (DCF)'),
    name('fcf', `${abs('fcf', base + 1)}:${abs('fcf', last)}`, 'Unlevered free cash flow, forecast periods (DCF)'),
  ]
  const highlights = ['checkWacc', 'checkTvShare', 'checkImplied'].map((key) => ({ sheet: ctx.sheetName, row: plan.row(key), startColumn: V, endColumn: V, when: 'false' as const }))

  const lastColumn = columns[n - 1]
  const widths: Record<number, number> = { [ctx.labelColumn]: 380 }
  for (const c of columns) widths[c] = 104
  widths[lastColumn + 1] = 24
  const sheet = {
    key: 'dcf',
    name: ctx.sheetName,
    cells,
    widths,
    freeze: { rows: ctx.newTimelineRow !== null ? ctx.newTimelineRow + 7 : 6, columns: ctx.labelColumn + 1 },
    rowCount: Math.max(200, gridRow0 + 40),
    columnCount: Math.max(26, lastColumn + 12),
  }
  return {
    sheets: [sheet],
    names,
    highlights,
    grids,
    audit: { sheet: ctx.sheetName, row: auditRow, column: Math.max(V + 3, columns[Math.min(n - 1, 3)]) },
    activeSheet: ctx.sheetName,
    rows: plan.rows,
    valueColumn: V,
    base,
    forecast,
  }
}

const round = (value: number, digits: number) => {
  const f = 10 ** digits
  return Math.round(value * f) / f
}

// ------------------------------------------------------------------ building

/** What a built DCF is made of. Rows and columns are 0-based. */
export interface DcfModel {
  unitId: string
  sheet: { id: string; name: string }
  timeline: { name: string; sheetId: string; columns: number[]; base: number; forecast: number[] }
  /** Row of every line by key (README). */
  rows: Record<string, number>
  /** Value column of the scalar lines; the exit-multiple column of the valuation block is the next one. */
  valueColumn: number
  names: Record<DcfNameKey, string>
  /** Computed sensitivity grids (absent when not asked for or not available). */
  grids: Written['grids']
  auditButton: boolean
  problems: string[]
  /** `DCF!C12` of a line: a scalar (no period) or a period's cell. */
  a1(key: string, period?: number): string
}

type Written = Awaited<ReturnType<typeof writeValuationPlan>>

/**
 * Builds the DCF into the workbook as one undo step and returns where everything is. Throws (and
 * changes nothing) when the options or the timeline cannot be used.
 */
export async function buildDcf(api: FUniver, options: DcfOptions, deps: WriteDependencies = {}): Promise<DcfModel> {
  const problem = dcfOptionsProblem(options)
  if (problem) throw new Error(problem)
  const injector = injectorOf(api)
  const workbook = workbookOf(injector, options.unitId)
  const unitId = workbook.getUnitId()
  const free = freeNames(injector, workbook, { dcf: 'DCF' }, Object.values(BASE_NAMES))
  const sheetName = free.sheetNames.dcf
  const names = Object.fromEntries(Object.entries(BASE_NAMES).map(([k, v]) => [k, `${v}${free.suffix}`])) as Record<DcfNameKey, string>
  const sheetId = newSheetId('dcf', 'sheet')

  let resolved: ResolvedTimeline
  let timelineInput: TimelineInput | null = null
  let header: HeaderRef
  const source = options.source
  if (source.kind === 'linked') {
    // The model's currency and unit, so linked lines are not mixed with another scale.
    const stated = modelUnits(workbook, source.model)
    if (stated) options = { ...options, ...stated }
    const found = getTimeline(unitId, source.model.timelineName)
    if (!found) throw new Error(`There is no timeline called ${source.model.timelineName}.`)
    resolved = found
    const timelineSheet = workbook.getSheetBySheetId(found.timeline.sheetId)
    if (!timelineSheet) throw new Error('The timeline’s sheet no longer exists.')
    header = { sheetName: timelineSheet.getName(), rows: headerRows(found.timeline.anchor.row) }
  } else {
    const s = source
    const spec = { firstPeriodStart: s.firstPeriodStart, periodicity: s.periodicity, count: 1 + s.forecastPeriods, fiscalYearEndMonth: s.fiscalYearEndMonth }
    const periods = computePeriods(spec)
    let name = `DCF${free.suffix.replace('_', '')}`
    const taken = listTimelines(unitId)
    for (let i = 2; byName(taken, name); i++) name = `DCF${i}`
    timelineInput = { ...spec, name, sheetId, anchor: { row: 3, column: 0 }, actualsThrough: isoOf(periods[0].end) }
    resolved = resolveTimeline({ ...timelineInput, id: 'pending', columnsPerPeriod: 1 })
    header = { sheetName: null, rows: headerRows(3) }
  }
  const plan = planDcf(options, {
    sheetName,
    periods: resolved.periods,
    periodicity: resolved.timeline.periodicity,
    columns: resolved.columns,
    labelColumn: resolved.timeline.anchor.column,
    header,
    newTimelineRow: timelineInput ? 3 : null,
    names,
  })
  const written = await writeValuationPlan(api, unitId, DCF_LABEL, plan, { dcf: sheetId }, timelineInput, deps)
  const timeline = timelineInput ? getTimeline(unitId, timelineInput.name) ?? resolved : resolved
  return {
    unitId,
    sheet: { id: sheetId, name: sheetName },
    timeline: { name: timeline.timeline.name, sheetId: timeline.timeline.sheetId, columns: timeline.columns, base: plan.base, forecast: plan.forecast },
    rows: plan.rows,
    valueColumn: plan.valueColumn,
    names,
    grids: written.grids,
    auditButton: written.auditButton,
    problems: written.problems,
    a1: (key, period) => {
      const row = plan.rows[key]
      if (row === undefined) throw new Error(`The DCF has no line ${key}.`)
      const column = period === undefined ? plan.valueColumn : timeline.columns[period]
      return `${quoteSheet(sheetName)}!${columnLabel(column)}${row + 1}`
    },
  }
}

export { isFiniteNumber }
