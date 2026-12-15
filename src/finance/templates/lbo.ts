/**
 * LBO builder (Finance › Build Model › LBO…, and the Templates entry): sources and uses (entry
 * multiple × LTM EBITDA, fees, debt tranches as multiples of EBITDA, sponsor equity as the plug),
 * operating projections on a timeline (own drivers, or linked to a three-statement model's rows),
 * the debt block (./lbo-debt.ts, a seam: term-loan amortisation and an optional cash sweep, interest
 * on opening balances so nothing is circular), credit statistics, the exit (exit multiple × final
 * EBITDA, less net debt at exit) and the sponsor's returns: IRR by XIRR on the timeline's dates and
 * by IRR over the periods, and MOIC. Checks (sources = uses, debt and cash never negative), a
 * sensitivity grid of IRR to entry × exit multiple (values, the scenarios' grid API) and an "Audit
 * this model" button. ONE undo step ("Build LBO model").
 */
import type { FUniver } from '@univerjs/presets'
import { columnLabel } from '../../audit/formula/parse'
import { quoteSheet } from '../../refs/mover'
import { getTimeline, listTimelines, resolveTimeline, type ResolvedTimeline } from '../timeline/api'
import { byName, MONTHS_PER_PERIOD, type Periodicity, type TimelineInput } from '../timeline/model'
import { computePeriods, dayOf, isoOf, type Period } from '../timeline/periods'
import { type DebtBlockBuilder, simpleDebtBlock, type TrancheOptions } from './lbo-debt'
import { type LinkedModel, modelUnits } from './linked-model'
import {
  a1, type Cells, DATE, F, freeNames, headerCell, type HeaderRef, headerRows, I, injectorOf, MONEY, MULT, newSheetId, PCT, PCT2, type PlannedGrid,
  type PlannedName, rangeProblem, renderRows, RowPlan, type Spec, styled, type ValuationPlan, workbookOf, type WriteDependencies, writeValuationPlan,
} from './valuation-kit'

export type { DebtBlock, DebtBlockBuilder, DebtBlockContext, TrancheOptions } from './lbo-debt'
export { simpleDebtBlock } from './lbo-debt'

export const LBO_LABEL = 'Build LBO model'

export { lboInfo } from './valuation-info'

export interface LboOptions {
  unitId?: string
  companyName: string
  currency: string
  units: 'thousands' | 'millions'
  /** A new timeline (one LTM period at close, then the holding periods), or a three-statement model's. */
  source:
    | { kind: 'standalone'; firstPeriodStart: string; periodicity: Periodicity; fiscalYearEndMonth: number; holdPeriods: number }
    | { kind: 'linked'; model: LinkedModel }
  /** Standalone operations: LTM revenue and EBITDA at close, then drivers (annual rates). */
  operations: { revenue: number; ebitda: number; growth: number; ebitdaMargin: number; daPercent: number; capexPercent: number; nwcPercent: number; taxRate: number }
  entryMultiple: number
  feesPercent: number
  /** Cash put on the balance sheet at close and kept as the minimum. */
  minimumCash: number
  exitMultiple: number
  tranches: TrancheOptions[]
  /** Compute the IRR grid (entry × exit multiple). */
  sensitivity: boolean
}

export function defaultLboOptions(today = new Date()): LboOptions {
  return {
    companyName: 'Company',
    currency: 'USD',
    units: 'millions',
    source: { kind: 'standalone', firstPeriodStart: `${today.getFullYear() - 1}-01-01`, periodicity: 'year', fiscalYearEndMonth: 12, holdPeriods: 5 },
    operations: { revenue: 500, ebitda: 100, growth: 0.05, ebitdaMargin: 0.21, daPercent: 0.03, capexPercent: 0.035, nwcPercent: 0.1, taxRate: 0.25 },
    entryMultiple: 8,
    feesPercent: 0.02,
    minimumCash: 10,
    exitMultiple: 8,
    tranches: [
      { name: 'Term loan B', multiple: 3.5, rate: 0.075, amortisation: 0.01, sweep: 0.75 },
      { name: 'Senior notes', multiple: 1.5, rate: 0.095, amortisation: 0, sweep: 0 },
    ],
    sensitivity: true,
  }
}

export function lboOptionsProblem(o: LboOptions): string | null {
  if (!o.companyName.trim()) return 'Enter the company name.'
  if (o.companyName.length > 80) return 'The company name can be at most 80 characters.'
  if (!/^[A-Za-z]{3}$/.test(o.currency.trim())) return 'Enter the currency as a three-letter code, such as USD.'
  if (o.source.kind === 'standalone') {
    const s = o.source
    if (dayOf(s.firstPeriodStart) === null) return 'Enter the LTM period’s start date.'
    if (!Number.isInteger(s.holdPeriods) || s.holdPeriods < 1 || s.holdPeriods > 120) return 'Hold for 1 to 120 periods.'
    const d = o.operations
    const problem = rangeProblem(d.revenue, 'LTM revenue', 0, 1e13, false)
      ?? rangeProblem(d.ebitda, 'LTM EBITDA', 0.000001, 1e13, false)
      ?? rangeProblem(d.growth, 'Revenue growth', -0.99, 10)
      ?? rangeProblem(d.ebitdaMargin, 'The EBITDA margin', -10, 1)
      ?? rangeProblem(d.daPercent, 'D&A', 0, 10)
      ?? rangeProblem(d.capexPercent, 'Capex', 0, 10)
      ?? rangeProblem(d.nwcPercent, 'Net working capital', -10, 10)
      ?? rangeProblem(d.taxRate, 'The tax rate', 0, 1)
    if (problem) return problem
  } else if (!o.source.model) return 'Choose the three-statement model to link to.'
  const problem = rangeProblem(o.entryMultiple, 'The entry multiple', 0.1, 100, false)
    ?? rangeProblem(o.exitMultiple, 'The exit multiple', 0, 100, false)
    ?? rangeProblem(o.feesPercent, 'Fees', 0, 0.5)
    ?? rangeProblem(o.minimumCash, 'Cash at close', 0, 1e13, false)
  if (problem) return problem
  if (!o.tranches.length) return 'Add at least one debt tranche.'
  if (o.tranches.length > 6) return 'At most 6 debt tranches.'
  let leverage = 0
  for (const [i, t] of o.tranches.entries()) {
    const who = t.name.trim() || `Tranche ${i + 1}`
    if (!t.name.trim()) return `Tranche ${i + 1} needs a name.`
    if (t.name.length > 40) return `${who}: the name can be at most 40 characters.`
    const bad = rangeProblem(t.multiple, `${who}: the multiple of EBITDA`, 0, 20, false)
      ?? rangeProblem(t.rate, `${who}: the interest rate`, 0, 1)
      ?? rangeProblem(t.amortisation, `${who}: amortisation`, 0, 1)
      ?? rangeProblem(t.sweep, `${who}: the cash sweep`, 0, 1)
    if (bad) return bad
    leverage += t.multiple
  }
  const uses = o.entryMultiple * (1 + o.feesPercent)
  if (leverage >= uses) return `Debt of ${leverage.toFixed(1)}x EBITDA pays for everything (uses are ${uses.toFixed(1)}x before cash): the sponsor equity would not be positive.`
  return null
}

const BASE_NAMES = {
  entryMultiple: 'LBO_EntryMultiple', exitMultiple: 'LBO_ExitMultiple', sponsorEquity: 'LBO_SponsorEquity', exitEquity: 'LBO_ExitEquity', irr: 'LBO_IRR',
  irrPeriods: 'LBO_IRR_Periods', moic: 'LBO_MOIC', sourcesUsesCheck: 'LBO_SourcesUsesCheck', closeDate: 'LBO_CloseDate', exitDate: 'LBO_ExitDate',
} as const
export type LboNameKey = keyof typeof BASE_NAMES

export interface LboPlanContext {
  sheetName: string
  periods: Period[]
  periodicity: Periodicity
  columns: number[]
  labelColumn: number
  header: HeaderRef
  newTimelineRow: number | null
  names: Record<LboNameKey, string>
}

export interface LboPlan extends ValuationPlan {
  rows: Record<string, number>
  valueColumn: number
  base: number
  forecast: number[]
  debtKeys: ReturnType<DebtBlockBuilder>['keys']
}

export function planLbo(o: LboOptions, ctx: LboPlanContext, debtBlock: DebtBlockBuilder = simpleDebtBlock): LboPlan {
  const { periods, columns } = ctx
  const n = periods.length
  const base = periods.map((p) => p.actual).lastIndexOf(true)
  if (base < 0) throw new Error('The timeline needs an actual (LTM) period: the deal closes at its end.')
  if (base === n - 1) throw new Error('The timeline needs at least one period after the close.')
  if (periods.slice(base + 1).some((p) => p.actual)) throw new Error('The timeline’s actual periods must come before its forecast periods.')
  const forecast = periods.map((_, i) => i).filter((i) => i > base)
  const last = n - 1
  const months = MONTHS_PER_PERIOD[ctx.periodicity]
  const linked = o.source.kind === 'linked' ? o.source.model : null
  const L = (p: number) => columnLabel(columns[p])
  const V = columns[0]
  const plan = new RowPlan(ctx.sheetName, ctx.newTimelineRow !== null ? ctx.newTimelineRow + 8 : 7)
  const N = ctx.names
  const at = (key: string, p: number) => `${L(p)}${plan.row(key) + 1}`
  const abs = (key: string, p: number) => a1(plan.row(key), columns[p])
  const v = (key: string) => a1(plan.row(key), V)
  const hdr = (key: 'End', p: number) => headerCell(ctx.header, key, columns[p])
  const model = (line: keyof LinkedModel['lines'], p: number) => {
    const { sheet, row } = linked!.lines[line]
    return `${quoteSheet(linked!.sheets[sheet])}!${L(p)}${row + 1}`
  }
  const fc = (make: (p: number) => Spec) => (p: number) => (p > base ? make(p) : null)
  const bf = (b: Spec | null, make: (p: number) => Spec) => (p: number) => (p === base ? b : p > base ? make(p) : null)

  const debt = debtBlock({
    tranches: o.tranches,
    base,
    forecast,
    refs: {
      at,
      value: v,
      amount: (i) => v(`source${i}`),
      cashFlow: (p) => at('cashFlow', p),
      minimumCash: () => v('minimumCash'),
      perYear: () => v('perYear'),
    },
  })

  // ================================================================ settings and transaction
  plan.add({ label: 'Transaction', heading: true })
  plan.add({ key: 'closeDate', label: 'Close date (end of the LTM period)', format: DATE, value: F(hdr('End', base).replace(/([A-Z]+)\$/, '$$$1$$')) })
  plan.add({ key: 'exitDate', label: 'Exit date (end of the final period)', format: DATE, value: F(hdr('End', last).replace(/([A-Z]+)\$/, '$$$1$$')) })
  plan.add({ key: 'perYear', label: 'Periods a year', format: '0.00', value: I(12 / months) })
  plan.add({ key: 'entryEbitda', label: 'LTM EBITDA at entry', format: MONEY, value: () => F(abs('ebitda', base)) })
  plan.add({ key: 'entryMultiple', label: 'Entry multiple (EV / LTM EBITDA)', format: MULT, value: I(o.entryMultiple) })
  plan.add({ key: 'purchaseEv', label: 'Purchase enterprise value', format: MONEY, value: F(`${v('entryEbitda')}*${v('entryMultiple')}`) })
  plan.add({ key: 'feesPercent', label: 'Transaction fees (% of enterprise value)', format: PCT, value: I(o.feesPercent) })
  plan.add({ key: 'minimumCash', label: 'Cash to the balance sheet at close (kept as the minimum)', format: MONEY, value: I(o.minimumCash) })
  plan.add({ key: 'exitMultiple', label: 'Exit multiple (EV / EBITDA)', format: MULT, value: I(o.exitMultiple) })
  plan.add({ key: 'tolerance', label: 'Check tolerance', format: '0.000000', value: I(0.000001) })
  plan.blank()
  plan.add({ label: 'Debt tranches', heading: true, note: 'Interest is charged on opening balances, so the model has no circular reference.' })
  for (const def of debt.inputs) plan.add(def)
  plan.blank()

  // ================================================================ sources and uses
  plan.add({ label: 'Uses', heading: true })
  plan.add({ key: 'usesEv', label: 'Purchase enterprise value', format: MONEY, value: F(v('purchaseEv')) })
  plan.add({ key: 'usesFees', label: 'Transaction fees', format: MONEY, value: F(`${v('purchaseEv')}*${v('feesPercent')}`) })
  plan.add({ key: 'usesCash', label: 'Cash to the balance sheet', format: MONEY, value: F(v('minimumCash')) })
  plan.add({ key: 'totalUses', label: 'Total uses', total: true, format: MONEY, value: F(`SUM(${v('usesEv')}:${v('usesCash')})`) })
  plan.blank()
  plan.add({ label: 'Sources', heading: true })
  o.tranches.forEach((t, i) => plan.add({ key: `source${i}`, label: t.name, format: MONEY, value: F(`${v('entryEbitda')}*${v(debt.keys.multiple(i))}`) }))
  plan.add({ key: 'sponsorEquity', label: 'Sponsor equity (the balance of the uses)', format: MONEY, value: F(`${v('totalUses')}-SUM(${v('source0')}:${v(`source${o.tranches.length - 1}`)})`) })
  plan.add({ key: 'totalSources', label: 'Total sources', total: true, format: MONEY, value: F(`SUM(${v('source0')}:${v('sponsorEquity')})`) })
  plan.blank()
  plan.add({ key: 'suCheck', label: 'Check: sources less uses (0 when they balance)', format: MONEY, value: F(`IF(ABS(${v('totalSources')}-${v('totalUses')})<${v('tolerance')},0,${v('totalSources')}-${v('totalUses')})`) })
  plan.blank()

  // ================================================================ drivers (standalone)
  if (!linked) {
    const d = o.operations
    const perPeriod = (annual: number) => round((1 + annual) ** (months / 12) - 1, 8)
    plan.add({ label: 'Operating drivers', heading: true, note: 'Blue cells, one per period after the close: change any period.' })
    const driver = (key: string, label: string, value: number, format = PCT) => plan.add({ key, label, format, cell: fc(() => I(value)) })
    driver('growth', 'Revenue growth (per period)', perPeriod(d.growth), PCT2)
    driver('margin', 'EBITDA margin (% of revenue)', d.ebitdaMargin)
    driver('daPct', 'D&A (% of revenue)', d.daPercent)
    driver('capexPct', 'Capex (% of revenue)', d.capexPercent)
    driver('nwcPct', 'Net working capital (% of revenue)', d.nwcPercent)
    driver('taxRate', 'Tax rate (on positive pre-tax income)', d.taxRate)
    plan.blank()
  }

  // ================================================================ operating projections and cash flow
  plan.add({ label: linked ? `Operating projections (linked to ${linked.sheets.is} and ${linked.sheets.cf})` : 'Operating projections', heading: true })
  if (linked) {
    plan.add({ key: 'revenue', label: 'Revenue', format: MONEY, cell: bf(F(model('revenue', base)), (p) => F(model('revenue', p))) })
    plan.add({ key: 'ebitda', label: 'EBITDA', format: MONEY, bold: true, cell: bf(F(model('ebitda', base)), (p) => F(model('ebitda', p))) })
    plan.add({ key: 'da', label: 'Depreciation and amortisation', format: MONEY, cell: fc((p) => F(model('da', p))) })
  } else {
    plan.add({ key: 'revenue', label: 'Revenue', format: MONEY, cell: bf(I(o.operations.revenue), (p) => F(`${at('revenue', p - 1)}*(1+${at('growth', p)})`)) })
    plan.add({ key: 'ebitda', label: 'EBITDA', format: MONEY, bold: true, cell: bf(I(o.operations.ebitda), (p) => F(`${at('revenue', p)}*${at('margin', p)}`)) })
    plan.add({ key: 'da', label: 'Depreciation and amortisation', format: MONEY, cell: fc((p) => F(`-${at('revenue', p)}*${at('daPct', p)}`)) })
  }
  plan.add({ key: 'ebit', label: 'EBIT', total: true, format: MONEY, cell: fc((p) => F(`${at('ebitda', p)}+${at('da', p)}`)) })
  plan.add({ key: 'interest', label: 'Interest expense', format: MONEY, cell: fc((p) => F(`-${at(debt.keys.interest, p)}`)) })
  plan.add({ key: 'pretax', label: 'Pre-tax income', total: true, format: MONEY, cell: fc((p) => F(`${at('ebit', p)}+${at('interest', p)}`)) })
  if (linked) plan.add({ key: 'taxRate', label: 'Tax rate (the model’s)', format: PCT, cell: fc((p) => F(model('taxRate', p))) })
  plan.add({ key: 'tax', label: 'Income tax', format: MONEY, cell: fc((p) => F(`-MAX(0,${at('pretax', p)})*${at('taxRate', p)}`)) })
  plan.add({ key: 'netIncome', label: 'Net income', total: true, format: MONEY, cell: fc((p) => F(`${at('pretax', p)}+${at('tax', p)}`)) })
  plan.add({ key: 'addBack', label: 'Add back: depreciation and amortisation', format: MONEY, cell: fc((p) => F(`-${at('da', p)}`)) })
  if (linked) {
    plan.add({ key: 'capex', label: 'Capital expenditure', format: MONEY, cell: fc((p) => F(model('capex', p))) })
    plan.add({ key: 'changeNwc', label: '(Increase) / decrease in net working capital', format: MONEY, cell: fc((p) => F(`${model('changeAr', p)}+${model('changeInventory', p)}+${model('changeAp', p)}`)) })
  } else {
    plan.add({ key: 'capex', label: 'Capital expenditure', format: MONEY, cell: fc((p) => F(`-${at('revenue', p)}*${at('capexPct', p)}`)) })
    plan.add({ key: 'nwc', label: 'Net working capital', format: MONEY, cell: bf(I(round(o.operations.revenue * o.operations.nwcPercent, 6)), (p) => F(`${at('revenue', p)}*${at('nwcPct', p)}`)) })
    plan.add({ key: 'changeNwc', label: '(Increase) / decrease in net working capital', format: MONEY, cell: fc((p) => F(`${at('nwc', p - 1)}-${at('nwc', p)}`)) })
  }
  plan.add({ key: 'cashFlow', label: 'Cash flow available for debt repayment', total: true, format: MONEY, cell: fc((p) => F(`${at('netIncome', p)}+${at('addBack', p)}+${at('capex', p)}+${at('changeNwc', p)}`)) })
  plan.blank()

  // ================================================================ debt
  plan.add({ label: 'Debt schedule', heading: true })
  for (const def of debt.schedule) plan.add(def)
  plan.blank()

  // ================================================================ credit statistics
  const D = debt.keys
  plan.add({ label: 'Credit statistics', heading: true })
  plan.add({ key: 'leverage', label: 'Debt / EBITDA (a year)', format: MULT, cell: bf(F(`${at(D.debt, base)}/(${at('ebitda', base)}*${v('perYear')})`), (p) => F(`${at(D.debt, p)}/(${at('ebitda', p)}*${v('perYear')})`)) })
  plan.add({ key: 'netLeverage', label: 'Net debt / EBITDA (a year)', format: MULT, cell: bf(F(`(${at(D.debt, base)}-${at(D.cash, base)})/(${at('ebitda', base)}*${v('perYear')})`), (p) => F(`(${at(D.debt, p)}-${at(D.cash, p)})/(${at('ebitda', p)}*${v('perYear')})`)) })
  plan.add({ key: 'interestCover', label: 'Interest cover (EBITDA / interest)', format: MULT, cell: fc((p) => F(`IF(${at(D.interest, p)}>0,${at('ebitda', p)}/${at(D.interest, p)},"n.m.")`)) })
  plan.blank()

  // ================================================================ exit and returns
  plan.add({ label: 'Exit and returns', heading: true })
  plan.add({ key: 'exitEbitda', label: 'Exit EBITDA (final period, a year)', format: MONEY, value: F(`${abs('ebitda', last)}*${v('perYear')}`) })
  plan.add({ key: 'exitEv', label: 'Exit enterprise value', format: MONEY, value: F(`${v('exitEbitda')}*${v('exitMultiple')}`) })
  plan.add({ key: 'exitDebt', label: 'Debt at exit', format: MONEY, value: F(abs(D.debt, last)) })
  plan.add({ key: 'exitCash', label: 'Cash at exit', format: MONEY, value: F(abs(D.cash, last)) })
  plan.add({ key: 'exitNetDebt', label: 'Net debt at exit', format: MONEY, value: F(`${v('exitDebt')}-${v('exitCash')}`) })
  plan.add({ key: 'exitEquity', label: 'Sponsor equity proceeds at exit', format: MONEY, bold: true, value: F(`${v('exitEv')}-${v('exitNetDebt')}`) })
  plan.add({ key: 'flowDates', label: 'Sponsor cash flow dates (period ends)', format: DATE, cell: bf(F(hdr('End', base)), (p) => F(hdr('End', p))) })
  plan.add({ key: 'flows', label: 'Sponsor cash flows', format: MONEY, cell: bf(F(`-${v('sponsorEquity')}`), (p) => F(`IF(${hdr('End', p)}=${v('exitDate')},${v('exitEquity')},0)`)) })
  const flows = `${abs('flows', base)}:${abs('flows', last)}`
  const dates = `${abs('flowDates', base)}:${abs('flowDates', last)}`
  plan.add({ key: 'irr', label: 'IRR (XIRR on the dates)', format: PCT2, bold: true, value: F(`XIRR(${flows},${dates})`) })
  plan.add({ key: 'irrPeriods', label: 'IRR (by period with IRR, a year)', format: PCT2, value: F(`(1+IRR(${flows}))^${v('perYear')}-1`) })
  plan.add({ key: 'moic', label: 'MOIC (proceeds ÷ equity invested)', format: MULT, bold: true, value: F(`${v('exitEquity')}/${v('sponsorEquity')}`) })
  plan.blank()

  // ================================================================ checks
  plan.add({ label: 'Checks (TRUE when fine; red when not)', heading: true })
  const closings = o.tranches.map((_, i) => `${abs(D.closing(i), base)}:${abs(D.closing(i), last)}`).join(',')
  plan.add({ key: 'checkDebt', label: 'Debt never negative', value: F(`MIN(${closings})>=0`) })
  plan.add({ key: 'checkCash', label: 'Cash never negative', value: F(`MIN(${abs(D.cash, base)}:${abs(D.cash, last)})>=0`) })
  plan.add({ key: 'checkSources', label: 'Sources equal uses', value: F(`${v('suCheck')}=0`) })
  plan.blank()
  const auditRow = plan.add({ key: 'audit', label: 'Audit this model: Claude runs the checks and proposes fixes (the button, or Formulas › AI Review › Audit Model)' })
  plan.blank()
  const gridRow = plan.nextRow
  const step = (centre: number) => ({ kind: 'steps' as const, start: Math.max(0.5, centre - 1), step: 0.5, count: 5 })
  const grids: PlannedGrid[] = o.sensitivity ? [{
    key: 'entryExit', sheet: ctx.sheetName, row: gridRow, column: ctx.labelColumn,
    title: `Sensitivity: IRR (${N.entryMultiple} × ${N.exitMultiple})`,
    request: { output: N.irr, rows: { input: N.entryMultiple, generator: step(o.entryMultiple) }, columns: { input: N.exitMultiple, generator: step(o.exitMultiple) } },
    formats: { rows: MULT, columns: MULT, values: PCT },
  }] : []

  // ================================================================ cells
  const cells: Cells = {}
  const put = (row: number, column: number, cell: Cells[number][number]) => {
    ;(cells[row] ??= {})[column] = cell
  }
  const unitLabel = `(${o.currency.trim().toUpperCase()} ${o.units === 'thousands' ? '000' : 'm'})`
  put(0, ctx.labelColumn, { v: `${o.companyName.trim()} — leveraged buyout`, t: 1, s: styled('title') })
  put(1, ctx.labelColumn, { v: `${unitLabel}. Blue cells are inputs, black cells formulas, green cells links to other sheets.`, t: 1, s: styled('note') })
  if (ctx.newTimelineRow === null) {
    const lines: Array<[string, 'End' | 'FY' | 'AF', string | undefined]> = [['Period ending', 'End', DATE], ['Fiscal year', 'FY', '"FY"0'], ['A/F', 'AF', undefined]]
    lines.forEach(([text, key, format], i) => {
      put(3 + i, ctx.labelColumn, { v: text, t: 1, s: styled('header') })
      columns.forEach((column) => put(3 + i, column, { f: `=${headerCell(ctx.header, key, column)}`, s: { ...styled('link', format, true), ht: 3 } }))
    })
  }
  renderRows(plan, { labelColumn: ctx.labelColumn, valueColumn: V, columns, noteColumn: columns[n - 1] + 2 }, cells)

  const name = (key: LboNameKey, row: string, comment: string): PlannedName => ({ key, name: N[key], ref: `${quoteSheet(ctx.sheetName)}!${v(row)}`, comment })
  const names: PlannedName[] = [
    name('entryMultiple', 'entryMultiple', 'Entry multiple, EV / LTM EBITDA (LBO)'),
    name('exitMultiple', 'exitMultiple', 'Exit multiple, EV / EBITDA (LBO)'),
    name('sponsorEquity', 'sponsorEquity', 'Sponsor equity invested at close (LBO)'),
    name('exitEquity', 'exitEquity', 'Sponsor equity proceeds at exit (LBO)'),
    name('irr', 'irr', 'Sponsor IRR by XIRR on the dates (LBO)'),
    name('irrPeriods', 'irrPeriods', 'Sponsor IRR by period, a year (LBO)'),
    name('moic', 'moic', 'Sponsor multiple of invested capital (LBO)'),
    name('sourcesUsesCheck', 'suCheck', 'Sources less uses: 0 when they balance (LBO)'),
    name('closeDate', 'closeDate', 'Close date (LBO)'),
    name('exitDate', 'exitDate', 'Exit date (LBO)'),
  ]
  const highlights = [
    { sheet: ctx.sheetName, row: plan.row('suCheck'), startColumn: V, endColumn: V, when: 'nonzero' as const },
    ...['checkDebt', 'checkCash', 'checkSources'].map((key) => ({ sheet: ctx.sheetName, row: plan.row(key), startColumn: V, endColumn: V, when: 'false' as const })),
  ]
  const lastColumn = columns[n - 1]
  const widths: Record<number, number> = { [ctx.labelColumn]: 380 }
  for (const c of columns) widths[c] = 104
  widths[lastColumn + 1] = 24
  return {
    sheets: [{
      key: 'lbo', name: ctx.sheetName, cells, widths,
      freeze: { rows: ctx.newTimelineRow !== null ? ctx.newTimelineRow + 7 : 6, columns: ctx.labelColumn + 1 },
      rowCount: Math.max(220, gridRow + 40), columnCount: Math.max(26, lastColumn + 12),
    }],
    names,
    highlights,
    grids,
    audit: { sheet: ctx.sheetName, row: auditRow, column: Math.max(V + 3, columns[Math.min(n - 1, 3)]) },
    activeSheet: ctx.sheetName,
    rows: plan.rows,
    valueColumn: V,
    base,
    forecast,
    debtKeys: debt.keys,
  }
}

const round = (value: number, digits: number) => {
  const f = 10 ** digits
  return Math.round(value * f) / f
}

export interface LboModel {
  unitId: string
  sheet: { id: string; name: string }
  timeline: { name: string; sheetId: string; columns: number[]; base: number; forecast: number[] }
  rows: Record<string, number>
  valueColumn: number
  names: Record<LboNameKey, string>
  /** Row keys of the debt block's totals (./lbo-debt.ts `DebtBlock.keys`). */
  debt: LboPlan['debtKeys']
  grids: Awaited<ReturnType<typeof writeValuationPlan>>['grids']
  auditButton: boolean
  problems: string[]
  a1(key: string, period?: number): string
}

export interface LboDependencies extends WriteDependencies {
  /** The debt block (the seam): `simpleDebtBlock` by default; an adapter over `buildDebtSchedule` later. */
  debtBlock?: DebtBlockBuilder
}

/** Builds the LBO into the workbook as one undo step. */
export async function buildLbo(api: FUniver, options: LboOptions, deps: LboDependencies = {}): Promise<LboModel> {
  const problem = lboOptionsProblem(options)
  if (problem) throw new Error(problem)
  const injector = injectorOf(api)
  const workbook = workbookOf(injector, options.unitId)
  const unitId = workbook.getUnitId()
  const free = freeNames(injector, workbook, { lbo: 'LBO' }, Object.values(BASE_NAMES))
  const sheetName = free.sheetNames.lbo
  const names = Object.fromEntries(Object.entries(BASE_NAMES).map(([k, v]) => [k, `${v}${free.suffix}`])) as Record<LboNameKey, string>
  const sheetId = newSheetId('lbo', 'sheet')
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
    const spec = { firstPeriodStart: s.firstPeriodStart, periodicity: s.periodicity, count: 1 + s.holdPeriods, fiscalYearEndMonth: s.fiscalYearEndMonth }
    const periods = computePeriods(spec)
    let name = `LBO${free.suffix.replace('_', '')}`
    const taken = listTimelines(unitId)
    for (let i = 2; byName(taken, name); i++) name = `LBO${i}`
    timelineInput = { ...spec, name, sheetId, anchor: { row: 3, column: 0 }, actualsThrough: isoOf(periods[0].end) }
    resolved = resolveTimeline({ ...timelineInput, id: 'pending', columnsPerPeriod: 1 })
    header = { sheetName: null, rows: headerRows(3) }
  }
  const plan = planLbo(options, {
    sheetName, periods: resolved.periods, periodicity: resolved.timeline.periodicity, columns: resolved.columns, labelColumn: resolved.timeline.anchor.column,
    header, newTimelineRow: timelineInput ? 3 : null, names,
  }, deps.debtBlock ?? simpleDebtBlock)
  const written = await writeValuationPlan(api, unitId, LBO_LABEL, plan, { lbo: sheetId }, timelineInput, deps)
  const timeline = timelineInput ? getTimeline(unitId, timelineInput.name) ?? resolved : resolved
  return {
    unitId,
    sheet: { id: sheetId, name: sheetName },
    timeline: { name: timeline.timeline.name, sheetId: timeline.timeline.sheetId, columns: timeline.columns, base: plan.base, forecast: plan.forecast },
    rows: plan.rows,
    valueColumn: plan.valueColumn,
    names,
    debt: plan.debtKeys,
    grids: written.grids,
    auditButton: written.auditButton,
    problems: written.problems,
    a1: (key, period) => {
      const row = plan.rows[key]
      if (row === undefined) throw new Error(`The LBO has no line ${key}.`)
      const column = period === undefined ? plan.valueColumn : timeline.columns[period]
      return `${quoteSheet(sheetName)}!${columnLabel(column)}${row + 1}`
    },
  }
}
