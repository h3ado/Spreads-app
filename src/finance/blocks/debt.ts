/**
 * Debt schedule block (Finance › Build Model › Debt Schedule…): one or more tranches on a
 * timeline — amortising term loans, bullets and a revolver — written as ordinary formulas with
 * named inputs (blue) and black formulas, as ONE undo step ("Build debt schedule"). Placed on a
 * new "Debt" sheet or at a chosen cell, standalone (cash flow available for debt service is an
 * input row) or linked into a three-statement model (it then replaces the model's term loan:
 * interest → IS, draws/repayments → CF financing, closing → BS debt).
 *
 * Per period, in this order (README "Debt schedule"):
 *   cash before debt flows  = opening cash + cash flow available (or the model's operating,
 *                             investing and equity flows) − cash interest − fees paid
 *   scheduled               = + term drawdowns − mandatory repayments (capped at the balance)
 *   revolver                = draws up to the limit while cash is below the minimum,
 *                             repays from cash above it
 *   cash sweep              = term tranches in seniority order take their % of what is left
 *                             above the minimum, capped at their balance
 * Interest on the opening balance, or on the average balance through the circularity breaker
 * (`IF(CircBreaker=1, AVERAGE(opening, closing), opening)`) when the workbook has a `CircBreaker`
 * name; without one, average-balance tranches use the opening balance (and say so). PIK interest
 * is on the opening balance and capitalised. Upfront fees are paid in cash when drawn and
 * amortised straight-line into interest expense; the model carries debt net of unamortised fees.
 *
 * No UI imports: runs headless (tests/finance/debt.test.ts).
 */
import type { FUniver, ICellData } from '@univerjs/presets'
import { columnLabel } from '../../audit/formula/parse'
import { FMT } from '../templates/builder'
import type { ResolvedTimeline } from '../timeline/api'
import { getTimeline } from '../timeline/api'
import { HEADER_ROWS } from '../timeline/header'
import { MONTHS_PER_PERIOD } from '../timeline/model'
import {
  absCell, absRow, type BlockDependencies, type BlockPlacement, type BlockSite, type BlockTimeline, computedPeriods, definedName, finite, freePrefix,
  injectorOf, overwrites, quoteSheet, resolveSite, RowPlan, type RowDef, type Spec, styled, timelineProblem, tlArg, uniqueSlugs, workbookOf, writeBlock,
} from './common'
import { LINK_MARK, type ModelLink } from './link'

export const DEBT_LABEL = 'Build debt schedule'

export type TrancheKind = 'term' | 'bullet' | 'revolver'

export interface TrancheOptions {
  name: string
  kind: TrancheKind
  /** Balance at the start of the first calculated period. */
  opening: number
  /** Term and bullet: a drawdown of `drawAmount` in period number `drawPeriod` (1-based, of the calculated periods). */
  drawAmount?: number
  drawPeriod?: number
  /** Term loans: repayment per period, a % of the original amount (opening + drawdowns) or a fixed amount. */
  amortisation?: { method: 'percent' | 'amount'; value: number }
  /** Bullets: the calculated period (1-based) whose end repays everything. */
  maturityPeriod?: number
  /** A fixed rate a year, or a margin over the schedule's base-rate row. */
  rate: { kind: 'fixed'; value: number } | { kind: 'base'; margin: number }
  basis: 'opening' | 'average'
  /** PIK interest a year on the opening balance, capitalised (term and bullet). */
  pikRate?: number
  /** Upfront fee: % of the amount drawn (the limit for a revolver), amortised straight-line over `years`. */
  fee?: { percent: number; years: number }
  /** Term and bullet: % of excess cash swept to this tranche (after the revolver), in list order. */
  sweepPercent?: number
  /** Revolver: facility limit. */
  limit?: number
}

export interface DebtOptions {
  unitId?: string
  /** Ignored when linking into a model (the model's timeline is used). */
  timeline: BlockTimeline
  placement: BlockPlacement
  /** A three-statement model to link into (./link.ts). */
  link?: ModelLink | null
  tranches: TrancheOptions[]
  /** Base rate a year, per calculated period (the last value repeats), when a tranche floats. */
  baseRate?: number[]
  minimumCash: number
  /** Standalone: cash at the start of the first calculated period. */
  openingCash?: number
  /** Standalone: cash flow available for debt service (before interest and debt flows), per calculated period. */
  cashFlow?: number[]
  /** Standalone: EBITDA per calculated period, for the ratios (none: no ratio rows). */
  ebitda?: number[] | null
  daysInYear?: number
  /** Name the key inputs for scenarios (the caller registers them). */
  scenarioInputs?: boolean
}

export interface TrancheRows {
  opening: number
  draws: number
  pik?: number
  mandatory?: number
  sweep?: number
  repayments: number
  closing: number
  rate?: number
  cashInterest: number
  feesPaid?: number
  feeAmortisation?: number
  unamortised?: number
  undrawn?: number
}

export interface DebtSchedule {
  unitId: string
  sheet: { id: string; name: string }
  timeline: { name: string; columns: number[]; computed: number[] }
  startRow: number
  endRow: number
  labelColumn: number
  /** Row (0-based) of every line by key: `cash.before`, `t0.closing`, `totals.debt`… */
  rows: Record<string, number>
  tranches: Array<{ name: string; slug: string; kind: TrancheKind; rows: TrancheRows }>
  totals: { debt: number; cashInterest: number; pikInterest?: number; feeAmortisation?: number; interest: number; unamortised?: number; carrying?: number; netDebt: number; leverage?: number; cover?: number }
  cash: Record<string, number>
  checks: Record<string, number>
  /** Defined names, by key (`minCash`, `total`, `interest`, `<slug>_Rate`…). */
  names: Record<string, string>
  linked: boolean
  /** Names of the key inputs offered as scenario inputs (when asked for). */
  scenarioInputs: string[]
  tests: string[]
  /** Uses CircBreaker for average-balance interest (false: fell back to the opening balance). */
  breaker: boolean
  a1(key: string, period: number): string
}

const MONEY = FMT.money
const PCT = '0.00%'

/** Sensible example: a term loan with a sweep, PIK notes and a revolver on a five-year timeline. */
export function defaultDebtOptions(today = new Date()): DebtOptions {
  return {
    timeline: { kind: 'new', firstPeriodStart: `${today.getFullYear()}-01-01`, periodicity: 'year', count: 5, fiscalYearEndMonth: 12 },
    placement: { kind: 'new-sheet' },
    link: null,
    tranches: [
      { name: 'Term loan A', kind: 'term', opening: 1000, amortisation: { method: 'percent', value: 0.1 }, rate: { kind: 'base', margin: 0.035 }, basis: 'opening', fee: { percent: 0.02, years: 5 }, sweepPercent: 0.5 },
      { name: 'Senior notes', kind: 'bullet', opening: 500, maturityPeriod: 7, rate: { kind: 'fixed', value: 0.09 }, basis: 'opening', pikRate: 0.02 },
      { name: 'Revolver', kind: 'revolver', opening: 0, limit: 300, rate: { kind: 'base', margin: 0.03 }, basis: 'opening' },
    ],
    baseRate: [0.04, 0.0375, 0.035, 0.035, 0.035],
    minimumCash: 50,
    openingCash: 100,
    cashFlow: [180, 60, 300, 360, 420],
    ebitda: [400, 420, 450, 480, 520],
    daysInYear: 365,
    scenarioInputs: false,
  }
}

/** Why the options cannot be built, in words; null when they can. */
export function debtProblem(o: DebtOptions): string | null {
  if (!o.link) {
    const t = timelineProblem(o.timeline)
    if (t) return t
  } else if (o.link.linked) return 'That model already takes its debt from a debt schedule.'
  if (!o.tranches.length) return 'Add at least one tranche.'
  if (o.tranches.length > 8) return 'At most 8 tranches.'
  if (o.tranches.filter((t) => t.kind === 'revolver').length > 1) return 'At most one revolver.'
  for (const t of o.tranches) {
    const who = t.name.trim() || 'A tranche'
    if (!t.name.trim()) return 'Give every tranche a name.'
    if (t.name.length > 40) return `${who}: a name can be at most 40 characters.`
    if (!finite(t.opening) || t.opening < 0) return `${who}: the opening balance must be zero or more.`
    if (t.rate.kind === 'fixed' && (!finite(t.rate.value) || t.rate.value < 0 || t.rate.value > 1)) return `${who}: the interest rate must be 0% to 100%.`
    if (t.rate.kind === 'base' && (!finite(t.rate.margin) || t.rate.margin < -0.2 || t.rate.margin > 1)) return `${who}: the margin must be −20% to 100%.`
    if (t.pikRate !== undefined && (!finite(t.pikRate) || t.pikRate < 0 || t.pikRate > 1)) return `${who}: the PIK rate must be 0% to 100%.`
    if (t.fee && (!finite(t.fee.percent) || t.fee.percent < 0 || t.fee.percent > 0.5)) return `${who}: the upfront fee must be 0% to 50%.`
    if (t.fee && t.fee.percent > 0 && (!finite(t.fee.years) || t.fee.years <= 0 || t.fee.years > 50)) return `${who}: amortise the fee over more than 0 and at most 50 years.`
    if (t.kind === 'revolver') {
      if (!finite(t.limit) || t.limit! <= 0) return `${who}: enter the revolver’s limit.`
      if (t.opening > t.limit!) return `${who}: the opening balance is above the limit.`
    } else {
      if (t.sweepPercent !== undefined && (!finite(t.sweepPercent) || t.sweepPercent < 0 || t.sweepPercent > 1)) return `${who}: the cash sweep must be 0% to 100%.`
      if (t.drawAmount !== undefined && (!finite(t.drawAmount) || t.drawAmount < 0)) return `${who}: the drawdown must be zero or more.`
      if (t.drawAmount && (!Number.isInteger(t.drawPeriod) || t.drawPeriod! < 1)) return `${who}: choose the period of the drawdown.`
    }
    if (t.kind === 'term') {
      const a = t.amortisation
      if (!a || !finite(a.value) || a.value < 0 || (a.method === 'percent' && a.value > 1)) return `${who}: the amortisation must be ${a?.method === 'percent' ? '0% to 100% a period' : 'zero or more a period'}.`
    }
    if (t.kind === 'bullet' && (!Number.isInteger(t.maturityPeriod) || t.maturityPeriod! < 1)) return `${who}: choose the maturity period.`
  }
  if (!finite(o.minimumCash) || o.minimumCash < 0) return 'The minimum cash must be zero or more.'
  if (o.daysInYear !== undefined && (!finite(o.daysInYear) || o.daysInYear < 360 || o.daysInYear > 366)) return 'Days in a year must be 360 to 366.'
  if (!o.link) {
    if (o.openingCash === undefined || !finite(o.openingCash)) return 'Enter the opening cash.'
    if (o.cashFlow && o.cashFlow.some((x) => !finite(x))) return 'The cash flow available must be numbers.'
  }
  if (o.baseRate && o.baseRate.some((x) => !finite(x) || x < -0.1 || x > 1)) return 'Base rates must be −10% to 100%.'
  return null
}

const valueAt = (list: number[] | undefined | null, i: number, fallback = 0): number => {
  if (!list || !list.length) return fallback
  return list[Math.min(i, list.length - 1)] ?? fallback
}

const KIND_TEXT: Record<TrancheKind, string> = { term: 'term loan', bullet: 'bullet', revolver: 'revolver' }

/** What the block will occupy, for the dialog's preview and the overwrite check. */
export interface DebtPreview {
  sheetName: string
  isNewSheet: boolean
  firstRow: number
  lastRow: number
  firstColumn: number
  lastColumn: number
  periods: number
  overwrites: number
  breaker: boolean
}

interface Planned {
  site: BlockSite
  plan: RowPlan
  cells: Record<number, Record<number, ICellData>>
  more: Array<{ sheetId: string; cells: Record<number, Record<number, ICellData>> }>
  names: Array<{ name: string; ref: string; comment: string }>
  nameMap: Record<string, string>
  tests: Array<{ name: string; range: string; message: string }>
  slugs: string[]
  computed: number[]
  breaker: boolean
  scenarioInputs: string[]
  noteColumn: number
  checkKeys: string[]
}

/** Lays the block out (pure apart from reading the workbook's names and timelines). */
function planDebt(api: FUniver, o: DebtOptions, runId: string): Planned {
  const problem = debtProblem(o)
  if (problem) throw new Error(problem)
  const injector = injectorOf(api)
  const workbook = workbookOf(injector, o.unitId)
  const unitId = workbook.getUnitId()
  const link = o.link ?? null
  const timelineChoice: BlockTimeline = link ? { kind: 'existing', name: link.timelineName } : o.timeline
  const site = resolveSite(injector, workbook, { timeline: timelineChoice, placement: o.placement, base: 'Debt', runId })
  const tl: ResolvedTimeline = site.timeline
  const computed = computedPeriods(tl)
  if (!computed.length) throw new Error('The timeline has no forecast periods to schedule.')
  if (link && computed[0] === 0) throw new Error('The model’s timeline needs an actual period before the forecast.')
  if (site.labelColumn >= tl.columns[0]) throw new Error('The block’s labels must be left of the timeline’s first period column: choose a cell further left, or a new sheet.')
  const first = computed[0]
  const last = computed[computed.length - 1]
  const inBlock = (p: number) => p >= first
  const T = tlArg(tl)
  const slugs = uniqueSlugs(o.tranches.map((t) => t.name), 'Tranche')
  const breakerName = definedName(injector, unitId, 'CircBreaker')
  const wantsAverage = o.tranches.some((t) => t.basis === 'average')
  const breaker = !!breakerName && wantsAverage

  // ---- names: free prefix, then each input's name
  const trancheNameKeys = (t: TrancheOptions, s: string): string[] => {
    const keys = [`${s}_Opening`, t.rate.kind === 'fixed' ? `${s}_Rate` : `${s}_Margin`, `${s}_Closing`, `${s}_Interest`]
    if (t.pikRate) keys.push(`${s}_PIKRate`)
    if (t.kind === 'term') keys.push(`${s}_Amortisation`)
    if (t.kind === 'bullet') keys.push(`${s}_Maturity`)
    if (t.fee?.percent) keys.push(`${s}_Fee`, `${s}_FeeYears`)
    if (t.kind !== 'revolver' && t.sweepPercent) keys.push(`${s}_Sweep`)
    if (t.kind === 'revolver') keys.push(`${s}_Limit`)
    return keys
  }
  const baseKeys = ['MinCash', 'OpeningCash', 'DaysInYear', 'Tolerance', 'BaseRate', 'Total', 'Interest', 'NetDebt']
  const allKeys = [...baseKeys, ...o.tranches.flatMap((t, i) => trancheNameKeys(t, slugs[i]))]
  const prefix = freePrefix(injector, unitId, 'Debt', (pre) => allKeys.map((k) => `${pre}_${k}`))
  const N = (key: string) => `${prefix}_${key}`

  const startRow = site.startRow
  const body = site.newTimeline ? site.newTimeline.anchor.row + HEADER_ROWS.length + 1 : startRow + 6
  const plan = new RowPlan(body, site.labelColumn, tl.columns)

  const names: Planned['names'] = []
  const nameMap: Record<string, string> = {}
  const sheetName = site.sheet.name
  const nameCell = (key: string, row: number, comment: string) => {
    names.push({ name: N(key), ref: absCell(sheetName, row, tl.columns[0]), comment })
    nameMap[key] = N(key)
  }
  const nameRow = (key: string, row: number, comment: string, from = first) => {
    names.push({ name: N(key), ref: absRow(sheetName, row, tl.columns[from], tl.columns[last]), comment })
    nameMap[key] = N(key)
  }

  const F = (f: string): Spec => ({ f })
  const only = (make: (p: number) => Spec | null) => (p: number) => (inBlock(p) ? make(p) : null)
  const at = (key: string, p: number) => plan.at(key, p)
  const prev = (key: string, p: number) => plan.at(key, p - 1)
  const DIY = link?.names.daysInYear ?? N('DaysInYear')
  const TOL = link?.names.checkTolerance ?? N('Tolerance')
  const yf = `PERIOD.DAYS(${T})/${DIY}`
  const masked = (diff: string) => F(`IF(ABS(${diff})<${TOL},0,${diff})`)
  const scenarioInputs: string[] = []
  const linkRef = (sheet: { name: string }, row: number, p: number) => `${quoteSheet(sheet.name)}!${columnLabel(tl.columns[p])}${row + 1}`

  // ================================================================ settings
  plan.add({ label: 'Settings', heading: true })
  if (!link) {
    nameCell('DaysInYear', plan.add({ key: 'set.daysInYear', label: 'Days in a year (interest accrues on the period’s days ÷ this)', format: '0', single: { input: o.daysInYear ?? 365 } }), 'Days in a year (debt schedule)')
    nameCell('Tolerance', plan.add({ key: 'set.tolerance', label: 'Check tolerance (differences smaller than this show as 0)', format: '0.000000', single: { input: 0.000001 } }), 'Check tolerance (debt schedule)')
    nameCell('OpeningCash', plan.add({ key: 'set.openingCash', label: 'Opening cash', format: MONEY, single: { input: o.openingCash ?? 0 } }), 'Cash at the start of the first period (debt schedule)')
  }
  nameCell('MinCash', plan.add({ key: 'set.minCash', label: 'Minimum cash (the revolver draws to keep it; the sweep leaves it)', format: MONEY, single: { input: o.minimumCash } }), 'Minimum cash (debt schedule)')
  if (o.scenarioInputs) scenarioInputs.push(N('MinCash'))
  if (wantsAverage && !breaker) {
    plan.add({ label: 'Average-balance interest needs a circularity breaker (a cell named CircBreaker): until there is one, those tranches accrue on the opening balance.', note: undefined })
  }

  o.tranches.forEach((t, i) => {
    const s = slugs[i]
    const k = `t${i}`
    plan.add({})
    const kindText = t.kind === 'term' ? (t.amortisation?.method === 'amount' ? 'term loan, fixed repayments' : 'term loan, amortising') : KIND_TEXT[t.kind]
    plan.add({ label: `${t.name.trim()} — ${kindText}${i ? `, seniority ${i + 1}` : ', most senior'}`, heading: true })
    nameCell(`${s}_Opening`, plan.add({ key: `${k}.set.opening`, label: 'Opening balance', format: MONEY, single: { input: t.opening } }), `${t.name}: balance at the start of the schedule`)
    if (t.rate.kind === 'fixed') {
      nameCell(`${s}_Rate`, plan.add({ key: `${k}.set.rate`, label: 'Interest rate (a year)', format: PCT, single: { input: t.rate.value } }), `${t.name}: fixed interest rate a year`)
      if (o.scenarioInputs) scenarioInputs.push(N(`${s}_Rate`))
    } else {
      nameCell(`${s}_Margin`, plan.add({ key: `${k}.set.margin`, label: 'Margin over the base rate (a year)', format: PCT, single: { input: t.rate.margin } }), `${t.name}: margin over the base rate`)
      if (o.scenarioInputs) scenarioInputs.push(N(`${s}_Margin`))
    }
    if (t.pikRate) nameCell(`${s}_PIKRate`, plan.add({ key: `${k}.set.pik`, label: 'PIK interest rate (a year, on the opening balance, capitalised)', format: PCT, single: { input: t.pikRate } }), `${t.name}: PIK rate a year`)
    if (t.kind === 'term') {
      const a = t.amortisation!
      nameCell(`${s}_Amortisation`, plan.add({ key: `${k}.set.amort`, label: a.method === 'percent' ? 'Repayment per period (% of the original amount)' : 'Repayment per period (amount)', format: a.method === 'percent' ? PCT : MONEY, single: { input: a.value } }), `${t.name}: scheduled repayment per period`)
    }
    if (t.kind === 'bullet') nameCell(`${s}_Maturity`, plan.add({ key: `${k}.set.maturity`, label: 'Maturity (period number on the timeline; repaid in full then)', format: '0', single: { input: first + t.maturityPeriod! } }), `${t.name}: maturity period number`)
    if (t.fee?.percent) {
      nameCell(`${s}_Fee`, plan.add({ key: `${k}.set.fee`, label: t.kind === 'revolver' ? 'Upfront fee (% of the limit, paid in the first period)' : 'Upfront fee (% of the amount drawn, paid when drawn)', format: PCT, single: { input: t.fee.percent } }), `${t.name}: upfront fee`)
      nameCell(`${s}_FeeYears`, plan.add({ key: `${k}.set.feeYears`, label: 'Fee amortised over (years, straight line)', format: '0.0', single: { input: t.fee.years } }), `${t.name}: fee amortisation period in years`)
    }
    if (t.kind !== 'revolver' && t.sweepPercent) {
      nameCell(`${s}_Sweep`, plan.add({ key: `${k}.set.sweep`, label: 'Cash sweep (% of excess cash over the minimum)', format: PCT, single: { input: t.sweepPercent } }), `${t.name}: cash sweep share`)
      if (o.scenarioInputs) scenarioInputs.push(N(`${s}_Sweep`))
    }
    if (t.kind === 'revolver') {
      nameCell(`${s}_Limit`, plan.add({ key: `${k}.set.limit`, label: 'Facility limit', format: MONEY, single: { input: t.limit! } }), `${t.name}: facility limit`)
    }
  })

  // ================================================================ per-period inputs
  const floating = o.tranches.some((t) => t.rate.kind === 'base')
  if (floating) {
    plan.add({})
    const row = plan.add({ key: 'baseRate', label: 'Base rate (a year)', format: PCT, cell: only((p) => ({ input: valueAt(o.baseRate, p - first, 0.04) })) })
    nameRow('BaseRate', row, 'Base rate a year, per period (debt schedule)')
  }
  const terms = o.tranches.map((t, i) => ({ t, i })).filter((x) => x.t.kind !== 'revolver')
  const revolverIndex = o.tranches.findIndex((t) => t.kind === 'revolver')
  const sweepers = terms.filter((x) => x.t.sweepPercent)
  const sums = (keys: string[], p: number) => (keys.length ? keys.map((key) => at(key, p)).join('+') : '0')

  // ================================================================ cash
  plan.add({})
  plan.add({ label: link ? `Cash (from ${link.sheets.cf.name})` : 'Cash available for debt service', heading: true })
  const hasPik = o.tranches.some((t) => t.pikRate)
  const feeTranches = o.tranches.map((t, i) => ({ t, i })).filter((x) => x.t.fee?.percent)
  const cashInterestKeys = o.tranches.map((_, i) => `t${i}.cashInterest`)
  const feesPaidKeys = feeTranches.map((x) => `t${x.i}.feesPaid`)
  const pikKeys = o.tranches.map((t, i) => (t.pikRate ? `t${i}.pik` : null)).filter((x): x is string => !!x)
  const amortKeys = feeTranches.map((x) => `t${x.i}.feeAmort`)
  if (link) {
    plan.add({ key: 'cash.opening', label: 'Opening cash', format: MONEY, cell: only((p) => F(linkRef(link.sheets.cf, link.rows.cf.openingCash, p))) })
    plan.add({ key: 'cash.operating', label: 'Cash from operating activities (after interest and tax)', format: MONEY, cell: only((p) => F(linkRef(link.sheets.cf, link.rows.cf.operating, p))) })
    plan.add({ key: 'cash.investing', label: 'Cash from investing activities', format: MONEY, cell: only((p) => F(linkRef(link.sheets.cf, link.rows.cf.investing, p))) })
    plan.add({ key: 'cash.equity', label: 'Share issuance and dividends', format: MONEY, cell: only((p) => F(`${linkRef(link.sheets.cf, link.rows.cf.shareIssuance, p)}+${linkRef(link.sheets.cf, link.rows.cf.dividends, p)}`)) })
    if (hasPik || amortKeys.length) plan.add({ key: 'cash.nonCash', label: 'Non-cash interest added back (PIK, fee amortisation)', format: MONEY, cell: only((p) => F(sums([...pikKeys, ...amortKeys], p))) })
  } else {
    plan.add({ key: 'cash.opening', label: 'Opening cash', format: MONEY, cell: only((p) => F(p === first ? N('OpeningCash') : prev('cash.after', p))) })
    const row = plan.add({ key: 'cash.available', label: 'Cash flow available for debt service (before interest and debt flows)', format: MONEY, cell: only((p) => ({ input: valueAt(o.cashFlow, p - first) })) })
    nameRow('CashFlow', row, 'Cash flow available for debt service, per period')
    plan.add({ key: 'cash.interest', label: 'Cash interest paid', format: MONEY, cell: only((p) => F(`-(${sums(cashInterestKeys, p)})`)) })
  }
  if (feesPaidKeys.length) plan.add({ key: 'cash.fees', label: 'Upfront fees paid', format: MONEY, cell: only((p) => F(`-(${sums(feesPaidKeys, p)})`)) })
  const beforeParts = link
    ? ['cash.opening', 'cash.operating', 'cash.investing', 'cash.equity', ...(hasPik || amortKeys.length ? ['cash.nonCash'] : []), ...(feesPaidKeys.length ? ['cash.fees'] : [])]
    : ['cash.opening', 'cash.available', 'cash.interest', ...(feesPaidKeys.length ? ['cash.fees'] : [])]
  plan.add({ key: 'cash.before', label: 'Cash before debt drawdowns and repayments', bold: true, format: MONEY, cell: only((p) => F(beforeParts.map((key) => at(key, p)).join('+'))) })
  if (terms.length) {
    plan.add({ key: 'cash.draws', label: 'Term drawdowns', format: MONEY, cell: only((p) => F(sums(terms.map((x) => `t${x.i}.draws`), p))) })
    plan.add({ key: 'cash.mandatory', label: 'Scheduled repayments', format: MONEY, cell: only((p) => F(`-(${sums(terms.map((x) => `t${x.i}.mandatory`), p)})`)) })
  }
  plan.add({ key: 'cash.scheduled', label: 'Cash after scheduled debt service', bold: true, format: MONEY, cell: only((p) => F(terms.length ? `${at('cash.before', p)}+${at('cash.draws', p)}+${at('cash.mandatory', p)}` : at('cash.before', p))) })
  const rk = revolverIndex >= 0 ? `t${revolverIndex}` : null
  if (rk) {
    plan.add({ key: 'cash.revolverDraw', label: 'Revolver drawn (to keep the minimum cash)', format: MONEY, cell: only((p) => F(at(`${rk}.draws`, p))) })
    plan.add({ key: 'cash.revolverRepay', label: 'Revolver repaid (from cash over the minimum)', format: MONEY, cell: only((p) => F(`-${at(`${rk}.repayments`, p)}`)) })
  }
  const afterRevolver = (p: number) => (rk ? `${at('cash.scheduled', p)}+${at('cash.revolverDraw', p)}+${at('cash.revolverRepay', p)}` : at('cash.scheduled', p))
  if (sweepers.length) {
    plan.add({ key: 'cash.excess', label: 'Excess cash over the minimum (for the sweep)', format: MONEY, cell: only((p) => F(`MAX(0,${afterRevolver(p)}-${N('MinCash')})`)) })
    plan.add({ key: 'cash.sweep', label: 'Cash sweep repayments', format: MONEY, cell: only((p) => F(`-(${sums(sweepers.map((x) => `t${x.i}.sweep`), p)})`)) })
  }
  plan.add({ key: 'cash.after', label: 'Cash after debt flows', total: true, format: MONEY, cell: only((p) => F(sweepers.length ? `${afterRevolver(p)}+${at('cash.sweep', p)}` : afterRevolver(p))) })
  if (link) plan.add({ key: 'cash.ebitda', label: 'EBITDA', format: MONEY, cell: only((p) => F(linkRef(link.sheets.is, link.rows.is.ebitda, p))) })
  else if (o.ebitda) plan.add({ key: 'cash.ebitda', label: 'EBITDA', format: MONEY, cell: only((p) => ({ input: valueAt(o.ebitda, p - first) })) })

  // ================================================================ tranches
  o.tranches.forEach((t, i) => {
    const s = slugs[i]
    const k = `t${i}`
    const key = (x: string) => `${k}.${x}`
    plan.add({})
    plan.add({ label: `${t.name.trim()} (${KIND_TEXT[t.kind]})`, heading: true })
    plan.add({ key: key('opening'), label: 'Opening balance', format: MONEY, cell: only((p) => F(p === first ? N(`${s}_Opening`) : prev(key('closing'), p))) })
    const rateAt = (p: number) => (t.rate.kind === 'fixed' ? N(`${s}_Rate`) : at(key('rate'), p))
    const balanceBeforeRepay = (p: number) => `${at(key('opening'), p)}+${at(key('draws'), p)}${t.pikRate ? `+${at(key('pik'), p)}` : ''}`
    if (t.kind === 'revolver') {
      const limit = N(`${s}_Limit`)
      plan.add({ key: key('draws'), label: 'Drawn', format: MONEY, cell: only((p) => F(`MIN(MAX(0,${limit}-${at(key('opening'), p)}),MAX(0,${N('MinCash')}-${at('cash.scheduled', p)}))`)) })
      plan.add({ key: key('repayments'), label: 'Repaid', format: MONEY, cell: only((p) => F(`MIN(${at(key('opening'), p)},MAX(0,${at('cash.scheduled', p)}-${N('MinCash')}))`)) })
      plan.add({ key: key('closing'), label: 'Closing balance', total: true, format: MONEY, cell: only((p) => F(`${at(key('opening'), p)}+${at(key('draws'), p)}-${at(key('repayments'), p)}`)) })
      plan.add({ key: key('undrawn'), label: 'Undrawn (limit − closing balance)', format: MONEY, cell: only((p) => F(`${limit}-${at(key('closing'), p)}`)) })
    } else {
      plan.add({ key: key('draws'), label: 'Drawdowns', format: MONEY, cell: only((p) => ({ input: t.drawAmount && p - first + 1 === t.drawPeriod ? t.drawAmount : 0 })) })
      if (t.pikRate) plan.add({ key: key('pik'), label: 'PIK interest capitalised', format: MONEY, cell: only((p) => F(`${at(key('opening'), p)}*${N(`${s}_PIKRate`)}*${yf}`)) })
      let mandatory: (p: number) => string
      if (t.kind === 'term') {
        mandatory = t.amortisation!.method === 'percent'
          ? (p) => `MIN(${balanceBeforeRepay(p)},${N(`${s}_Amortisation`)}*(${N(`${s}_Opening`)}+SUM(${plan.range(key('draws'), first, p, true)})))`
          : (p) => `MIN(${balanceBeforeRepay(p)},${N(`${s}_Amortisation`)})`
      } else {
        mandatory = (p) => `IF(PERIOD.INDEX(${T})=${N(`${s}_Maturity`)},${balanceBeforeRepay(p)},0)`
      }
      plan.add({ key: key('mandatory'), label: t.kind === 'bullet' ? 'Repayment at maturity' : 'Scheduled repayment', format: MONEY, cell: only((p) => F(mandatory(p))) })
      if (t.sweepPercent) {
        const position = sweepers.findIndex((x) => x.i === i)
        const earlier = sweepers.slice(0, position).map((x) => `t${x.i}.sweep`)
        plan.add({ key: key('sweep'), label: 'Cash sweep', format: MONEY, cell: only((p) => F(`MIN(${balanceBeforeRepay(p)}-${at(key('mandatory'), p)},${N(`${s}_Sweep`)}*MAX(0,${at('cash.excess', p)}${earlier.length ? `-(${sums(earlier, p)})` : ''}))`)) })
      }
      plan.add({ key: key('repayments'), label: 'Repayments', format: MONEY, cell: only((p) => F(t.sweepPercent ? `${at(key('mandatory'), p)}+${at(key('sweep'), p)}` : at(key('mandatory'), p))) })
      plan.add({ key: key('closing'), label: 'Closing balance', total: true, format: MONEY, cell: only((p) => F(`${balanceBeforeRepay(p)}-${at(key('repayments'), p)}`)) })
    }
    nameRow(`${s}_Closing`, plan.row(key('closing')), `${t.name}: closing balance per period`)
    if (t.rate.kind === 'base') plan.add({ key: key('rate'), label: 'Interest rate (base rate + margin)', format: PCT, cell: only((p) => F(`${at('baseRate', p)}+${N(`${s}_Margin`)}`)) })
    const average = t.basis === 'average' && breaker
    plan.add({
      key: key('cashInterest'),
      label: average ? 'Cash interest (on the average balance; opening balance while CircBreaker is 0)' : 'Cash interest (on the opening balance)',
      format: MONEY,
      cell: only((p) => F(average
        ? `IF(${breakerName}=1,AVERAGE(${at(key('opening'), p)},${at(key('closing'), p)}),${at(key('opening'), p)})*${rateAt(p)}*${yf}`
        : `${at(key('opening'), p)}*${rateAt(p)}*${yf}`)),
    })
    nameRow(`${s}_Interest`, plan.row(key('cashInterest')), `${t.name}: cash interest per period`)
    if (t.fee?.percent) {
      const fee = N(`${s}_Fee`)
      plan.add({
        key: key('feesPaid'), label: 'Upfront fee paid', format: MONEY,
        cell: only((p) => F(t.kind === 'revolver'
          ? `IF(PERIOD.INDEX(${T})=${first + 1},${fee}*${N(`${s}_Limit`)},0)`
          : `${fee}*(${at(key('draws'), p)}+IF(PERIOD.INDEX(${T})=${first + 1},${N(`${s}_Opening`)},0))`)),
      })
      const cumulative = (p: number) => `SUM(${plan.range(key('feesPaid'), first, p, true)})`
      plan.add({
        key: key('feeAmort'), label: 'Fee amortisation (straight line)', format: MONEY,
        cell: only((p) => F(p === first
          ? `MIN(${at(key('feesPaid'), p)},${cumulative(p)}*${yf}/${N(`${s}_FeeYears`)})`
          : `MIN(${prev(key('unamortised'), p)}+${at(key('feesPaid'), p)},${cumulative(p)}*${yf}/${N(`${s}_FeeYears`)})`)),
      })
      plan.add({ key: key('unamortised'), label: 'Unamortised fees', format: MONEY, cell: only((p) => F(`${cumulative(p)}-SUM(${plan.range(key('feeAmort'), first, p, true)})`)) })
    }
  })

  // ================================================================ totals and ratios
  plan.add({})
  plan.add({ label: 'Debt by tranche (closing balance)', heading: true })
  const closingLines = o.tranches.map((t, i) => plan.add({ key: `totals.t${i}`, label: t.name.trim(), format: MONEY, cell: only((p) => F(at(`t${i}.closing`, p))) }))
  void closingLines
  plan.add({ key: 'totals.debt', label: 'Total debt', total: true, format: MONEY, cell: only((p) => F(`SUM(${plan.letter(p)}${plan.row('totals.t0') + 1}:${plan.letter(p)}${plan.row(`totals.t${o.tranches.length - 1}`) + 1})`)) })
  nameRow('Total', plan.row('totals.debt'), 'Total debt per period (debt schedule)')
  plan.add({})
  plan.add({ label: 'Interest expense', heading: true })
  plan.add({ key: 'totals.cashInterest', label: 'Cash interest', format: MONEY, cell: only((p) => F(sums(cashInterestKeys, p))) })
  if (pikKeys.length) plan.add({ key: 'totals.pik', label: 'PIK interest (capitalised)', format: MONEY, cell: only((p) => F(sums(pikKeys, p))) })
  if (amortKeys.length) plan.add({ key: 'totals.feeAmort', label: 'Fee amortisation', format: MONEY, cell: only((p) => F(sums(amortKeys, p))) })
  const interestLast = amortKeys.length ? 'totals.feeAmort' : pikKeys.length ? 'totals.pik' : 'totals.cashInterest'
  plan.add({ key: 'totals.interest', label: 'Total interest expense', total: true, format: MONEY, cell: only((p) => F(`SUM(${plan.letter(p)}${plan.row('totals.cashInterest') + 1}:${plan.letter(p)}${plan.row(interestLast) + 1})`)) })
  nameRow('Interest', plan.row('totals.interest'), 'Total interest expense per period (debt schedule)')
  plan.add({})
  plan.add({ label: 'Ratios', heading: true })
  if (amortKeys.length) {
    plan.add({ key: 'totals.unamortised', label: 'Unamortised fees', format: MONEY, cell: only((p) => F(sums(amortKeys.map((x) => x.replace('.feeAmort', '.unamortised')), p))) })
    plan.add({ key: 'totals.carrying', label: 'Debt, net of unamortised fees (carrying amount)', format: MONEY, cell: only((p) => F(`${at('totals.debt', p)}-${at('totals.unamortised', p)}`)) })
  }
  plan.add({ key: 'totals.netDebt', label: 'Net debt (total debt − cash)', format: MONEY, cell: only((p) => F(`${at('totals.debt', p)}-${at('cash.after', p)}`)) })
  nameRow('NetDebt', plan.row('totals.netDebt'), 'Net debt per period (debt schedule)')
  if (plan.has('cash.ebitda')) {
    plan.add({ key: 'totals.leverage', label: 'Net debt / EBITDA (x, EBITDA a year)', format: FMT.multiple, cell: only((p) => F(`IF(${at('cash.ebitda', p)}<=0,"n/a",${at('totals.netDebt', p)}/(${at('cash.ebitda', p)}/PERIOD.DAYS(${T})*${DIY}))`)) })
    plan.add({ key: 'totals.cover', label: 'Interest cover (x, EBITDA / cash interest)', format: FMT.multiple, cell: only((p) => F(`IF(${at('totals.cashInterest', p)}<=0,"n/a",${at('cash.ebitda', p)}/${at('totals.cashInterest', p)})`)) })
  }

  // ================================================================ the model link and checks
  const more: Planned['more'] = []
  const checkKeys: string[] = []
  const tests: Planned['tests'] = []
  if (link) {
    plan.add({})
    plan.add({ label: `Into the model (${link.sheets.schedules.name})`, heading: true, note: 'Debt drawn on the cash flow includes capitalised PIK and fee amortisation (non-cash, also in interest), net of fees paid; the model carries debt net of unamortised fees.' })
    const drawParts = [...terms.map((x) => `t${x.i}.draws`), ...(rk ? [`${rk}.draws`] : []), ...pikKeys, ...amortKeys]
    plan.add({ key: 'model.draws', label: 'Drawdowns, PIK and fee amortisation, less fees paid', format: MONEY, cell: only((p) => F(`${sums(drawParts, p)}${feesPaidKeys.length ? `-(${sums(feesPaidKeys, p)})` : ''}`)) })
    plan.add({ key: 'model.repayments', label: 'Repayments', format: MONEY, cell: only((p) => F(sums(o.tranches.map((_, i) => `t${i}.repayments`), p))) })
    plan.add({})
    plan.add({ label: 'Checks', heading: true, note: 'Both rows should be 0 in every period.' })
    const carrying = amortKeys.length ? 'totals.carrying' : 'totals.debt'
    plan.add({ key: 'check.debt', label: `Debt check (${link.sheets.bs.name} debt − this schedule)`, format: MONEY, cell: only((p) => masked(`${linkRef(link.sheets.bs, link.rows.bs.debt, p)}-${at(carrying, p)}`)) })
    plan.add({ key: 'check.cash', label: `Cash check (${link.sheets.cf.name} ending cash − cash after debt flows)`, format: MONEY, cell: only((p) => masked(`${linkRef(link.sheets.cf, link.rows.cf.endingCash, p)}-${at('cash.after', p)}`)) })
    checkKeys.push('check.debt', 'check.cash')

    // Rewire the model: Schedules' drawdowns, repayments and interest in the forecast columns.
    const debtSheet = quoteSheet(sheetName)
    const ref = (key: string, p: number) => `${debtSheet}!${plan.at(key, p)}`
    const sched: Record<number, Record<number, ICellData>> = {}
    const put = (cells: Record<number, Record<number, ICellData>>, row: number, column: number, cell: ICellData) => {
      ;(cells[row] ??= {})[column] = cell
    }
    const lc = link.labelColumn
    const linkStyle = styled('link', MONEY)
    for (const p of computed) {
      put(sched, link.rows.schedules.drawdowns, tl.columns[p], { f: `=${ref('model.draws', p)}`, s: linkStyle })
      put(sched, link.rows.schedules.repayments, tl.columns[p], { f: `=-${ref('model.repayments', p)}`, s: linkStyle })
      put(sched, link.rows.schedules.interest, tl.columns[p], { f: `=${ref('totals.interest', p)}`, s: linkStyle })
    }
    put(sched, link.rows.schedules.drawdowns, lc, { v: `Drawdowns, PIK and fee amortisation, less fees ${LINK_MARK}${sheetName})`, t: 1, s: styled('label') })
    put(sched, link.rows.schedules.repayments, lc, { v: `Repayments ${LINK_MARK}${sheetName})`, t: 1, s: styled('label') })
    put(sched, link.rows.schedules.interest, lc, { v: `Interest expense ${LINK_MARK}${sheetName})`, t: 1, s: styled('label') })
    more.push({ sheetId: link.sheets.schedules.id, cells: sched })
    if (link.sheets.assumptions && link.rows.assumptions) {
      const a: Record<number, Record<number, ICellData>> = {}
      const unused = (row: number | undefined, text: string) => {
        if (row !== undefined) put(a, row, lc, { v: `${text} — not used: debt comes from ${sheetName}`, t: 1, s: styled('note') })
      }
      unused(link.rows.assumptions.newBorrowing, 'New borrowing')
      unused(link.rows.assumptions.repayment, 'Scheduled repayment')
      unused(link.rows.assumptions.interestRate, 'Interest rate')
      if (Object.keys(a).length) more.push({ sheetId: link.sheets.assumptions.id, cells: a })
    }
  } else if (rk) {
    plan.add({})
    plan.add({ label: 'Checks', heading: true, note: 'Should be 0 in every period.' })
    plan.add({ key: 'check.limit', label: 'Revolver above its limit (by)', format: MONEY, cell: only((p) => masked(`MAX(0,${at(`${rk}.closing`, p)}-${N(`${slugs[revolverIndex]}_Limit`)})`)) })
    checkKeys.push('check.limit')
  }
  for (const key of checkKeys) {
    const label = key === 'check.debt' ? 'Debt schedule ties to the balance sheet' : key === 'check.cash' ? 'Debt schedule cash ties to the cash flow' : 'Revolver within its limit'
    tests.push({ name: `${label} (${sheetName})`, range: `${quoteSheet(sheetName)}!${columnLabel(tl.columns[first])}${plan.row(key) + 1}:${columnLabel(tl.columns[last])}${plan.row(key) + 1}`, message: `${label}: the check row is not 0.` })
  }

  // ================================================================ title and header lines
  const noteColumn = tl.columns[tl.columns.length - 1] + 2
  const cells = plan.cells(noteColumn)
  const put = (row: number, column: number, cell: ICellData) => {
    ;(cells[row] ??= {})[column] = cell
  }
  put(startRow, site.labelColumn, { v: link ? `Debt schedule — linked into the ${link.title.replace(/^Three-statement model/, 'three-statement model')}` : 'Debt schedule', t: 1, s: styled('title') })
  put(startRow + 1, site.labelColumn, { v: `Blue cells are inputs, black cells formulas, green cells links to other sheets. Calculated from period ${first + 1} to ${last + 1} of timeline ${tl.timeline.name}.`, t: 1, s: styled('note') })
  if (!site.newTimeline) {
    const tlSheet = workbook.getSheetBySheetId(tl.timeline.sheetId)!.getName()
    const headerRow = (key: string) => tl.timeline.anchor.row + HEADER_ROWS.findIndex((r) => r.key === key)
    const lines: Array<[string, number, string | undefined]> = [['Period ending', headerRow('End'), FMT.date], ['A/F', headerRow('AF'), undefined]]
    lines.forEach(([text, row, format], j) => {
      put(startRow + 3 + j, site.labelColumn, { v: text, t: 1, s: styled('header') })
      tl.columns.forEach((column) => put(startRow + 3 + j, column, { f: `=${quoteSheet(tlSheet)}!${columnLabel(column)}$${row + 1}`, s: { ...styled('link', format, true), ht: 3 } }))
    })
  }
  return { site, plan, cells, more, names, nameMap, tests, slugs, computed, breaker, scenarioInputs, noteColumn, checkKeys }
}

/** The block's size and place for the dialog (throws the problem when it cannot be built). */
export function previewDebt(api: FUniver, o: DebtOptions): DebtPreview {
  const planned = planDebt(api, o, 'preview')
  const workbook = workbookOf(injectorOf(api), o.unitId)
  const rows = Object.keys(planned.cells).map(Number)
  return {
    sheetName: planned.site.sheet.name,
    isNewSheet: planned.site.sheet.isNew,
    firstRow: Math.min(...rows),
    lastRow: Math.max(...rows),
    firstColumn: planned.site.labelColumn,
    lastColumn: planned.noteColumn,
    periods: planned.computed.length,
    overwrites: planned.site.sheet.isNew ? 0 : overwrites(workbook, planned.site.sheet.id, planned.cells),
    breaker: planned.breaker || !o.tranches.some((t) => t.basis === 'average'),
  }
}

let runs = 0

/**
 * Builds the debt schedule as one undo step and returns where everything is. Throws (changing
 * nothing) on bad options. When `o.link` is given, the model's term loan is replaced.
 */
export async function buildDebtSchedule(api: FUniver, o: DebtOptions, deps: BlockDependencies = {}): Promise<DebtSchedule> {
  const runId = `${++runs}-${Math.random().toString(36).slice(2, 8)}`
  const planned = planDebt(api, o, runId)
  const { site, plan } = planned
  const injector = injectorOf(api)
  const workbook = workbookOf(injector, o.unitId)
  const unitId = workbook.getUnitId()
  if (!site.sheet.isNew) {
    const n = overwrites(workbook, site.sheet.id, planned.cells)
    if (n) throw new Error(`The block would write over ${n} cell${n === 1 ? '' : 's'} with something in ${n === 1 ? 'it' : 'them'}: choose another place or a new sheet.`)
  }
  const tl = site.timeline
  const lastColumn = planned.noteColumn
  const widths: Record<number, number> = { [site.labelColumn]: 460 }
  for (const c of tl.columns) widths[c] = 92
  const tests = await writeBlock(api, {
    unitId,
    label: DEBT_LABEL,
    group: 'debt-schedule',
    site,
    cells: planned.cells,
    sheetShape: { rowCount: Math.max(200, plan.endRow + 40), columnCount: Math.max(26, lastColumn + 6), widths, freeze: { rows: site.newTimeline ? site.newTimeline.anchor.row + HEADER_ROWS.length : site.startRow + 5, columns: site.labelColumn + 1 } },
    more: planned.more,
    names: planned.names,
    tests: planned.tests,
  }, deps)
  const resolved = getTimeline(unitId, tl.timeline.name) ?? tl
  const rows = plan.rows
  const opt = (key: string) => rows[key]
  const tranches = o.tranches.map((t, i) => {
    const k = (x: string) => opt(`t${i}.${x}`)
    const tr: TrancheRows = { opening: k('opening'), draws: k('draws'), repayments: k('repayments'), closing: k('closing'), cashInterest: k('cashInterest') }
    for (const [field, key] of [['pik', 'pik'], ['mandatory', 'mandatory'], ['sweep', 'sweep'], ['rate', 'rate'], ['feesPaid', 'feesPaid'], ['feeAmortisation', 'feeAmort'], ['unamortised', 'unamortised'], ['undrawn', 'undrawn']] as const) {
      if (k(key) !== undefined) tr[field] = k(key)
    }
    return { name: t.name, slug: planned.slugs[i], kind: t.kind, rows: tr }
  })
  const pick = (prefix: string) => Object.fromEntries(Object.entries(rows).filter(([k]) => k.startsWith(prefix)).map(([k, v]) => [k.slice(prefix.length), v]))
  const sheetName = site.sheet.name
  return {
    unitId,
    sheet: { id: site.sheet.id, name: sheetName },
    timeline: { name: resolved.timeline.name, columns: resolved.columns, computed: planned.computed },
    startRow: site.startRow,
    endRow: plan.endRow,
    labelColumn: site.labelColumn,
    rows,
    tranches,
    totals: {
      debt: rows['totals.debt'], cashInterest: rows['totals.cashInterest'], interest: rows['totals.interest'], netDebt: rows['totals.netDebt'],
      ...(opt('totals.pik') !== undefined ? { pikInterest: rows['totals.pik'] } : {}),
      ...(opt('totals.feeAmort') !== undefined ? { feeAmortisation: rows['totals.feeAmort'] } : {}),
      ...(opt('totals.unamortised') !== undefined ? { unamortised: rows['totals.unamortised'], carrying: rows['totals.carrying'] } : {}),
      ...(opt('totals.leverage') !== undefined ? { leverage: rows['totals.leverage'], cover: rows['totals.cover'] } : {}),
    },
    cash: pick('cash.'),
    checks: pick('check.'),
    names: planned.nameMap,
    linked: !!o.link,
    scenarioInputs: planned.scenarioInputs,
    tests,
    breaker: planned.breaker,
    a1: (key, period) => {
      const row = rows[key]
      if (row === undefined) throw new Error(`The debt schedule has no line ${key}.`)
      return `${quoteSheet(sheetName)}!${columnLabel(resolved.columns[period])}${row + 1}`
    },
  }
}

/** Periods per year of a timeline (for help text). */
export const periodsPerYear = (t: ResolvedTimeline): number => 12 / MONTHS_PER_PERIOD[t.timeline.periodicity]
