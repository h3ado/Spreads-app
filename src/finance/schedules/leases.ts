/**
 * Lease schedule (Finance › Build Model › Schedules › Leases…), IFRS 16 or ASC 842: the payment
 * schedule (blue, per period), the lease liability (opening, interest, payment, closing) with its
 * current / non-current split, and the right-of-use asset. ONE undo step ("Build lease schedule").
 *
 * - Rate per period = (1 + annual rate)^(months per period ÷ 12) − 1.
 * - Liability at commencement (start of period c) = NPV(rate, payments) × (1 + rate)^(c − 1), times
 *   (1 + rate) once more when payments are in advance (paid at the start of each period).
 * - Interest = opening × rate (arrears) or (opening − payment) × rate (advance); closing = opening
 *   + interest − payment.
 * - ROU asset at commencement = liability + initial direct costs − incentives received.
 *   IFRS 16 and ASC 842 finance leases amortise it straight-line over the term. ASC 842 operating
 *   leases book one straight-line lease cost ((payments + direct costs − incentives) ÷ term); the
 *   ROU asset's amortisation is that cost less the liability's interest (the plug), so both reach 0
 *   at the end of the term.
 * - Current portion = closing − the closing a year (periods per year) later; the rest is non-current.
 *
 * Linked into a three-statement model (optional, needs its debt rows): at commencement the ROU
 * asset goes into Capex and the liability into Drawdowns (net: the direct costs paid less the
 * incentives received, in cash); then Depreciation += ROU amortisation, Interest expense += interest,
 * Repayments −= principal. The model's own roll-forwards are unchanged, so it still balances
 * (the CF shows the recognition gross in investing and financing).
 *
 * No UI imports: runs headless (tests/finance/schedules.test.ts).
 */
import type { FUniver, ICellData } from '@univerjs/presets'
import { columnLabel } from '../../audit/formula/parse'
import {
  absCell, absRow, type BlockDependencies, type BlockPlacement, type BlockTimeline, finite, freePrefix, injectorOf, quoteSheet, resolveSite, RowPlan, type Spec, styled,
  timelineProblem, tlArg, workbookOf,
} from '../blocks/common'
import { FMT } from '../templates/builder'
import { MONTHS_PER_PERIOD } from '../timeline/model'
import {
  bodyStart, type Cells, forecastColumns, headerLinks, mergeMore, type ModelTarget, modelRow, previewOf, rewriteRow, type Schedule, type SchedulePlanned,
  type SchedulePreview, writeSchedule,
} from './common'

export const LEASE_LABEL = 'Build lease schedule'

export type LeaseStandard = 'ifrs16' | 'asc842-finance' | 'asc842-operating'
export const STANDARD_LABEL: Record<LeaseStandard, string> = {
  ifrs16: 'IFRS 16',
  'asc842-finance': 'ASC 842 finance lease',
  'asc842-operating': 'ASC 842 operating lease',
}

export interface LeaseOptions {
  unitId?: string
  timeline: BlockTimeline
  placement: BlockPlacement
  name: string
  standard: LeaseStandard
  /** Period number (1-based) the lease starts in. */
  commencement: number
  /** Number of periods. */
  term: number
  /** Payment per period in the first year. */
  payment: number
  /** Increase a year (0.03 = 3%), applied every 12 months. */
  escalation: number
  timing: 'advance' | 'arrears'
  /** Discount rate a year (the rate implicit in the lease, or the incremental borrowing rate). */
  rate: number
  initialDirectCosts: number
  incentives: number
  link?: ModelTarget | null
}

export function defaultLeaseOptions(today = new Date()): LeaseOptions {
  return {
    timeline: { kind: 'new', firstPeriodStart: `${today.getFullYear()}-01-01`, periodicity: 'quarter', count: 20, fiscalYearEndMonth: 12 },
    placement: { kind: 'new-sheet' },
    name: 'Office lease',
    standard: 'ifrs16',
    commencement: 1,
    term: 16,
    payment: 25,
    escalation: 0.03,
    timing: 'advance',
    rate: 0.06,
    initialDirectCosts: 5,
    incentives: 10,
  }
}

export function leaseProblem(o: LeaseOptions): string | null {
  const t = timelineProblem(o.timeline)
  if (t) return t
  if (o.link && (o.timeline.kind !== 'existing' || o.timeline.name.toLowerCase() !== o.link.timelineName.toLowerCase())) return 'A schedule linked into a model uses the model’s timeline.'
  if (!o.name.trim()) return 'Give the lease a name.'
  if (o.name.length > 40) return 'The name can be at most 40 characters.'
  if (!(o.standard in STANDARD_LABEL)) return 'Choose IFRS 16 or ASC 842.'
  if (!Number.isInteger(o.commencement) || o.commencement < 1) return 'The commencement period is a period number from 1.'
  if (!Number.isInteger(o.term) || o.term < 1) return 'The term is a whole number of periods.'
  if (o.timeline.kind === 'new' && o.commencement + o.term - 1 > o.timeline.count) return `The lease runs past the timeline’s ${o.timeline.count} periods: add periods or shorten the term.`
  if (!finite(o.payment) || o.payment <= 0) return 'The payment is more than 0.'
  if (!finite(o.escalation) || o.escalation < -0.5 || o.escalation > 1) return 'The escalation is −50% to 100% a year.'
  if (!finite(o.rate) || o.rate < 0 || o.rate > 1) return 'The discount rate is 0% to 100% a year.'
  if (!finite(o.initialDirectCosts) || o.initialDirectCosts < 0) return 'Initial direct costs are 0 or more.'
  if (!finite(o.incentives) || o.incentives < 0) return 'Incentives are 0 or more.'
  return null
}

const MONEY = FMT.money

function planLease(api: FUniver, o: LeaseOptions, runId: string): SchedulePlanned {
  const problem = leaseProblem(o)
  if (problem) throw new Error(problem)
  const injector = injectorOf(api)
  const workbook = workbookOf(injector, o.unitId)
  const unitId = workbook.getUnitId()
  const site = resolveSite(injector, workbook, { timeline: o.timeline, placement: o.placement, base: 'Leases', runId })
  const tl = site.timeline
  if (site.labelColumn >= tl.columns[0]) throw new Error('The block’s labels must be left of the timeline’s first period column: choose a cell further left, or a new sheet.')
  const n = tl.periods.length
  if (o.commencement + o.term - 1 > n) throw new Error(`The lease runs past the timeline’s ${n} periods: add periods or shorten the term.`)
  const T = tlArg(tl)
  const months = MONTHS_PER_PERIOD[tl.timeline.periodicity]
  const perYear = 12 / months
  const keys = ['Rate', 'PeriodRate', 'Start', 'Term', 'Advance', 'IDC', 'Incentives', 'Liability0', 'ROU0', 'Payments', 'Interest', 'Liability', 'Current', 'NonCurrent', 'ROU', 'Amortisation', 'Cost', 'Check']
  const prefix = freePrefix(injector, unitId, 'Lease', (pre) => keys.map((k) => `${pre}_${k}`))
  const N = (key: string) => `${prefix}_${key}`
  const sheetName = site.sheet.name
  const plan = new RowPlan(bodyStart(site), site.labelColumn, tl.columns)
  const names: SchedulePlanned['names'] = []
  const nameMap: Record<string, string> = {}
  const nameCell = (key: string, row: number, comment: string) => {
    names.push({ name: N(key), ref: absCell(sheetName, row, tl.columns[0]), comment })
    nameMap[key] = N(key)
  }
  const nameRow = (key: string, row: number, comment: string) => {
    names.push({ name: N(key), ref: absRow(sheetName, row, tl.columns[0], tl.columns[n - 1]), comment })
    nameMap[key] = N(key)
  }
  const F = (f: string): Spec => ({ f })
  const at = (key: string, p: number) => plan.at(key, p)
  const IDX = `PERIOD.INDEX(${T})`
  const inTerm = `AND(${IDX}>=${N('Start')},${IDX}<=${N('Start')}+${N('Term')}-1)`
  const operating = o.standard === 'asc842-operating'
  const lease = o.name.trim()

  plan.add({ label: `${lease} — ${STANDARD_LABEL[o.standard]}`, heading: true, note: 'Blue cells are inputs; edit the payment row period by period (escalations, rent-free periods).' })
  nameCell('Rate', plan.add({ key: 'set.rate', label: 'Discount rate a year', format: '0.00%', single: { input: o.rate } }), 'Lease discount rate a year')
  nameCell('PeriodRate', plan.add({ key: 'set.periodRate', label: `Discount rate per period ((1 + rate)^(${months}/12) − 1)`, format: '0.0000%', single: F(`(1+${N('Rate')})^(${months}/12)-1`) }), 'Lease discount rate per period')
  nameCell('Start', plan.add({ key: 'set.start', label: 'Commencement (period number)', format: '0', single: { input: o.commencement } }), 'Period the lease starts in')
  nameCell('Term', plan.add({ key: 'set.term', label: 'Term (periods)', format: '0', single: { input: o.term } }), 'Lease term in periods')
  nameCell('Advance', plan.add({ key: 'set.advance', label: 'Payments in advance (1) or in arrears (0)', format: '0', single: { input: o.timing === 'advance' ? 1 : 0 } }), 'Lease payments in advance (1) or arrears (0)')
  nameCell('IDC', plan.add({ key: 'set.idc', label: 'Initial direct costs', format: MONEY, single: { input: o.initialDirectCosts } }), 'Lease initial direct costs')
  nameCell('Incentives', plan.add({ key: 'set.incentives', label: 'Lease incentives received', format: MONEY, single: { input: o.incentives } }), 'Lease incentives received')
  plan.add({})
  const payments = (p: number) => {
    const k = p + 1 - o.commencement
    if (k < 0 || k >= o.term) return 0
    return Math.round(o.payment * (1 + o.escalation) ** Math.floor(k / perYear) * 1e6) / 1e6
  }
  nameRow('Payments', plan.add({ key: 'pay', label: `Lease payments (${o.timing === 'advance' ? 'at the start' : 'at the end'} of each period)`, format: MONEY, cell: (p) => ({ input: payments(p) }) }), 'Lease payments per period')
  const whole = plan.range('pay', 0, n - 1)
  nameCell('Liability0', plan.add({ key: 'liability0', label: 'Lease liability at commencement (present value of the payments)', format: MONEY, single: F(`NPV(${N('PeriodRate')},${whole})*(1+${N('PeriodRate')})^(${N('Start')}-1+${N('Advance')})`) }), 'Lease liability at commencement')
  nameCell('ROU0', plan.add({ key: 'rou0', label: 'Right-of-use asset at commencement (liability + direct costs − incentives)', format: MONEY, single: F(`${N('Liability0')}+${N('IDC')}-${N('Incentives')}`) }), 'Right-of-use asset at commencement')

  plan.add({})
  plan.add({ label: 'Lease liability', heading: true })
  plan.add({ key: 'liab.recognised', label: 'Recognised at commencement', format: MONEY, cell: () => F(`IF(${IDX}=${N('Start')},${N('Liability0')},0)`) })
  plan.add({ key: 'liab.opening', label: 'Opening', format: MONEY, cell: (p) => F(p === 0 ? at('liab.recognised', p) : `${at('liab.closing', p - 1)}+${at('liab.recognised', p)}`) })
  nameRow('Interest', plan.add({ key: 'liab.interest', label: 'Interest', format: MONEY, cell: (p) => F(`IF(${N('Advance')}=1,${at('liab.opening', p)}-${at('pay', p)},${at('liab.opening', p)})*${N('PeriodRate')}`) }), 'Interest on the lease liability per period')
  plan.add({ key: 'liab.payment', label: 'Payment', format: MONEY, cell: (p) => F(at('pay', p)) })
  plan.add({ key: 'liab.principal', label: 'of which principal (payment − interest)', format: MONEY, cell: (p) => F(`${at('liab.payment', p)}-${at('liab.interest', p)}`) })
  nameRow('Liability', plan.add({ key: 'liab.closing', label: 'Closing lease liability', total: true, format: MONEY, cell: (p) => F(`${at('liab.opening', p)}+${at('liab.interest', p)}-${at('liab.payment', p)}`) }), 'Lease liability at each period end')
  const closingRange = plan.range('liab.closing', 0, n - 1)
  nameRow('Current', plan.add({ key: 'liab.current', label: `Current portion (falls due within a year: ${perYear} period${perYear === 1 ? '' : 's'})`, format: MONEY, cell: (p) => F(`${at('liab.closing', p)}-IF(${IDX}+${perYear}>${n},0,INDEX(${closingRange},${IDX}+${perYear}))`) }), 'Current lease liability per period')
  nameRow('NonCurrent', plan.add({ key: 'liab.nonCurrent', label: 'Non-current portion', format: MONEY, cell: (p) => F(`${at('liab.closing', p)}-${at('liab.current', p)}`) }), 'Non-current lease liability per period')

  plan.add({})
  plan.add({ label: 'Right-of-use asset', heading: true, note: operating ? 'ASC 842 operating lease: one straight-line lease cost; the ROU amortisation is that cost less the interest.' : 'Amortised straight-line over the term.' })
  plan.add({ key: 'rou.recognised', label: 'Recognised at commencement', format: MONEY, cell: () => F(`IF(${IDX}=${N('Start')},${N('ROU0')},0)`) })
  plan.add({ key: 'rou.opening', label: 'Opening', format: MONEY, cell: (p) => F(p === 0 ? at('rou.recognised', p) : `${at('rou.closing', p - 1)}+${at('rou.recognised', p)}`) })
  if (operating) {
    nameRow('Cost', plan.add({ key: 'pl.cost', label: 'Straight-line lease cost ((payments + direct costs − incentives) ÷ term)', format: MONEY, cell: () => F(`IF(${inTerm},(SUM(${whole})+${N('IDC')}-${N('Incentives')})/${N('Term')},0)`) }), 'Single straight-line lease cost per period (ASC 842 operating)')
    nameRow('Amortisation', plan.add({ key: 'rou.amortisation', label: 'Amortisation (lease cost − interest)', format: MONEY, cell: (p) => F(`${at('pl.cost', p)}-${at('liab.interest', p)}`) }), 'ROU asset amortisation per period')
  } else {
    nameRow('Amortisation', plan.add({ key: 'rou.amortisation', label: 'Amortisation (straight line over the term)', format: MONEY, cell: () => F(`IF(${inTerm},${N('ROU0')}/${N('Term')},0)`) }), 'ROU asset amortisation per period')
  }
  nameRow('ROU', plan.add({ key: 'rou.closing', label: 'Closing right-of-use asset', total: true, format: MONEY, cell: (p) => F(`${at('rou.opening', p)}-${at('rou.amortisation', p)}`) }), 'Right-of-use asset at each period end')

  plan.add({})
  plan.add({ label: 'Income statement', heading: true })
  if (!operating) {
    plan.add({ key: 'pl.interest', label: 'Interest on the lease liability', format: MONEY, cell: (p) => F(at('liab.interest', p)) })
    plan.add({ key: 'pl.amortisation', label: 'Amortisation of the right-of-use asset', format: MONEY, cell: (p) => F(at('rou.amortisation', p)) })
    nameRow('Cost', plan.add({ key: 'pl.total', label: 'Total lease expense', total: true, format: MONEY, cell: (p) => F(`${at('pl.interest', p)}+${at('pl.amortisation', p)}`) }), 'Total lease expense per period')
  } else {
    plan.add({ key: 'pl.total', label: 'Lease cost (operating expense)', total: true, format: MONEY, cell: (p) => F(at('pl.cost', p)) })
  }
  plan.add({})
  nameRow('Check', plan.add({ key: 'check', label: 'Check: liability and ROU asset both 0 at the end of the term', format: MONEY, cell: (p) => F(`IF(${IDX}=${N('Start')}+${N('Term')}-1,IF(ABS(${at('liab.closing', p)})+ABS(${at('rou.closing', p)})<0.000001,0,ABS(${at('liab.closing', p)})+ABS(${at('rou.closing', p)})),0)`) }), 'Lease check: 0 when the liability and ROU asset run off at the end of the term')

  let more: SchedulePlanned['more']
  if (o.link) {
    const find = (label: (l: string) => boolean) => modelRow(api, unitId, o.link!, 'schedules', label)
    const rows = { capex: find((l) => l === 'Capex'), depreciation: find((l) => l.startsWith('Depreciation')), drawdowns: find((l) => l.startsWith('Drawdowns')), repayments: find((l) => l.startsWith('Repayments')), interest: find((l) => l.startsWith('Interest expense')) }
    const missing = Object.entries(rows).filter(([, r]) => r === null).map(([k]) => k)
    if (missing.length) throw new Error(`The model has no ${missing.join(', ')} row on its Schedules sheet: build it with a term loan to link a lease.`)
    const columns = forecastColumns(o.link, unitId)
    const ref = (key: string, c: number) => `${quoteSheet(sheetName)}!${columnLabel(c)}${plan.row(key) + 1}`
    const add = (row: number, key: string, sign: '+' | '-') => rewriteRow(api, unitId, o.link!, 'schedules', row, columns, (c, old) => `(${old})${sign}${ref(key, c)}`, MONEY)
    more = mergeMore([
      add(rows.capex!, 'rou.recognised', '+'),
      add(rows.depreciation!, 'rou.amortisation', '+'),
      add(rows.drawdowns!, 'liab.recognised', '+'),
      add(rows.repayments!, 'liab.principal', '-'),
      add(rows.interest!, 'liab.interest', '+'),
    ])
  }

  const noteColumn = tl.columns[n - 1] + 2
  const cells: Cells = plan.cells(noteColumn)
  const put = (row: number, column: number, cell: ICellData) => {
    ;(cells[row] ??= {})[column] = cell
  }
  put(site.startRow, site.labelColumn, { v: `Lease schedule — ${lease}`, t: 1, s: styled('title') })
  put(site.startRow + 1, site.labelColumn, { v: `${STANDARD_LABEL[o.standard]}. Blue cells are inputs.${o.link ? ` Feeds ${o.link.title}: ROU asset in capex and depreciation, liability in drawdowns, repayments and interest (forecast periods).` : ''}`, t: 1, s: styled('note') })
  headerLinks(api, o.unitId, site, put)
  const range = `${quoteSheet(sheetName)}!${columnLabel(tl.columns[0])}${plan.row('check') + 1}:${columnLabel(tl.columns[n - 1])}${plan.row('check') + 1}`
  return {
    site, plan, cells, names, nameMap, noteColumn, more, columns: tl.columns,
    tests: [{ name: `Lease runs off at the end of its term (${sheetName})`, range, message: 'The lease liability or ROU asset is not 0 at the end of the term.' }],
  }
}

export const previewLease = (api: FUniver, o: LeaseOptions): SchedulePreview => previewOf(api, o.unitId, planLease(api, o, 'preview'))

let runs = 0

export async function buildLease(api: FUniver, o: LeaseOptions, deps: BlockDependencies = {}): Promise<Schedule> {
  return writeSchedule(api, o.unitId, planLease(api, o, `${++runs}-${Math.random().toString(36).slice(2, 8)}`), LEASE_LABEL, 'lease', deps)
}
