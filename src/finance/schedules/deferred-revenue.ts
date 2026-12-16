/**
 * Deferred revenue schedule (Finance › Build Model › Schedules › Deferred Revenue…): contracts
 * (billing amount and date, service start and end, recognition straight-line by day or by month —
 * blue named inputs) give, per period on a timeline, each contract's billings and recognised
 * revenue, and the deferred revenue roll-forward (opening, billings, recognised, closing) with a
 * check row. ONE undo step ("Build deferred revenue schedule").
 *
 * - Daily: amount × days of the service period inside the period ÷ days of the service period.
 * - Monthly: amount × calendar months of the service period inside the period ÷ its months (a
 *   month counts whole when any day of it is in the service period).
 * - Opening balance in the first period: what was billed before the timeline less what was
 *   recognised before it. A negative balance is revenue earned but not yet billed (a contract asset).
 *
 * Linked into a three-statement model (optional): the IS "Revenue" row in the forecast periods
 * reads the recognised revenue (the model's working-capital days still drive its cash timing).
 *
 * No UI imports: runs headless (tests/finance/schedules.test.ts).
 */
import type { FUniver, ICellData } from '@univerjs/presets'
import { columnLabel } from '../../audit/formula/parse'
import {
  absCell, absRow, type BlockDependencies, type BlockPlacement, type BlockTimeline, finite, freePrefix, injectorOf, quoteSheet, resolveSite, RowPlan, type Spec, styled,
  timelineProblem, tlArg, uniqueSlugs, workbookOf,
} from '../blocks/common'
import { FMT } from '../templates/builder'
import { dayOf, serialOf } from '../timeline/periods'
import {
  bodyStart, type Cells, forecastColumns, headerLinks, type ModelTarget, modelRow, previewOf, rewriteRow, type Schedule, type SchedulePlanned,
  type SchedulePreview, writeSchedule,
} from './common'

export const DEFERRED_REVENUE_LABEL = 'Build deferred revenue schedule'

export interface RevenueContract {
  name: string
  amount: number
  /** ISO dates. */
  billingDate: string
  serviceStart: string
  serviceEnd: string
  recognition: 'daily' | 'monthly'
}

export interface DeferredRevenueOptions {
  unitId?: string
  timeline: BlockTimeline
  placement: BlockPlacement
  contracts: RevenueContract[]
  link?: ModelTarget | null
}

export function defaultDeferredRevenueOptions(today = new Date()): DeferredRevenueOptions {
  const y = today.getFullYear()
  return {
    timeline: { kind: 'new', firstPeriodStart: `${y}-01-01`, periodicity: 'month', count: 12, fiscalYearEndMonth: 12 },
    placement: { kind: 'new-sheet' },
    contracts: [
      { name: 'Annual subscription', amount: 1200, billingDate: `${y}-01-01`, serviceStart: `${y}-01-01`, serviceEnd: `${y}-12-31`, recognition: 'monthly' },
      { name: 'Support contract', amount: 365, billingDate: `${y}-03-15`, serviceStart: `${y}-04-01`, serviceEnd: `${y + 1}-03-31`, recognition: 'daily' },
    ],
  }
}

export function deferredRevenueProblem(o: DeferredRevenueOptions): string | null {
  const t = timelineProblem(o.timeline)
  if (t) return t
  if (o.link && (o.timeline.kind !== 'existing' || o.timeline.name.toLowerCase() !== o.link.timelineName.toLowerCase())) return 'A schedule linked into a model uses the model’s timeline.'
  if (!o.contracts.length) return 'Add at least one contract.'
  if (o.contracts.length > 60) return 'At most 60 contracts.'
  for (const c of o.contracts) {
    if (!c.name.trim()) return 'Give every contract a name.'
    const name = c.name.trim()
    if (c.name.length > 40) return `${name}: a name can be at most 40 characters.`
    if (!finite(c.amount)) return `${name}: enter the billing amount.`
    for (const [date, what] of [[c.billingDate, 'billing date'], [c.serviceStart, 'service start'], [c.serviceEnd, 'service end']] as const) if (dayOf(date) === null) return `${name}: enter the ${what}.`
    if (dayOf(c.serviceEnd)! < dayOf(c.serviceStart)!) return `${name}: the service ends before it starts.`
    if (c.recognition !== 'daily' && c.recognition !== 'monthly') return `${name}: choose daily or monthly recognition.`
  }
  return null
}

const MONEY = FMT.money

function planDeferredRevenue(api: FUniver, o: DeferredRevenueOptions, runId: string): SchedulePlanned {
  const problem = deferredRevenueProblem(o)
  if (problem) throw new Error(problem)
  const injector = injectorOf(api)
  const workbook = workbookOf(injector, o.unitId)
  const unitId = workbook.getUnitId()
  const placement: BlockPlacement = o.placement.kind === 'new-sheet' && !o.placement.name?.trim() ? { kind: 'new-sheet', name: 'Deferred revenue' } : o.placement
  const site = resolveSite(injector, workbook, { timeline: o.timeline, placement, base: 'DeferredRevenue', runId })
  const tl = site.timeline
  if (site.labelColumn >= tl.columns[0]) throw new Error('The block’s labels must be left of the timeline’s first period column: choose a cell further left, or a new sheet.')
  const n = tl.periods.length
  const T = tlArg(tl)
  const slugs = uniqueSlugs(o.contracts.map((c) => c.name), 'Contract')
  const keys = ['Recognised', 'Billings', 'Balance', 'Check', ...slugs.flatMap((s) => ['Amount', 'Billed', 'Start', 'End', 'Method'].map((k) => `${s}_${k}`))]
  const prefix = freePrefix(injector, unitId, 'DefRev', (pre) => keys.map((k) => `${pre}_${k}`))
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
  const date = (iso: string) => serialOf(dayOf(iso)!)
  const m = (d: string) => `(YEAR(${d})*12+MONTH(${d}))`
  const PS = `PERIOD.START(${T})`
  const PE = `PERIOD.END(${T})`

  /** Revenue a contract has recognised up to and including day `d` (a formula). */
  const recognisedBy = (s: string, d: string) => {
    const A = N(`${s}_Amount`), S = N(`${s}_Start`), E = N(`${s}_End`), M = N(`${s}_Method`)
    return `IF(${M}="monthly",${A}*MAX(0,MIN(${m(d)},${m(E)})-${m(S)}+1)/(${m(E)}-${m(S)}+1),${A}*MAX(0,MIN(${d},${E})-${S}+1)/(${E}-${S}+1))`
  }

  plan.add({ label: 'Contracts', heading: true, note: 'Blue cells are inputs. Recognition: daily (by days of service) or monthly (by calendar months of service).' })
  o.contracts.forEach((c, i) => {
    const s = slugs[i]
    const k = (x: string) => `c${i}.${x}`
    const A = N(`${s}_Amount`), B = N(`${s}_Billed`), S = N(`${s}_Start`), E = N(`${s}_End`), M = N(`${s}_Method`)
    plan.add({})
    plan.add({ label: c.name.trim(), bold: true })
    nameCell(`${s}_Amount`, plan.add({ key: k('amount'), label: 'Billing amount', format: MONEY, single: { input: c.amount } }), `Billing amount of ${c.name.trim()} (deferred revenue)`)
    nameCell(`${s}_Billed`, plan.add({ key: k('billed'), label: 'Billing date', format: FMT.date, single: { input: date(c.billingDate) } }), `Billing date of ${c.name.trim()}`)
    nameCell(`${s}_Start`, plan.add({ key: k('start'), label: 'Service starts', format: FMT.date, single: { input: date(c.serviceStart) } }), `Service start of ${c.name.trim()}`)
    nameCell(`${s}_End`, plan.add({ key: k('end'), label: 'Service ends', format: FMT.date, single: { input: date(c.serviceEnd) } }), `Service end of ${c.name.trim()}`)
    nameCell(`${s}_Method`, plan.add({ key: k('method'), label: 'Recognition (daily or monthly)', single: { inputText: c.recognition } }), `Revenue recognition of ${c.name.trim()}: daily or monthly`)
    plan.add({ key: k('billings'), label: 'Billed', format: MONEY, cell: () => F(`IF(AND(${B}>=${PS},${B}<=${PE}),${A},0)`) })
    plan.add({
      key: k('recognised'), label: 'Revenue recognised', format: MONEY,
      cell: () => F(`IF(${M}="monthly",${A}*MAX(0,MIN(${m(PE)},${m(E)})-MAX(${m(PS)},${m(S)})+1)/(${m(E)}-${m(S)}+1),${A}*MAX(0,MIN(${PE},${E})-MAX(${PS},${S})+1)/(${E}-${S}+1))`),
    })
    plan.add({ key: k('balance'), label: 'Deferred revenue (billed − recognised, to date)', format: MONEY, cell: () => F(`IF(${B}<=${PE},${A},0)-${recognisedBy(s, PE)}`) })
  })
  const sum = (key: string, p: number) => o.contracts.map((_, i) => at(`c${i}.${key}`, p)).join('+')
  plan.add({})
  plan.add({ label: 'Deferred revenue roll-forward', heading: true, note: 'A negative balance is revenue earned before it is billed (a contract asset).' })
  plan.add({
    key: 'rf.opening', label: 'Opening deferred revenue', format: MONEY,
    cell: (p) => F(p === 0 ? o.contracts.map((_, i) => `IF(${N(`${slugs[i]}_Billed`)}<${PS},${N(`${slugs[i]}_Amount`)},0)-${recognisedBy(slugs[i], `(${PS}-1)`)}`).join('+') : at('rf.closing', p - 1)),
  })
  nameRow('Billings', plan.add({ key: 'rf.billings', label: 'Billings', format: MONEY, cell: (p) => F(sum('billings', p)) }), 'Billings per period (deferred revenue)')
  nameRow('Recognised', plan.add({ key: 'rf.recognised', label: 'Revenue recognised', format: MONEY, cell: (p) => F(sum('recognised', p)) }), 'Revenue recognised per period (deferred revenue)')
  nameRow('Balance', plan.add({ key: 'rf.closing', label: 'Closing deferred revenue', total: true, format: MONEY, cell: (p) => F(`${at('rf.opening', p)}+${at('rf.billings', p)}-${at('rf.recognised', p)}`) }), 'Deferred revenue at each period end')
  nameRow('Check', plan.add({ key: 'rf.check', label: 'Check: closing − the contracts’ balances (0 when it ties)', format: MONEY, cell: (p) => F(`IF(ABS(${at('rf.closing', p)}-(${sum('balance', p)}))<0.000001,0,${at('rf.closing', p)}-(${sum('balance', p)}))`) }), 'Deferred revenue check: 0 in every period')

  let more: SchedulePlanned['more']
  if (o.link) {
    const revenue = modelRow(api, unitId, o.link, 'is', (l) => l === 'Revenue')
    if (revenue === null) throw new Error('The model’s IS sheet has no Revenue row to link.')
    const columns = forecastColumns(o.link, unitId)
    more = [rewriteRow(api, unitId, o.link, 'is', revenue, columns, (c) => `${quoteSheet(sheetName)}!${columnLabel(c)}${plan.row('rf.recognised') + 1}`, MONEY)]
  }

  const noteColumn = tl.columns[n - 1] + 2
  const cells: Cells = plan.cells(noteColumn)
  const put = (row: number, column: number, cell: ICellData) => {
    ;(cells[row] ??= {})[column] = cell
  }
  put(site.startRow, site.labelColumn, { v: 'Deferred revenue schedule', t: 1, s: styled('title') })
  put(site.startRow + 1, site.labelColumn, { v: `Blue cells are inputs; billings and revenue recognised per contract, then the roll-forward.${o.link ? ` Feeds ${o.link.title}: revenue in the forecast periods.` : ''}`, t: 1, s: styled('note') })
  headerLinks(api, o.unitId, site, put)
  const range = `${quoteSheet(sheetName)}!${columnLabel(tl.columns[0])}${plan.row('rf.check') + 1}:${columnLabel(tl.columns[n - 1])}${plan.row('rf.check') + 1}`
  return {
    site, plan, cells, names, nameMap, noteColumn, more, columns: tl.columns,
    tests: [{ name: `Deferred revenue roll-forward ties (${sheetName})`, range, message: 'The closing deferred revenue differs from the contracts’ balances.' }],
  }
}

export const previewDeferredRevenue = (api: FUniver, o: DeferredRevenueOptions): SchedulePreview => previewOf(api, o.unitId, planDeferredRevenue(api, o, 'preview'))

let runs = 0

export async function buildDeferredRevenue(api: FUniver, o: DeferredRevenueOptions, deps: BlockDependencies = {}): Promise<Schedule> {
  return writeSchedule(api, o.unitId, planDeferredRevenue(api, o, `${++runs}-${Math.random().toString(36).slice(2, 8)}`), DEFERRED_REVENUE_LABEL, 'deferred-revenue', deps)
}
