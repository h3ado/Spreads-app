/**
 * Depreciation schedule (Finance › Build Model › Schedules › Depreciation…): an asset register
 * (cost, in-service date, useful life, salvage, method, convention — all blue named inputs, so
 * changing one recalculates live) and, per period on a timeline, each asset's depreciation and net
 * book value, plus a capex roll-forward (opening NBV, additions, depreciation, closing NBV) and a
 * check row. ONE undo step ("Build depreciation schedule").
 *
 * How a period's depreciation is worked out (README "Depreciation"):
 * - Depreciation starts at month S: full-period convention — the start of the timeline period the
 *   asset goes into service in; mid-period — the middle of that period; half-year — the middle of
 *   the fiscal year it goes into service in.
 * - Age at a period end = months from S to the day after the period end ÷ 12, at least 0.
 * - Accumulated depreciation after `age` years D(age) = D(n) + f × (D(n+1) − D(n)) for n whole
 *   years and fraction f (straight-line within a year), capped at the life, where D(k) for whole
 *   years is: SL (cost − salvage) × k ÷ life; SYD (cost − salvage) × (k·L − k(k−1)/2) ÷ (L(L+1)/2);
 *   DB VDB(cost, salvage, life, 0, k, factor, TRUE) (declining balance, no switch); DDB
 *   VDB(cost, salvage, life, 0, k, 2, FALSE) (double declining, switching to straight line).
 * - Depreciation in a period = D(age at its end) − D(age at the previous end) (the first period
 *   starts from the age at the timeline's start, so assets in service before it carry on).
 *
 * Linked into a three-statement model (optional): the model's Schedules "Capex" and
 * "Depreciation" rows in the forecast periods read this schedule's additions and depreciation; the
 * model's PP&E roll-forward, IS and CF are unchanged, so it still balances.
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
import { MONTHS_PER_PERIOD } from '../timeline/model'
import { dayOf, serialOf } from '../timeline/periods'
import {
  bodyStart, type Cells, forecastColumns, headerLinks, mergeMore, type ModelTarget, modelRow, previewOf, rewriteRow, type Schedule, type SchedulePlanned,
  type SchedulePreview, writeSchedule,
} from './common'

export const DEPRECIATION_LABEL = 'Build depreciation schedule'

export type DepreciationMethod = 'SL' | 'DB' | 'DDB' | 'SYD'
export type DepreciationConvention = 'full' | 'mid' | 'half'
export const METHOD_LABEL: Record<DepreciationMethod, string> = { SL: 'Straight line', DB: 'Declining balance', DDB: 'Double declining, switching to straight line', SYD: 'Sum of the years’ digits' }
export const CONVENTION_LABEL: Record<DepreciationConvention, string> = { full: 'Full period', mid: 'Mid-period', half: 'Half-year' }

export interface DepreciationAsset {
  name: string
  cost: number
  /** ISO date. */
  inService: string
  /** Useful life in whole years (1–50). */
  life: number
  salvage: number
  method: DepreciationMethod
  /** Declining-balance factor (DB): 1.5 by default. */
  factor?: number
  /** The schedule's convention unless set. */
  convention?: DepreciationConvention
}

export interface DepreciationOptions {
  unitId?: string
  timeline: BlockTimeline
  placement: BlockPlacement
  assets: DepreciationAsset[]
  convention: DepreciationConvention
  /** Feed a three-statement model's capex and depreciation (its timeline is then used). */
  link?: ModelTarget | null
}

export function defaultDepreciationOptions(today = new Date()): DepreciationOptions {
  const y = today.getFullYear()
  return {
    timeline: { kind: 'new', firstPeriodStart: `${y}-01-01`, periodicity: 'year', count: 6, fiscalYearEndMonth: 12 },
    placement: { kind: 'new-sheet' },
    convention: 'half',
    assets: [
      { name: 'Machinery', cost: 500, inService: `${y}-03-01`, life: 5, salvage: 50, method: 'DDB' },
      { name: 'Vehicles', cost: 120, inService: `${y + 1}-07-01`, life: 4, salvage: 0, method: 'SL' },
    ],
  }
}

export function depreciationProblem(o: DepreciationOptions): string | null {
  const t = timelineProblem(o.timeline)
  if (t) return t
  if (o.link && (o.timeline.kind !== 'existing' || o.timeline.name.toLowerCase() !== o.link.timelineName.toLowerCase())) return 'A schedule linked into a model uses the model’s timeline.'
  if (!o.assets.length) return 'Add at least one asset.'
  if (o.assets.length > 40) return 'At most 40 assets.'
  for (const a of o.assets) {
    const name = a.name.trim() || 'An asset'
    if (!a.name.trim()) return 'Give every asset a name.'
    if (a.name.length > 40) return `${name}: a name can be at most 40 characters.`
    if (!finite(a.cost) || a.cost <= 0) return `${name}: the cost is more than 0.`
    if (!finite(a.salvage) || a.salvage < 0 || a.salvage >= a.cost) return `${name}: the salvage value is 0 or more and less than the cost.`
    if (!Number.isInteger(a.life) || a.life < 1 || a.life > 50) return `${name}: the useful life is 1 to 50 whole years.`
    if (dayOf(a.inService) === null) return `${name}: enter the in-service date.`
    if (!(a.method in METHOD_LABEL)) return `${name}: choose a method.`
    if (a.method === 'DB' && (!finite(a.factor ?? 1.5) || (a.factor ?? 1.5) <= 0 || (a.factor ?? 1.5) > 5)) return `${name}: the declining-balance factor is more than 0 and at most 5.`
  }
  return null
}

const MONEY = FMT.money
const monthIndex = (iso: string) => Number(iso.slice(0, 4)) * 12 + Number(iso.slice(5, 7)) - 1

function planDepreciation(api: FUniver, o: DepreciationOptions, runId: string): SchedulePlanned {
  const problem = depreciationProblem(o)
  if (problem) throw new Error(problem)
  const injector = injectorOf(api)
  const workbook = workbookOf(injector, o.unitId)
  const unitId = workbook.getUnitId()
  const site = resolveSite(injector, workbook, { timeline: o.timeline, placement: o.placement, base: 'Depreciation', runId })
  const tl = site.timeline
  if (site.labelColumn >= tl.columns[0]) throw new Error('The block’s labels must be left of the timeline’s first period column: choose a cell further left, or a new sheet.')
  const n = tl.periods.length
  const T = tlArg(tl)
  const slugs = uniqueSlugs(o.assets.map((a) => a.name), 'Asset')
  const keys = ['Depreciation', 'Additions', 'NBV', 'Check', ...slugs.flatMap((s) => ['Cost', 'InService', 'Life', 'Salvage', 'Method', 'Factor', 'Convention'].map((k) => `${s}_${k}`))]
  const prefix = freePrefix(injector, unitId, 'Dep', (pre) => keys.map((k) => `${pre}_${k}`))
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
  const P = MONTHS_PER_PERIOD[tl.timeline.periodicity]
  const MS = monthIndex(tl.timeline.firstPeriodStart)
  const FYE = tl.timeline.fiscalYearEndMonth
  const months = (date: string) => `(YEAR(${date})*12+MONTH(${date})-1)`

  plan.add({ label: 'Asset register', heading: true, note: 'Blue cells are inputs. Method: SL, DB (declining balance by the factor), DDB (double declining, switching to straight line) or SYD. Convention: full, mid or half.' })
  o.assets.forEach((a, i) => {
    const s = slugs[i]
    const k = (x: string) => `a${i}.${x}`
    const C = N(`${s}_Cost`), S = N(`${s}_Salvage`), L = N(`${s}_Life`), M = N(`${s}_Method`), FAC = N(`${s}_Factor`), D = N(`${s}_InService`), CONV = N(`${s}_Convention`)
    plan.add({})
    plan.add({ label: a.name.trim(), bold: true })
    nameCell(`${s}_Cost`, plan.add({ key: k('cost'), label: 'Cost', format: MONEY, single: { input: a.cost } }), `Cost of ${a.name.trim()} (depreciation)`)
    nameCell(`${s}_InService`, plan.add({ key: k('date'), label: 'In service from', format: FMT.date, single: { input: serialOf(dayOf(a.inService)!) } }), `In-service date of ${a.name.trim()} (depreciation)`)
    nameCell(`${s}_Life`, plan.add({ key: k('life'), label: 'Useful life (years)', format: '0', single: { input: a.life } }), `Useful life of ${a.name.trim()} in years (depreciation)`)
    nameCell(`${s}_Salvage`, plan.add({ key: k('salvage'), label: 'Salvage value', format: MONEY, single: { input: a.salvage } }), `Salvage value of ${a.name.trim()} (depreciation)`)
    nameCell(`${s}_Method`, plan.add({ key: k('method'), label: `Method (SL, DB, DDB or SYD): ${METHOD_LABEL[a.method]}`, single: { inputText: a.method } }), `Depreciation method of ${a.name.trim()}: SL, DB, DDB or SYD`)
    nameCell(`${s}_Factor`, plan.add({ key: k('factor'), label: 'Declining-balance factor (DB only)', format: '0.00', single: { input: a.factor ?? 1.5 } }), `Declining-balance factor of ${a.name.trim()} (depreciation)`)
    nameCell(`${s}_Convention`, plan.add({ key: k('conv'), label: 'Convention (full, mid or half)', single: { inputText: a.convention ?? o.convention } }), `Convention of ${a.name.trim()}: full period, mid-period or half-year`)
    // Month (fractional, from year 0) depreciation starts at.
    const start = `IF(${CONV}="half",${months(D)}-MOD(MONTH(${D})-${FYE}-1,12)+6,${MS}+${P}*INT((${months(D)}-${MS})/${P})+IF(${CONV}="mid",${P / 2},0))`
    plan.add({ key: k('start'), label: 'Depreciation starts (month number)', format: '0.0', single: F(start) })
    const Dk = (kk: string) => `IF(${M}="SL",(${C}-${S})*${kk}/${L},IF(${M}="SYD",(${C}-${S})*(${kk}*${L}-${kk}*(${kk}-1)/2)/(${L}*(${L}+1)/2),IF(${kk}=0,0,VDB(${C},${S},${L},0,${kk},IF(${M}="DDB",2,${FAC}),${M}="DB"))))`
    const D_ = (age: string) => `LET(yrs,MIN(${age},${L}),whole,INT(yrs),frac,yrs-whole,lo,${Dk('whole')},hi,${Dk(`MIN(whole+1,${L})`)},lo+frac*(hi-lo))`
    const startCell = plan.single(k('start'))
    plan.add({ key: k('acc0'), label: 'Accumulated depreciation at the timeline’s start', format: MONEY, single: F(D_(`MAX(0,(${MS}-${startCell})/12)`)) })
    plan.add({ key: k('age'), label: 'Age at period end (years)', format: '0.00', cell: () => F(`MAX(0,(${months(`PERIOD.END(${T})+1`)}-${startCell})/12)`) })
    plan.add({ key: k('acc'), label: 'Accumulated depreciation', format: MONEY, cell: (p) => F(D_(at(k('age'), p))) })
    plan.add({ key: k('dep'), label: 'Depreciation', format: MONEY, cell: (p) => F(p === 0 ? `${at(k('acc'), p)}-${plan.single(k('acc0'))}` : `${at(k('acc'), p)}-${at(k('acc'), p - 1)}`) })
    plan.add({ key: k('add'), label: 'Additions (cost, in the period it goes into service)', format: MONEY, cell: () => F(`IF(AND(${D}>=PERIOD.START(${T}),${D}<=PERIOD.END(${T})),${C},0)`) })
    plan.add({ key: k('nbv'), label: 'Net book value', format: MONEY, cell: (p) => F(`IF(${D}<=PERIOD.END(${T}),${C},0)-${at(k('acc'), p)}`) })
  })
  const sum = (key: string, p: number) => o.assets.map((_, i) => at(`a${i}.${key}`, p)).join('+')
  plan.add({})
  plan.add({ label: 'Roll-forward (net book value)', heading: true })
  plan.add({
    key: 'rf.opening', label: 'Opening net book value', format: MONEY,
    cell: (p) => F(p === 0 ? `${o.assets.map((_, i) => `IF(${N(`${slugs[i]}_InService`)}<PERIOD.START(${T}),${N(`${slugs[i]}_Cost`)}-${plan.single(`a${i}.acc0`)},0)`).join('+')}` : at('rf.closing', p - 1)),
  })
  nameRow('Additions', plan.add({ key: 'rf.additions', label: 'Additions (capex)', format: MONEY, cell: (p) => F(sum('add', p)) }), 'Capex per period (depreciation schedule)')
  nameRow('Depreciation', plan.add({ key: 'rf.depreciation', label: 'Depreciation', format: MONEY, cell: (p) => F(sum('dep', p)) }), 'Depreciation per period (depreciation schedule)')
  nameRow('NBV', plan.add({ key: 'rf.closing', label: 'Closing net book value', total: true, format: MONEY, cell: (p) => F(`${at('rf.opening', p)}+${at('rf.additions', p)}-${at('rf.depreciation', p)}`) }), 'Closing net book value per period (depreciation schedule)')
  nameRow('Check', plan.add({ key: 'rf.check', label: 'Check: closing − the assets’ net book values (0 when it ties)', format: MONEY, cell: (p) => F(`IF(ABS(${at('rf.closing', p)}-(${sum('nbv', p)}))<0.000001,0,${at('rf.closing', p)}-(${sum('nbv', p)}))`) }), 'Depreciation roll-forward check: 0 in every period')

  // Linking: the model's Schedules capex and depreciation in the forecast periods.
  let more: SchedulePlanned['more']
  if (o.link) {
    const capex = modelRow(api, unitId, o.link, 'schedules', (l) => l === 'Capex')
    const dep = modelRow(api, unitId, o.link, 'schedules', (l) => l.startsWith('Depreciation'))
    if (capex === null || dep === null) throw new Error('The model’s Schedules sheet has no Capex or Depreciation row to link.')
    const columns = forecastColumns(o.link, unitId)
    const ref = (key: string, column: number) => `${quoteSheet(sheetName)}!${columnLabel(column)}${plan.row(key) + 1}`
    more = mergeMore([
      rewriteRow(api, unitId, o.link, 'schedules', capex, columns, (c) => ref('rf.additions', c), MONEY),
      rewriteRow(api, unitId, o.link, 'schedules', dep, columns, (c) => ref('rf.depreciation', c), MONEY),
    ])
  }

  const noteColumn = tl.columns[n - 1] + 2
  const cells: Cells = plan.cells(noteColumn)
  const put = (row: number, column: number, cell: ICellData) => {
    ;(cells[row] ??= {})[column] = cell
  }
  put(site.startRow, site.labelColumn, { v: 'Depreciation schedule', t: 1, s: styled('title') })
  put(site.startRow + 1, site.labelColumn, { v: `Blue cells are inputs; depreciation and net book value per period, then the capex roll-forward.${o.link ? ` Feeds ${o.link.title}: its capex and depreciation in the forecast periods.` : ''}`, t: 1, s: styled('note') })
  headerLinks(api, o.unitId, site, put)
  const range = `${quoteSheet(sheetName)}!${columnLabel(tl.columns[0])}${plan.row('rf.check') + 1}:${columnLabel(tl.columns[n - 1])}${plan.row('rf.check') + 1}`
  return {
    site, plan, cells, names, nameMap, noteColumn, more, columns: tl.columns,
    tests: [{ name: `Depreciation roll-forward ties (${sheetName})`, range, message: 'The closing net book value differs from the assets’ net book values.' }],
  }
}

export const previewDepreciation = (api: FUniver, o: DepreciationOptions): SchedulePreview => previewOf(api, o.unitId, planDepreciation(api, o, 'preview'))

let runs = 0

export async function buildDepreciation(api: FUniver, o: DepreciationOptions, deps: BlockDependencies = {}): Promise<Schedule> {
  const planned = planDepreciation(api, o, `${++runs}-${Math.random().toString(36).slice(2, 8)}`)
  return writeSchedule(api, o.unitId, planned, DEPRECIATION_LABEL, 'depreciation', deps)
}
