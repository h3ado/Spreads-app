/**
 * Group consolidation (Finance › Build Model › Consolidation…): 2–10 entities on the same periods
 * (three-statement models built by the app, or trial-balance style sheets with an account
 * column), mapped line by line to a group chart of accounts, translated into the presentation
 * currency, with intercompany and investment eliminations and non-controlling interests. Written
 * as ordinary formulas, as ONE undo step ("Build consolidation"):
 *
 * - "Cons workings" (on a new timeline `Group…`, labels in column D, A–C hold the mapping's
 *   entity, group account and sign): settings, entities (ownership, NCI), exchange rates per
 *   period (blue inputs, or FXRATE when asked), the mapping table (each mapped line linked from
 *   its sheet × sign), each entity in local currency (SUMIFS over the mapping by entity and
 *   account label, so editing a mapping row re-maps it live) and translated, the eliminations,
 *   the group, and check rows.
 * - "Consolidation": one period (`Cons_Period`) as columns per entity (translated) |
 *   Eliminations | Group, read from the workings with INDEX.
 *
 * Translation (README): P&L at the period's average rate, assets and liabilities at the closing
 * rate, share capital and other equity at the historical rate, retained earnings at the
 * historical rate in the first period and rolled forward by their movement at the average rate;
 * the currency translation reserve (CTA) is what makes the translated balance sheet balance.
 *
 * Eliminations: intercompany receivable/payable pairs and revenue/cost pairs (each side removed;
 * a mismatch stays on an "unreconciled" line and is flagged against `Cons_Tolerance`); the
 * investment in subsidiaries against the subsidiaries' share capital and other equity (goodwill =
 * investment − ownership × that equity); non-controlling interests take their share of each
 * subsidiary's retained earnings, translation reserve and net income.
 *
 * No UI imports: runs headless (tests/finance/consolidation.test.ts).
 */
import type { FUniver, ICellData, Workbook } from '@univerjs/presets'
import { columnLabel } from '../../audit/formula/parse'
import {
  absCell, absRow, type BlockDependencies, finite, freePrefix, freeSheetName, injectorOf, quoteSheet, resolveSite, RowPlan, type Spec, styled,
  timelineProblem, tlArg, uniqueSlugs, workbookOf, writeBlock,
} from '../blocks/common'
import { FMT } from '../templates/builder'
import { getTimeline, listTimelines, type ResolvedTimeline, timelineAt } from '../timeline/api'
import { HEADER_ROWS } from '../timeline/header'
import { computePeriods, isoOf } from '../timeline/periods'
import type { Periodicity } from '../timeline/model'
import { ACCOUNT_BY_ID, type AccountType, GROUP_ACCOUNTS, MAPPABLE_ACCOUNTS, plainCriterion, rateOf, suggestAccount } from './accounts'

export const CONSOLIDATION_LABEL = 'Build consolidation'
export const MAX_ENTITIES = 10

/** Where an entity's figures are: sheets (a model's IS and BS, or one trial balance), the label column and the first period's column. */
export interface EntitySource {
  sheetIds: string[]
  labelColumn: number
  firstColumn: number
  /** Shown in the workings: "Three-statement model (IS, BS…)" or the sheet's name. */
  title?: string
  /** The timeline the columns belong to, when there is one (its periods must be the group's). */
  timelineName?: string
}

export interface MappingLine {
  sheetId: string
  row: number
  label: string
  /** Group account id (GROUP_ACCOUNTS), or '' for not mapped. */
  account: string
  sign: 1 | -1
}

export interface ConsolidationEntity {
  name: string
  /** ISO code of the functional currency. */
  currency: string
  /** The parent's share (1 for the parent itself). */
  ownership: number
  parent?: boolean
  source: EntitySource
  lines: MappingLine[]
  /** Foreign entities: rates in the presentation currency per unit of the functional currency. */
  rates?: { closing: number[]; average: number[]; historical: number }
}

/** An intercompany pair: `from` holds the receivable (or books the revenue), `to` the payable (or the cost). */
export interface IntercompanyPair {
  kind: 'balance' | 'trading'
  from: number
  to: number
}

export interface ConsolidationOptions {
  unitId?: string
  presentationCurrency: string
  /** The group's periods: the first entity's timeline by default. */
  timeline: { firstPeriodStart: string; periodicity: Periodicity; count: number; fiscalYearEndMonth: number; actualsThrough?: string; stubStart?: string; stubEnd?: string }
  entities: ConsolidationEntity[]
  pairs: IntercompanyPair[]
  /** Largest intercompany mismatch (presentation currency) that is not flagged. */
  tolerance: number
  /** Closing rates as =FXRATE(…, period end) and average rates as the mean of the period's start and end FXRATE (needs a market-data provider). */
  marketRates?: boolean
  /** Name of the new sheets (default "Consolidation" and "Cons workings"). */
  sheetName?: string
}

export interface Consolidation {
  unitId: string
  sheet: { id: string; name: string }
  workings: { id: string; name: string }
  timeline: { name: string; columns: number[] }
  /** Row (0-based) of every workings line by key: `g.cash`, `e1.t.revenue`, `x.goodwill`, `check.balance`… */
  rows: Record<string, number>
  /** Summary sheet rows by account id (and `ni`, `assets`, `liabilities`, `equity`, `le`, `check`), and its columns: entities…, eliminations, group. */
  summary: { rows: Record<string, number>; columns: { entities: number[]; eliminations: number; group: number }; periodCell: { row: number; column: number } }
  names: Record<string, string>
  tests: string[]
  a1(key: string, period: number): string
}

const MONEY = FMT.money
const RATE = '0.0000'
const PCT = '0.0%'
const LABEL_COLUMN = 3
const META = { entity: 0, account: 1, sign: 2 } as const

const CURRENCY = /^[A-Z]{3}$/

// ------------------------------------------------------------------ reading entities

const HEADER_LABELS = new Set(HEADER_ROWS.map((r) => r.label.toLowerCase()))

/** Lines of an entity's sheets: a text label and a number or formula in the first period column. */
export function scanLines(api: FUniver, unitId: string, source: EntitySource): Array<Omit<MappingLine, 'account' | 'sign'> & { sheetName: string; sample: number | null }> {
  const workbook = workbookOf(injectorOf(api), unitId)
  const out: Array<Omit<MappingLine, 'account' | 'sign'> & { sheetName: string; sample: number | null }> = []
  for (const sheetId of source.sheetIds) {
    const sheet = workbook.getSheetBySheetId(sheetId)
    if (!sheet) continue
    const last = Math.min(sheet.getMaxRows() - 1, 2_000)
    for (let row = 0; row <= last; row++) {
      const label = sheet.getCellRaw(row, source.labelColumn)?.v
      if (typeof label !== 'string' || !label.trim() || HEADER_LABELS.has(label.trim().toLowerCase())) continue
      const cell = sheet.getCellRaw(row, source.firstColumn)
      if (!cell || (cell.f === undefined && cell.si === undefined && typeof cell.v !== 'number')) continue
      out.push({ sheetId, sheetName: sheet.getName(), row, label: label.trim(), sample: typeof cell.v === 'number' ? cell.v : null })
    }
  }
  return out
}

/** Mapping lines for an entity with suggested accounts (sign +1). */
export function autoMap(api: FUniver, unitId: string, source: EntitySource): MappingLine[] {
  return scanLines(api, unitId, source).map((l) => ({ sheetId: l.sheetId, row: l.row, label: l.label, account: suggestAccount(l.label), sign: 1 as const }))
}

/** Intercompany pairs from the mapping: each entity with an intercompany receivable (revenue) against the one other entity with a payable (cost). */
export function suggestPairs(entities: ReadonlyArray<Pick<ConsolidationEntity, 'lines'>>): IntercompanyPair[] {
  const has = (i: number, account: string) => entities[i].lines.some((l) => l.account === account)
  const out: IntercompanyPair[] = []
  const pair = (kind: IntercompanyPair['kind'], from: string, to: string) => {
    const froms = entities.map((_, i) => i).filter((i) => has(i, from))
    const tos = entities.map((_, i) => i).filter((i) => has(i, to))
    for (const f of froms) {
      const others = tos.filter((t) => t !== f)
      if (others.length === 1 && !out.some((p) => p.kind === kind && p.to === others[0])) out.push({ kind, from: f, to: others[0] })
    }
  }
  pair('balance', 'icReceivable', 'icPayable')
  pair('trading', 'icRevenue', 'icCost')
  return out
}

/** The source of a three-statement model: its IS and BS on its timeline. */
export function modelSource(model: { title: string; timelineName: string; sheets: { is: { id: string }; bs: { id: string } }; labelColumn: number }, unitId: string): EntitySource | null {
  const tl = getTimeline(unitId, model.timelineName)
  if (!tl) return null
  return { sheetIds: [model.sheets.is.id, model.sheets.bs.id], labelColumn: model.labelColumn, firstColumn: tl.columns[0], title: model.title, timelineName: tl.timeline.name }
}

/** A sheet as a source: its timeline's columns when it has one, else the first column right of the labels with numbers. */
export function sheetSource(api: FUniver, unitId: string, sheetId: string): EntitySource | null {
  const workbook = workbookOf(injectorOf(api), unitId)
  const sheet = workbook.getSheetBySheetId(sheetId)
  if (!sheet) return null
  const own = listTimelines(unitId).find((t) => t.sheetId === sheetId)
  if (own) {
    const tl = getTimeline(unitId, own.name)!
    return { sheetIds: [sheetId], labelColumn: own.anchor.column, firstColumn: tl.columns[0], title: sheet.getName(), timelineName: own.name }
  }
  const rows = Math.min(sheet.getMaxRows(), 400)
  const columns = Math.min(sheet.getMaxColumns(), 60)
  for (let c = 0; c < columns - 1; c++) {
    let labels = 0
    let numbers = 0
    for (let r = 0; r < rows; r++) {
      const v = sheet.getCellRaw(r, c)?.v
      if (typeof v === 'string' && v.trim()) {
        labels++
        const next = sheet.getCellRaw(r, c + 1)
        if (next && (typeof next.v === 'number' || next.f)) numbers++
      }
    }
    if (labels >= 2 && numbers >= 2) return { sheetIds: [sheetId], labelColumn: c, firstColumn: c + 1, title: sheet.getName() }
  }
  return null
}

// ------------------------------------------------------------------ options

export function consolidationProblem(o: ConsolidationOptions, workbook?: Workbook): string | null {
  if (!CURRENCY.test(o.presentationCurrency)) return 'The presentation currency is a three-letter code such as USD.'
  const t = timelineProblem({ kind: 'new', ...o.timeline })
  if (t) return t
  const n = o.timeline.count
  if (o.entities.length < 2) return 'Choose at least two entities.'
  if (o.entities.length > MAX_ENTITIES) return `At most ${MAX_ENTITIES} entities.`
  if (!finite(o.tolerance) || o.tolerance < 0) return 'The mismatch tolerance is zero or more.'
  const names = new Set<string>()
  const parents = o.entities.filter((e) => e.parent).length
  if (parents !== 1) return 'Choose one parent entity.'
  for (const e of o.entities) {
    const name = e.name.trim()
    if (!name) return 'Give every entity a name.'
    if (name.length > 40) return `${name}: a name can be at most 40 characters.`
    if (!plainCriterion(name)) return `${name}: an entity name cannot contain * ? ~ or start with = < >.`
    if (names.has(name.toLowerCase())) return `Two entities are called ${name}.`
    names.add(name.toLowerCase())
    if (!CURRENCY.test(e.currency)) return `${name}: the functional currency is a three-letter code such as EUR.`
    if (!finite(e.ownership) || e.ownership <= 0 || e.ownership > 1) return `${name}: the group’s ownership is more than 0% and at most 100%.`
    if (e.parent && e.ownership !== 1) return `${name}: the parent is owned 100%.`
    if (!e.source.sheetIds.length) return `${name}: choose its sheet or model.`
    if (workbook && e.source.sheetIds.some((id) => !workbook.getSheetBySheetId(id))) return `${name}: its sheet no longer exists.`
    if (!e.lines.some((l) => l.account)) return `${name}: map at least one line to a group account.`
    if (e.lines.some((l) => l.account && !MAPPABLE_ACCOUNTS.some((a) => a.id === l.account))) return `${name}: a line is mapped to an unknown account.`
    if (e.currency !== o.presentationCurrency && !o.marketRates) {
      const r = e.rates
      if (!r || r.closing.length < n || r.average.length < n) return `${name}: enter its closing and average rates for every period.`
      if ([...r.closing.slice(0, n), ...r.average.slice(0, n), r.historical].some((x) => !finite(x) || x <= 0)) return `${name}: exchange rates are more than 0.`
    }
    if (e.currency !== o.presentationCurrency && o.marketRates && (!e.rates || !finite(e.rates.historical) || e.rates.historical <= 0)) return `${name}: enter the historical rate for its equity.`
  }
  for (const p of o.pairs) {
    if (!o.entities[p.from] || !o.entities[p.to] || p.from === p.to) return 'An intercompany pair needs two different entities.'
    const [fromAccount, toAccount] = p.kind === 'balance' ? ['icReceivable', 'icPayable'] : ['icRevenue', 'icCost']
    if (!o.entities[p.from].lines.some((l) => l.account === fromAccount)) return `${o.entities[p.from].name} has no line mapped to ${ACCOUNT_BY_ID.get(fromAccount)!.label}.`
    if (!o.entities[p.to].lines.some((l) => l.account === toAccount)) return `${o.entities[p.to].name} has no line mapped to ${ACCOUNT_BY_ID.get(toAccount)!.label}.`
  }
  for (const kind of ['balance', 'trading'] as const) {
    const pairs = o.pairs.filter((p) => p.kind === kind)
    const dup = (side: 'from' | 'to') => pairs.find((p, i) => pairs.findIndex((q) => q[side] === p[side]) !== i)
    const twice = dup('from') ?? dup('to')
    if (twice) return `${o.entities[twice.from].name} and ${o.entities[twice.to].name}: an entity can be on each side of one ${kind === 'balance' ? 'receivable/payable' : 'revenue/cost'} pair only (map one intercompany line per counterparty).`
    const [a, b] = kind === 'balance' ? ['icReceivable', 'icPayable'] : ['icRevenue', 'icCost']
    for (let i = 0; i < o.entities.length; i++) {
      if (o.entities[i].lines.some((l) => l.account === a) && !pairs.some((p) => p.from === i)) return `${o.entities[i].name}: pair its ${ACCOUNT_BY_ID.get(a)!.label.toLowerCase()} with a counterparty.`
      if (o.entities[i].lines.some((l) => l.account === b) && !pairs.some((p) => p.to === i)) return `${o.entities[i].name}: pair its ${ACCOUNT_BY_ID.get(b)!.label.toLowerCase()} with a counterparty.`
    }
  }
  return null
}

/** Periods of an entity's source that do not line up with the group's (its timeline's dates differ). */
function periodMismatch(unitId: string, e: ConsolidationEntity, group: ReturnType<typeof computePeriods>): string | null {
  const tl = sourceTimeline(unitId, e.source)
  if (!tl) return null
  if (tl.periods.length < group.length) return `${e.name}: its timeline has ${tl.periods.length} periods; the group has ${group.length}.`
  for (let i = 0; i < group.length; i++) {
    if (isoOf(tl.periods[i].end) !== isoOf(group[i].end)) return `${e.name}: its period ${i + 1} ends ${isoOf(tl.periods[i].end)}, the group’s ${isoOf(group[i].end)}. Entities must be on the same periods.`
  }
  return null
}

// ------------------------------------------------------------------ the plan

interface Planned {
  cells: Record<number, Record<number, ICellData>>
  summaryCells: Record<number, Record<number, ICellData>>
  plan: RowPlan
  site: ReturnType<typeof resolveSite>
  summary: Consolidation['summary']
  summarySheet: { id: string; name: string }
  names: Array<{ name: string; ref: string; comment: string }>
  nameMap: Record<string, string>
  tests: Array<{ name: string; range: string; message: string }>
  noteColumn: number
  summaryShape: { rowCount: number; columnCount: number; widths: Record<number, number>; freeze: { rows: number; columns: number } }
}

function planConsolidation(api: FUniver, o: ConsolidationOptions, runId: string): Planned {
  const injector = injectorOf(api)
  const workbook = workbookOf(injector, o.unitId)
  const unitId = workbook.getUnitId()
  const problem = consolidationProblem(o, workbook)
  if (problem) throw new Error(problem)
  const groupPeriods = computePeriods(o.timeline)
  for (const e of o.entities) {
    const off = periodMismatch(unitId, e, groupPeriods)
    if (off) throw new Error(off)
  }
  const base = o.sheetName?.trim() || 'Consolidation'
  const workingsBase = `${base === 'Consolidation' ? 'Cons' : base} workings`
  const site = resolveSite(injector, workbook, {
    timeline: { kind: 'new', name: 'Group', firstPeriodStart: o.timeline.firstPeriodStart, periodicity: o.timeline.periodicity, count: o.timeline.count, fiscalYearEndMonth: o.timeline.fiscalYearEndMonth },
    placement: { kind: 'new-sheet', name: workingsBase },
    base: 'Consolidation',
    runId,
    labelColumn: LABEL_COLUMN,
  })
  if (site.newTimeline) {
    if (o.timeline.actualsThrough) site.newTimeline.actualsThrough = o.timeline.actualsThrough
    if (o.timeline.stubStart) site.newTimeline.stubStart = o.timeline.stubStart
    if (o.timeline.stubEnd) site.newTimeline.stubEnd = o.timeline.stubEnd
  }
  const summarySheet = { id: `consolidation-summary-${runId}`, name: freeSheetName(workbook, base) }
  if (summarySheet.name.toLowerCase() === site.sheet.name.toLowerCase()) summarySheet.name = `${summarySheet.name} 2`
  const tl: ResolvedTimeline = site.timeline
  const n = tl.periods.length
  const T = tlArg(tl)
  const entities = o.entities.map((e) => ({ ...e, name: e.name.trim(), foreign: e.currency !== o.presentationCurrency }))
  const slugs = uniqueSlugs(entities.map((e) => e.name), 'Entity')
  const keys = ['Currency', 'Tolerance', 'Period', 'Check_Balance', 'Check_Elims', 'Check_Local', 'IC_Mismatch', 'Group_NetIncome', 'Group_TotalAssets', 'Group_Equity', 'NCI',
    ...slugs.flatMap((s, i) => [`${s}_Ownership`, `${s}_NCI`, ...(entities[i].foreign ? [`${s}_Closing`, `${s}_Average`, `${s}_Historical`] : [])])]
  const prefix = freePrefix(injector, unitId, 'Cons', (pre) => keys.map((k) => `${pre}_${k}`))
  const N = (key: string) => `${prefix}_${key}`
  const sheetName = site.sheet.name
  const plan = new RowPlan(site.newTimeline!.anchor.row + HEADER_ROWS.length + 1, LABEL_COLUMN, tl.columns)
  const names: Planned['names'] = []
  const nameMap: Record<string, string> = {}
  const nameCell = (key: string, row: number, comment: string) => {
    names.push({ name: N(key), ref: absCell(sheetName, row, tl.columns[0]), comment })
    nameMap[key] = N(key)
  }
  const nameRows = (key: string, first: number, last: number, comment: string) => {
    const from = `$${columnLabel(tl.columns[0])}$${first + 1}`
    const to = `$${columnLabel(tl.columns[n - 1])}$${last + 1}`
    names.push({ name: N(key), ref: `${quoteSheet(sheetName)}!${from}:${to}`, comment })
    nameMap[key] = N(key)
  }
  const F = (f: string): Spec => ({ f })
  const at = (key: string, p: number) => plan.at(key, p)
  const masked = (diff: string) => F(`IF(ABS(${diff})<0.000001,0,${diff})`)
  const pres = o.presentationCurrency
  const extra: Array<[number, number, ICellData]> = []

  // ================================================================ settings and entities
  plan.add({ label: 'Settings', heading: true })
  nameCell('Currency', plan.add({ key: 'set.currency', label: 'Presentation currency', single: { text: pres }, note: 'Rates are in this currency per unit of each entity’s functional currency.' }), 'Presentation currency (consolidation)')
  nameCell('Tolerance', plan.add({ key: 'set.tolerance', label: 'Intercompany mismatch tolerance (larger mismatches are flagged)', format: MONEY, single: { input: o.tolerance } }), 'Largest intercompany mismatch not flagged (consolidation)')
  plan.add({})
  plan.add({ label: 'Entities', heading: true, note: 'Ownership is the group’s share; the rest is non-controlling interests (NCI).' })
  entities.forEach((e, i) => {
    plan.add({ key: `e${i}.name`, label: e.name, bold: true, single: { text: `${e.currency}${e.parent ? ' · parent' : ''}` }, note: e.source.title ? `From ${e.source.title}` : undefined })
    nameCell(`${slugs[i]}_Ownership`, plan.add({ key: `e${i}.own`, label: `${e.name}: group ownership`, format: PCT, single: { input: e.parent ? 1 : e.ownership } }), `Group ownership of ${e.name} (consolidation)`)
    nameCell(`${slugs[i]}_NCI`, plan.add({ key: `e${i}.nci`, label: `${e.name}: non-controlling interest`, format: PCT, single: F(`1-${N(`${slugs[i]}_Ownership`)}`) }), `Non-controlling interest in ${e.name} (consolidation)`)
  })

  // ================================================================ exchange rates
  if (entities.some((e) => e.foreign)) {
    plan.add({})
    plan.add({ label: `Exchange rates (${pres} per 1 unit of the entity’s currency)`, heading: true, note: o.marketRates ? 'Closing: FXRATE on the period end. Average: the mean of FXRATE on the period’s start and end. Type over them to fix a rate.' : 'Blue: type the rates for every period. Historical: the rate when the equity was contributed.' })
    entities.forEach((e, i) => {
      if (!e.foreign) return
      const r = e.rates
      const pair = `"${e.currency}","${pres}"`
      const closing = (p: number): Spec => (o.marketRates ? F(`FXRATE(${pair},PERIOD.END(${T}))`) : { input: r!.closing[p] })
      const average = (p: number): Spec => (o.marketRates ? F(`AVERAGE(FXRATE(${pair},PERIOD.START(${T})),FXRATE(${pair},PERIOD.END(${T})))`) : { input: r!.average[p] })
      const c = plan.add({ key: `e${i}.closing`, label: `${e.name}: closing rate (${pres}/${e.currency})`, format: RATE, cell: closing })
      nameRows(`${slugs[i]}_Closing`, c, c, `Closing rate per period, ${pres} per ${e.currency} (consolidation)`)
      const a = plan.add({ key: `e${i}.average`, label: `${e.name}: average rate (${pres}/${e.currency})`, format: RATE, cell: average })
      nameRows(`${slugs[i]}_Average`, a, a, `Average rate per period, ${pres} per ${e.currency} (consolidation)`)
      nameCell(`${slugs[i]}_Historical`, plan.add({ key: `e${i}.hist`, label: `${e.name}: historical rate for equity (${pres}/${e.currency})`, format: RATE, single: { input: r?.historical ?? 1 } }), `Historical rate for ${e.name}'s equity (consolidation)`)
    })
  }

  // ================================================================ mapping
  plan.add({})
  plan.add({ label: 'Mapping: entity lines to the group chart of accounts (local currency)', heading: true, note: 'Columns A–C: entity, group account and sign (blue: change them to re-map a line). Each line is linked from its sheet.' })
  const headerRow = plan.add({ label: 'Source line' })
  for (const [column, text] of [[META.entity, 'Entity'], [META.account, 'Group account'], [META.sign, 'Sign']] as const) extra.push([headerRow, column, { v: text, t: 1, s: styled('header') }])
  extra.push([headerRow, LABEL_COLUMN, { v: 'Source line', t: 1, s: styled('header') }])
  const mapped: Array<{ entity: number; line: MappingLine; row: number }> = []
  entities.forEach((e, i) => {
    for (const line of e.lines) {
      if (!line.account) continue
      const source = workbook.getSheetBySheetId(line.sheetId)
      if (!source) throw new Error(`${e.name}: a mapped line’s sheet no longer exists.`)
      const ref = quoteSheet(source.getName())
      const key = `m${mapped.length}`
      const row = plan.add({
        key, label: `${source.getName()}!${columnLabel(e.source.labelColumn)}${line.row + 1} ${line.label}`, format: MONEY,
        cell: (p) => F(`$${columnLabel(META.sign)}${plan.row(key) + 1}*${ref}!${columnLabel(e.source.firstColumn + p)}${line.row + 1}`),
      })
      mapped.push({ entity: i, line, row })
      extra.push([row, META.entity, { v: e.name, t: 1, s: styled('input') }])
      extra.push([row, META.account, { v: ACCOUNT_BY_ID.get(line.account)!.label, t: 1, s: styled('input') }])
      extra.push([row, META.sign, { v: line.sign, t: 2, s: styled('input', '0') }])
    }
  })
  const firstMap = mapped[0].row + 1
  const lastMap = mapped[mapped.length - 1].row + 1
  const metaRange = (column: number) => `$${columnLabel(column)}$${firstMap}:$${columnLabel(column)}$${lastMap}`

  // ================================================================ entities: local and translated
  const used = entities.map((_, i) => new Set(mapped.filter((m) => m.entity === i).map((m) => m.line.account)))
  const ordered = (i: number) => GROUP_ACCOUNTS.filter((a) => used[i].has(a.id))
  /** The key of an entity's line in the presentation currency (translated, or local for the presentation-currency entities); null when it has none. */
  const T_ = (i: number, account: string): string | null => {
    const key = entities[i].foreign ? `e${i}.t.${account}` : `e${i}.l.${account}`
    return used[i].has(account) || (account === 'cta' && entities[i].foreign) ? key : null
  }
  const sumOf = (keys: Array<string | null>, p: number) => {
    const parts = keys.filter((k): k is string => !!k).map((k) => at(k, p))
    return parts.length ? parts.join('+') : '0'
  }
  const accountsOfType = (i: number, types: AccountType[], view: 'l' | 't') => ordered(i).filter((a) => types.includes(a.type)).map((a) => `e${i}.${view}.${a.id}`)
  /** An entity's lines grouped as P&L, assets, liabilities and equity, each followed by its total (so totals sum the rows right above them). */
  const block = (i: number, view: 'l' | 't', label: string, line: (account: typeof GROUP_ACCOUNTS[number]) => (p: number) => Spec) => {
    const k = (x: string) => `e${i}.${view}.${x}`
    const groups: Array<[AccountType[], string, string]> = [[['pl'], 'ni', 'net income'], [['asset'], 'assets', 'total assets'], [['liability'], 'liabilities', 'total liabilities'], [['equity', 'retained'], 'equity', 'total equity']]
    for (const [types, total, text] of groups) {
      if (total !== 'ni') plan.add({})
      const rows: string[] = []
      for (const a of ordered(i).filter((x) => types.includes(x.type))) {
        plan.add({ key: k(a.id), label: a.label, format: MONEY, cell: line(a) })
        rows.push(k(a.id))
      }
      if (view === 't' && total === 'equity') {
        plan.add({
          key: k('cta'), label: ACCOUNT_BY_ID.get('cta')!.label, format: MONEY,
          cell: (p) => F(`${sumOf(accountsOfType(i, ['asset'], 't'), p)}-(${sumOf(accountsOfType(i, ['liability'], 't'), p)})-(${sumOf(accountsOfType(i, ['equity', 'retained'], 't'), p)})`),
        })
        rows.push(k('cta'))
      }
      plan.add({
        key: k(total), label: `${label}: ${text}`, total: true, format: MONEY,
        cell: (p) => F(rows.length ? `SUM(${plan.letter(p)}${plan.row(rows[0]) + 1}:${plan.letter(p)}${plan.row(rows[rows.length - 1]) + 1})` : '0'),
      })
    }
  }
  const localChecks: number[] = []
  entities.forEach((e, i) => {
    plan.add({})
    plan.add({ label: `${e.name} in ${e.currency}${e.foreign ? ' (local currency)' : ''}`, heading: true, note: 'Sums of the mapping rows by entity and group account (SUMIFS).' })
    block(i, 'l', e.name, (a) => (p) => {
      const key = `e${i}.l.${a.id}`
      const col = plan.letter(p)
      return F(`SUMIFS(${col}$${firstMap}:${col}$${lastMap},${metaRange(META.entity)},$${columnLabel(LABEL_COLUMN)}$${plan.row(`e${i}.name`) + 1},${metaRange(META.account)},$${columnLabel(LABEL_COLUMN)}${plan.row(key) + 1})`)
    })
    localChecks.push(plan.add({ key: `e${i}.l.check`, label: `${e.name}: balance check in ${e.currency} (assets − liabilities − equity)`, format: MONEY, cell: (p) => masked(`${at(`e${i}.l.assets`, p)}-${at(`e${i}.l.liabilities`, p)}-${at(`e${i}.l.equity`, p)}`) }))
    if (!e.foreign) return
    plan.add({})
    plan.add({ label: `${e.name} translated to ${pres}`, heading: true, note: 'P&L at the average rate, assets and liabilities at the closing rate, share capital and other equity at the historical rate; retained earnings roll forward at the average rate; the translation reserve balances it.' })
    const closing = (p: number) => at(`e${i}.closing`, p)
    const average = (p: number) => at(`e${i}.average`, p)
    const hist = N(`${slugs[i]}_Historical`)
    block(i, 't', `${e.name} in ${pres}`, (a) => {
      const local = (p: number) => at(`e${i}.l.${a.id}`, p)
      const rate = rateOf(a.type)
      return (p) => {
        if (rate === 'average') return F(`${local(p)}*${average(p)}`)
        if (rate === 'closing') return F(`${local(p)}*${closing(p)}`)
        if (rate === 'historical') return F(`${local(p)}*${hist}`)
        return F(p === 0 ? `${local(p)}*${hist}` : `${at(`e${i}.t.${a.id}`, p - 1)}+(${local(p)}-${local(p - 1)})*${average(p)}`)
      }
    })
  })

  // ================================================================ eliminations
  plan.add({})
  plan.add({ label: `Eliminations (${pres})`, heading: true, note: 'Intercompany pairs after translation, then the entries by group account.' })
  const balancePairs = o.pairs.filter((p) => p.kind === 'balance')
  const tradingPairs = o.pairs.filter((p) => p.kind === 'trading')
  const diffs: string[] = []
  balancePairs.forEach((pair, k) => {
    const a = entities[pair.from]
    const b = entities[pair.to]
    plan.add({ key: `pb${k}.rec`, label: `${a.name}: intercompany receivable from ${b.name}`, format: MONEY, cell: (p) => F(at(T_(pair.from, 'icReceivable')!, p)) })
    plan.add({ key: `pb${k}.pay`, label: `${b.name}: intercompany payable to ${a.name}`, format: MONEY, cell: (p) => F(at(T_(pair.to, 'icPayable')!, p)) })
    plan.add({ key: `pb${k}.diff`, label: 'Mismatch (receivable − payable)', format: MONEY, cell: (p) => masked(`${at(`pb${k}.rec`, p)}-${at(`pb${k}.pay`, p)}`) })
    diffs.push(`pb${k}.diff`)
  })
  tradingPairs.forEach((pair, k) => {
    const a = entities[pair.from]
    const b = entities[pair.to]
    plan.add({ key: `pt${k}.rev`, label: `${a.name}: intercompany revenue from ${b.name}`, format: MONEY, cell: (p) => F(at(T_(pair.from, 'icRevenue')!, p)) })
    plan.add({ key: `pt${k}.cost`, label: `${b.name}: intercompany cost with ${a.name}`, format: MONEY, cell: (p) => F(at(T_(pair.to, 'icCost')!, p)) })
    plan.add({ key: `pt${k}.diff`, label: 'Mismatch (revenue + cost; costs are negative)', format: MONEY, cell: (p) => masked(`${at(`pt${k}.rev`, p)}+${at(`pt${k}.cost`, p)}`) })
    diffs.push(`pt${k}.diff`)
  })
  const icRow = plan.add({ key: 'ic.max', label: 'Largest intercompany mismatch (absolute)', format: MONEY, cell: (p) => F(diffs.length ? `MAX(${diffs.map((d) => `ABS(${at(d, p)})`).join(',')})` : '0') })
  nameRows('IC_Mismatch', icRow, icRow, 'Largest intercompany mismatch per period, compared with Cons_Tolerance (consolidation)')

  const subs = entities.map((_, i) => i).filter((i) => !entities[i].parent)
  const NCI = (i: number) => N(`${slugs[i]}_NCI`)
  const OWN = (i: number) => N(`${slugs[i]}_Ownership`)
  const holders = entities.map((_, i) => i).filter((i) => used[i].has('investment'))
  const elim: Record<string, (p: number) => string> = {}
  if (balancePairs.length) {
    elim.icReceivable = (p) => `-(${balancePairs.map((_, k) => at(`pb${k}.rec`, p)).join('+')})`
    elim.icPayable = (p) => `-(${balancePairs.map((_, k) => at(`pb${k}.pay`, p)).join('+')})`
    elim.icDiffBs = (p) => `-(${balancePairs.map((_, k) => at(`pb${k}.diff`, p)).join('+')})`
  }
  if (tradingPairs.length) {
    elim.icRevenue = (p) => `-(${tradingPairs.map((_, k) => at(`pt${k}.rev`, p)).join('+')})`
    elim.icCost = (p) => `-(${tradingPairs.map((_, k) => at(`pt${k}.cost`, p)).join('+')})`
    elim.icDiffPl = (p) => tradingPairs.map((_, k) => at(`pt${k}.diff`, p)).join('+')
  }
  const subEquity0 = (i: number, p: number) => sumOf([T_(i, 'shareCapital'), T_(i, 'otherEquity')], p)
  if (subs.length) {
    if (holders.length) elim.investment = (p) => `-(${holders.map((i) => at(T_(i, 'investment')!, p)).join('+')})`
    elim.goodwill = (p) => `${holders.length ? `(${holders.map((i) => at(T_(i, 'investment')!, p)).join('+')})` : '0'}-(${subs.map((i) => `${OWN(i)}*(${subEquity0(i, p)})`).join('+')})`
    if (subs.some((i) => T_(i, 'shareCapital'))) elim.shareCapital = (p) => `-(${subs.filter((i) => T_(i, 'shareCapital')).map((i) => at(T_(i, 'shareCapital')!, p)).join('+')})`
    if (subs.some((i) => T_(i, 'otherEquity'))) elim.otherEquity = (p) => `-(${subs.filter((i) => T_(i, 'otherEquity')).map((i) => at(T_(i, 'otherEquity')!, p)).join('+')})`
    if (subs.some((i) => T_(i, 'retained'))) elim.retained = (p) => `-(${subs.filter((i) => T_(i, 'retained')).map((i) => `${NCI(i)}*${at(T_(i, 'retained')!, p)}`).join('+')})`
    if (subs.some((i) => entities[i].foreign)) elim.cta = (p) => `-(${subs.filter((i) => entities[i].foreign).map((i) => `${NCI(i)}*${at(`e${i}.t.cta`, p)}`).join('+')})`
    elim.nci = (p) => subs.map((i) => `${NCI(i)}*${at(`e${i}.${entities[i].foreign ? 't' : 'l'}.equity`, p)}`).join('+')
  }
  plan.add({ label: 'Entries by group account', bold: true })
  for (const a of GROUP_ACCOUNTS) {
    const f = elim[a.id]
    if (f) plan.add({ key: `x.${a.id}`, label: a.label, format: MONEY, cell: (p) => F(f(p)) })
  }
  const xOf = (types: AccountType[]) => GROUP_ACCOUNTS.filter((a) => types.includes(a.type) && elim[a.id]).map((a) => `x.${a.id}`)
  const checkBs = plan.add({ key: 'check.elimsBs', label: 'Check: balance-sheet eliminations (assets − liabilities − equity)', format: MONEY, cell: (p) => masked(`${sumOf(xOf(['asset']), p)}-(${sumOf(xOf(['liability']), p)})-(${sumOf(xOf(['equity', 'retained']), p)})`) })
  const checkPl = plan.add({ key: 'check.elimsPl', label: 'Check: P&L eliminations (net to zero)', format: MONEY, cell: (p) => masked(sumOf(xOf(['pl']), p)) })
  nameRows('Check_Elims', checkBs, checkPl, 'Eliminations net to zero: 0 in every period (consolidation)')

  // ================================================================ group
  plan.add({})
  plan.add({ label: `Group (${pres})`, heading: true, note: 'Sum of the entities in the presentation currency plus the eliminations.' })
  const groupAccounts = GROUP_ACCOUNTS.filter((a) => elim[a.id] || entities.some((_, i) => T_(i, a.id)))
  const groupKeys: Record<string, string> = {}
  const addGroup = (a: typeof GROUP_ACCOUNTS[number]) => {
    const parts = [...entities.map((_, i) => T_(i, a.id)), elim[a.id] ? `x.${a.id}` : null]
    groupKeys[a.id] = `g.${a.id}`
    plan.add({ key: `g.${a.id}`, label: a.label, format: MONEY, cell: (p) => F(sumOf(parts, p)) })
  }
  const groupOf = (types: AccountType[]) => groupAccounts.filter((a) => types.includes(a.type)).map((a) => `g.${a.id}`)
  for (const a of groupAccounts.filter((x) => x.type === 'pl')) addGroup(a)
  const niRow = plan.add({ key: 'g.ni', label: 'Net income', total: true, format: MONEY, cell: (p) => F(sumOf(groupOf(['pl']), p)) })
  nameRows('Group_NetIncome', niRow, niRow, 'Group net income per period (consolidation)')
  plan.add({ key: 'g.nciNi', label: 'of which non-controlling interests', format: MONEY, cell: (p) => F(subs.length ? subs.map((i) => `${NCI(i)}*${at(`e${i}.${entities[i].foreign ? 't' : 'l'}.ni`, p)}`).join('+') : '0') })
  plan.add({ key: 'g.ownersNi', label: 'of which owners of the parent', format: MONEY, cell: (p) => F(`${at('g.ni', p)}-${at('g.nciNi', p)}`) })
  plan.add({})
  for (const a of groupAccounts.filter((x) => x.type === 'asset')) addGroup(a)
  const assetsRow = plan.add({ key: 'g.assets', label: 'Total assets', total: true, format: MONEY, cell: (p) => F(sumOf(groupOf(['asset']), p)) })
  nameRows('Group_TotalAssets', assetsRow, assetsRow, 'Group total assets per period (consolidation)')
  for (const a of groupAccounts.filter((x) => x.type === 'liability')) addGroup(a)
  plan.add({ key: 'g.liabilities', label: 'Total liabilities', total: true, format: MONEY, cell: (p) => F(sumOf(groupOf(['liability']), p)) })
  for (const a of groupAccounts.filter((x) => x.type === 'equity' || x.type === 'retained')) addGroup(a)
  const equityRow = plan.add({ key: 'g.equity', label: 'Total equity', total: true, format: MONEY, cell: (p) => F(sumOf(groupOf(['equity', 'retained']), p)) })
  nameRows('Group_Equity', equityRow, equityRow, 'Group total equity per period, NCI included (consolidation)')
  if (groupKeys.nci) nameRows('NCI', plan.row('g.nci'), plan.row('g.nci'), 'Non-controlling interests per period (consolidation)')
  plan.add({ key: 'g.le', label: 'Total liabilities and equity', total: true, format: MONEY, cell: (p) => F(`${at('g.liabilities', p)}+${at('g.equity', p)}`) })
  plan.add({})
  plan.add({ label: 'Checks', heading: true, note: 'Every check is 0 when the consolidation ties (the Check Model chip and the spreadsheet tests read them).' })
  const balanceRow = plan.add({ key: 'check.balance', label: 'Group balance check (total assets − total liabilities and equity)', format: MONEY, cell: (p) => masked(`${at('g.assets', p)}-${at('g.le', p)}`) })
  nameRows('Check_Balance', balanceRow, balanceRow, 'Group balance sheet balances: 0 in every period (consolidation)')
  const localFirst = plan.add({ key: 'check.local', label: 'Entities balance in their own currency (sum of the entity checks above)', format: MONEY, cell: (p) => masked(localChecks.map((r) => `${plan.letter(p)}${r + 1}`).join('+')) })
  nameRows('Check_Local', localFirst, localFirst, 'Each entity’s own balance sheet balances: 0 in every period (consolidation)')

  // ================================================================ cells
  const noteColumn = tl.columns[n - 1] + 2
  const cells = plan.cells(noteColumn)
  const put = (target: Record<number, Record<number, ICellData>>, row: number, column: number, cell: ICellData) => {
    ;(target[row] ??= {})[column] = cell
  }
  for (const [row, column, cell] of extra) put(cells, row, column, cell)
  put(cells, site.startRow, LABEL_COLUMN, { v: `Consolidation workings — ${entities.length} entities in ${pres}`, t: 1, s: styled('title') })
  put(cells, site.startRow + 1, LABEL_COLUMN, { v: `Blue cells are inputs. The summary is on the “${summarySheet.name}” sheet. Parent: ${entities.find((e) => e.parent)!.name}.`, t: 1, s: styled('note') })

  // ================================================================ the summary sheet (one period, columns per entity)
  const sumCols = { entities: entities.map((_, i) => 1 + i), eliminations: 1 + entities.length, group: 2 + entities.length }
  const summaryRows: Record<string, number> = {}
  const summaryCells: Record<number, Record<number, ICellData>> = {}
  const ws = (row: number) => `${quoteSheet(sheetName)}!$${columnLabel(tl.columns[0])}$${row + 1}:$${columnLabel(tl.columns[n - 1])}$${row + 1}`
  const PERIOD = N('Period')
  const pick = (key: string) => `INDEX(${ws(plan.row(key))},${PERIOD})`
  let r = 0
  put(summaryCells, r++, 0, { v: `Consolidation (${pres})`, t: 1, s: styled('title') })
  put(summaryCells, r++, 0, { v: `One period as columns: each entity translated into ${pres}, the eliminations and the group. Change the period number to see another; workings on “${sheetName}”.`, t: 1, s: styled('note') })
  r++
  const periodRow = r
  put(summaryCells, r, 0, { v: `Period number (1–${n})`, t: 1, s: styled('label', undefined, true) })
  const lastActual = tl.periods.reduce((last, p, i) => (p.actual ? i : last), -1)
  put(summaryCells, r++, 1, { v: (lastActual >= 0 ? lastActual : n - 1) + 1, t: 2, s: styled('input', '0') })
  names.push({ name: PERIOD, ref: absCell(summarySheet.name, periodRow, 1), comment: 'Period shown on the consolidation summary (consolidation)' })
  nameMap.Period = PERIOD
  put(summaryCells, r, 0, { v: 'Period ending', t: 1, s: styled('label') })
  put(summaryCells, r++, 1, { f: `=INDEX(${tl.name('End')},${PERIOD})`, s: styled('link', FMT.date) })
  r++
  const head = r++
  put(summaryCells, head, 0, { v: `${pres}`, t: 1, s: styled('header') })
  entities.forEach((e, i) => put(summaryCells, head, sumCols.entities[i], { v: e.foreign ? `${e.name} (${e.currency}→${pres})` : e.name, t: 1, s: { ...styled('header'), ht: 3 } }))
  put(summaryCells, head, sumCols.eliminations, { v: 'Eliminations', t: 1, s: { ...styled('header'), ht: 3 } })
  put(summaryCells, head, sumCols.group, { v: 'Group', t: 1, s: { ...styled('header'), ht: 3 } })
  const lineRow = (id: string, label: string, keys: Array<string | null>, eliminationKey: string | null, groupKey: string) => {
    const row = r++
    summaryRows[id] = row
    put(summaryCells, row, 0, { v: label, t: 1, s: styled('label') })
    keys.forEach((k, i) => {
      if (k) put(summaryCells, row, sumCols.entities[i], { f: `=${pick(k)}`, s: styled('link', MONEY) })
    })
    if (eliminationKey) put(summaryCells, row, sumCols.eliminations, { f: `=${pick(eliminationKey)}`, s: styled('link', MONEY) })
    put(summaryCells, row, sumCols.group, { f: `=${pick(groupKey)}`, s: styled('link', MONEY) })
    return row
  }
  const totalRow = (id: string, label: string, from: number, to: number) => {
    const row = r++
    summaryRows[id] = row
    put(summaryCells, row, 0, { v: label, t: 1, s: styled('label', undefined, true, true) })
    for (const c of [...sumCols.entities, sumCols.eliminations, sumCols.group]) {
      put(summaryCells, row, c, from <= to ? { f: `=SUM(${columnLabel(c)}${from + 1}:${columnLabel(c)}${to + 1})`, s: styled('formula', MONEY, true, true) } : { v: 0, t: 2, s: styled('formula', MONEY, true, true) })
    }
    return row
  }
  const section = (title: string) => put(summaryCells, r++, 0, { v: title, t: 1, s: styled('label', undefined, true) })
  const accountLine = (a: typeof GROUP_ACCOUNTS[number]) => {
    const keys = entities.map((_, i) => (a.id === 'cta' ? (entities[i].foreign ? `e${i}.t.cta` : null) : T_(i, a.id)))
    return lineRow(a.id, a.label, keys, elim[a.id] ? `x.${a.id}` : null, `g.${a.id}`)
  }
  section('Income statement')
  const plStart = r
  for (const a of groupAccounts.filter((x) => x.type === 'pl')) accountLine(a)
  const ni = totalRow('ni', 'Net income', plStart, r - 1)
  const nciRow = r++
  summaryRows.nciNi = nciRow
  put(summaryCells, nciRow, 0, { v: 'of which non-controlling interests', t: 1, s: styled('label') })
  put(summaryCells, nciRow, sumCols.group, { f: `=${pick('g.nciNi')}`, s: styled('link', MONEY) })
  const ownersRow = r++
  summaryRows.ownersNi = ownersRow
  put(summaryCells, ownersRow, 0, { v: 'of which owners of the parent', t: 1, s: styled('label') })
  put(summaryCells, ownersRow, sumCols.group, { f: `=${columnLabel(sumCols.group)}${ni + 1}-${columnLabel(sumCols.group)}${nciRow + 1}`, s: styled('formula', MONEY) })
  r++
  section('Balance sheet')
  const aStart = r
  for (const a of groupAccounts.filter((x) => x.type === 'asset')) accountLine(a)
  const assets = totalRow('assets', 'Total assets', aStart, r - 1)
  const lStart = r
  for (const a of groupAccounts.filter((x) => x.type === 'liability')) accountLine(a)
  const liabilities = totalRow('liabilities', 'Total liabilities', lStart, r - 1)
  const eStart = r
  for (const a of groupAccounts.filter((x) => x.type === 'equity' || x.type === 'retained')) accountLine(a)
  const equity = totalRow('equity', 'Total equity', eStart, r - 1)
  const le = r++
  summaryRows.le = le
  put(summaryCells, le, 0, { v: 'Total liabilities and equity', t: 1, s: styled('label', undefined, true, true) })
  const check = r++
  summaryRows.check = check
  put(summaryCells, check, 0, { v: 'Balance check (total assets − total liabilities and equity)', t: 1, s: styled('label') })
  for (const c of [...sumCols.entities, sumCols.eliminations, sumCols.group]) {
    const L = columnLabel(c)
    put(summaryCells, le, c, { f: `=${L}${liabilities + 1}+${L}${equity + 1}`, s: styled('formula', MONEY, true, true) })
    put(summaryCells, check, c, { f: `=IF(ABS(${L}${assets + 1}-${L}${le + 1})<0.000001,0,${L}${assets + 1}-${L}${le + 1})`, s: styled('formula', MONEY) })
  }
  const widths: Record<number, number> = { 0: 300 }
  for (const c of [...sumCols.entities, sumCols.eliminations, sumCols.group]) widths[c] = 130
  const summaryShape = { rowCount: Math.max(100, r + 20), columnCount: Math.max(12, sumCols.group + 4), widths, freeze: { rows: head + 1, columns: 1 } }

  const range = (key: string, last = key) => `${quoteSheet(sheetName)}!${columnLabel(tl.columns[0])}${plan.row(key) + 1}:${columnLabel(tl.columns[n - 1])}${plan.row(last) + 1}`
  const tests = [
    { name: `Group balance sheet balances (${sheetName})`, range: range('check.balance'), message: 'The group’s total assets differ from its liabilities and equity.' },
    { name: `Consolidation eliminations net to zero (${sheetName})`, range: range('check.elimsBs', 'check.elimsPl'), message: 'The eliminations do not net to zero.' },
  ]
  return {
    cells, summaryCells, plan, site, names, nameMap, tests, noteColumn, summaryShape, summarySheet,
    summary: { rows: summaryRows, columns: sumCols, periodCell: { row: periodRow, column: 1 } },
  }
}

export interface ConsolidationPreview {
  sheetName: string
  workingsName: string
  rows: number
  periods: number
  mapped: number
}

/** What the dialog shows (throws the problem when the options cannot be built). */
export function previewConsolidation(api: FUniver, o: ConsolidationOptions): ConsolidationPreview {
  const planned = planConsolidation(api, o, 'preview')
  return {
    sheetName: planned.summarySheet.name,
    workingsName: planned.site.sheet.name,
    rows: planned.plan.endRow - planned.site.startRow + 1,
    periods: planned.site.timeline.periods.length,
    mapped: o.entities.reduce((n, e) => n + e.lines.filter((l) => l.account).length, 0),
  }
}

let runs = 0

/** Builds the consolidation as one undo step. Throws (changing nothing) on bad options. */
export async function buildConsolidation(api: FUniver, o: ConsolidationOptions, deps: BlockDependencies = {}): Promise<Consolidation> {
  const runId = `${++runs}-${Math.random().toString(36).slice(2, 8)}`
  const planned = planConsolidation(api, o, runId)
  const { site, plan } = planned
  const injector = injectorOf(api)
  const workbook = workbookOf(injector, o.unitId)
  const unitId = workbook.getUnitId()
  const tl = site.timeline
  const widths: Record<number, number> = { 0: 110, 1: 170, 2: 50, [LABEL_COLUMN]: 380 }
  for (const c of tl.columns) widths[c] = 96
  const tests = await writeBlock(api, {
    unitId,
    label: CONSOLIDATION_LABEL,
    group: 'consolidation',
    site,
    cells: planned.cells,
    sheetShape: { rowCount: Math.max(200, plan.endRow + 40), columnCount: Math.max(26, planned.noteColumn + 6), widths, freeze: { rows: site.newTimeline!.anchor.row + HEADER_ROWS.length, columns: LABEL_COLUMN + 1 } },
    newSheets: [{ id: planned.summarySheet.id, name: planned.summarySheet.name, cells: planned.summaryCells, shape: planned.summaryShape }],
    activate: planned.summarySheet.id,
    names: planned.names,
    tests: planned.tests,
  }, deps)
  const resolved = getTimeline(unitId, tl.timeline.name) ?? tl
  const rows = plan.rows
  const sheetName = site.sheet.name
  return {
    unitId,
    sheet: planned.summarySheet,
    workings: { id: site.sheet.id, name: sheetName },
    timeline: { name: resolved.timeline.name, columns: resolved.columns },
    rows,
    summary: planned.summary,
    names: planned.nameMap,
    tests,
    a1: (key, period) => {
      const row = rows[key]
      if (row === undefined) throw new Error(`The consolidation has no line ${key}.`)
      return `${quoteSheet(sheetName)}!${columnLabel(resolved.columns[period])}${row + 1}`
    },
  }
}

/** The group timeline from an entity's source: its timeline's periods when it has one. */
function sourceTimeline(unitId: string, source: EntitySource): ResolvedTimeline | null {
  if (source.timelineName) return getTimeline(unitId, source.timelineName)
  const tl = timelineAt(unitId, source.sheetIds[0], 0, source.firstColumn)
  return tl && tl.columns[0] === source.firstColumn ? tl : null
}

export function timelineOfSource(unitId: string, source: EntitySource): ConsolidationOptions['timeline'] | null {
  const tl = sourceTimeline(unitId, source)
  if (!tl) return null
  const t = tl.timeline
  return {
    firstPeriodStart: t.firstPeriodStart, periodicity: t.periodicity, count: t.count, fiscalYearEndMonth: t.fiscalYearEndMonth,
    ...(t.actualsThrough ? { actualsThrough: t.actualsThrough } : {}), ...(t.stubStart ? { stubStart: t.stubStart } : {}), ...(t.stubEnd ? { stubEnd: t.stubEnd } : {}),
  }
}

