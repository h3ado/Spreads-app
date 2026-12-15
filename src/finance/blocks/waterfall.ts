/**
 * Distribution waterfall block (Finance › Build Model › Distribution Waterfall…): LP/GP splits of
 * a fund's distributions, tier by tier and period by period, as ordinary formulas on a timeline
 * with named inputs (blue), written as ONE undo step ("Build distribution waterfall").
 *
 * Tiers, applied to each period's distributions in order (README "Distribution waterfall"):
 *  1. Return of capital and 2. preferred return — up to the hurdle account: contributions
 *     compounded at the preferred return less what investors have had back. "annual": the pref
 *     accrues simply within a fiscal year and compounds at its end; "irr": it compounds daily
 *     ((1+r)^(days/365), XIRR's convention), so clearing it gives investors exactly that IRR.
 *  3. GP catch-up — c% to the GP until the GP has `carry` of all profit distributed so far:
 *     MAX(0, (carry × investor profit − (1−carry) × GP carry) / (c − carry)), cumulative.
 *  4. Carried interest split (e.g. 80/20) — up to the optional second hurdle (an IRR hurdle
 *     account like tier 2: investors' share capped at what clears it), then
 *  5. the second split (e.g. 70/30).
 * Investors are LPs and the GP pro rata to capital (the GP's share of contributions); carried
 * interest is the GP's on top. European (whole fund): one waterfall over the fund's flows.
 * American (deal by deal, simplified): one waterfall per deal with its own cumulative tracking,
 * summed for the fund. Check row: the tiers add up to the distributions in every period.
 *
 * No UI imports: runs headless (tests/finance/waterfall.test.ts).
 */
import type { FUniver, ICellData } from '@univerjs/presets'
import { columnLabel } from '../../audit/formula/parse'
import { FMT } from '../templates/builder'
import { getTimeline, type ResolvedTimeline } from '../timeline/api'
import { HEADER_ROWS } from '../timeline/header'
import {
  absCell, absRow, type BlockDependencies, type BlockPlacement, type BlockSite, type BlockTimeline, finite, freePrefix, injectorOf, overwrites,
  quoteSheet, resolveSite, RowPlan, type Spec, styled, timelineProblem, tlArg, uniqueSlugs, workbookOf, writeBlock,
} from './common'

export const WATERFALL_LABEL = 'Build distribution waterfall'

export interface WaterfallDeal {
  name: string
  /** Per timeline period (index 0 = the first period; missing = 0), positive amounts. */
  contributions: number[]
  distributions: number[]
}

export type WaterfallInput =
  | { kind: 'cashflows'; deals: WaterfallDeal[]; /** GP's share of contributions (its commitment), 0–1. */ gpShare: number }
  | { kind: 'commitments'; lpCommitment: number; gpCommitment: number; /** Period number (1-based) the capital is called in. */ callPeriod: number; exitPeriod: number; exitProceeds: number }

export interface WaterfallOptions {
  unitId?: string
  timeline: BlockTimeline
  placement: BlockPlacement
  structure: 'european' | 'american'
  input: WaterfallInput
  pref: { rate: number; compounding: 'annual' | 'irr' }
  /** Share of catch-up distributions going to the GP (1 = 100%); 0 = no catch-up. */
  catchUp: number
  /** GP carried interest share of the split (0.2 = 80/20). */
  carry: number
  /** Optional second tier: above an investor IRR of `hurdle`, the GP gets `carry`. */
  secondTier?: { hurdle: number; carry: number } | null
  daysInYear?: number
  scenarioInputs?: boolean
}

export interface Waterfall {
  unitId: string
  sheet: { id: string; name: string }
  timeline: { name: string; columns: number[] }
  startRow: number
  endRow: number
  labelColumn: number
  /** Row (0-based) of every line by key (`lp.total`, `gp.carry`, `fund.roc`, `deal0.check`…). */
  rows: Record<string, number>
  /** Waterfall units: `fund` (European) or one per deal (American), with their row-key prefixes. */
  units: Array<{ key: string; name: string }>
  /** Result cells (first period column): LP/GP IRR and MOIC, total GP carry. */
  results: { lpIrr: number; gpIrr: number; lpMoic: number; gpMoic: number; gpCarry: number; distributions: number }
  names: Record<string, string>
  scenarioInputs: string[]
  tests: string[]
  a1(key: string, period: number): string
}

const MONEY = FMT.money
const PCT = '0.00%'

/** A two-deal fund over six years: 8% pref, 100% catch-up, 80/20. */
export function defaultWaterfallOptions(today = new Date()): WaterfallOptions {
  return {
    timeline: { kind: 'new', firstPeriodStart: `${today.getFullYear()}-01-01`, periodicity: 'year', count: 6, fiscalYearEndMonth: 12 },
    placement: { kind: 'new-sheet' },
    structure: 'european',
    input: {
      kind: 'cashflows',
      gpShare: 0.02,
      deals: [
        { name: 'Deal A', contributions: [600], distributions: [0, 0, 0, 1100] },
        { name: 'Deal B', contributions: [0, 400], distributions: [0, 0, 0, 0, 250, 350] },
      ],
    },
    pref: { rate: 0.08, compounding: 'annual' },
    catchUp: 1,
    carry: 0.2,
    secondTier: null,
    daysInYear: 365,
    scenarioInputs: false,
  }
}

const rateOk = (x: number, min = 0, max = 1) => finite(x) && x >= min && x <= max

/** Why the options cannot be built, in words; null when they can. */
export function waterfallProblem(o: WaterfallOptions): string | null {
  const t = timelineProblem(o.timeline)
  if (t) return t
  if (!rateOk(o.pref.rate, 0, 1)) return 'The preferred return must be 0% to 100%.'
  if (!rateOk(o.carry, 0, 0.99)) return 'The carried interest must be 0% to 99%.'
  if (!finite(o.catchUp) || o.catchUp < 0 || o.catchUp > 1) return 'The catch-up must be 0% (none) to 100%.'
  if (o.catchUp > 0 && o.catchUp <= o.carry) return 'The catch-up share must be more than the carried interest (or 0% for no catch-up).'
  if (o.secondTier) {
    if (!rateOk(o.secondTier.hurdle, 0, 1)) return 'The second hurdle must be 0% to 100%.'
    if (o.secondTier.hurdle <= o.pref.rate) return 'The second hurdle must be above the preferred return.'
    if (!rateOk(o.secondTier.carry, 0, 0.99)) return 'The second tier’s carried interest must be 0% to 99%.'
  }
  if (o.daysInYear !== undefined && (!finite(o.daysInYear) || o.daysInYear < 360 || o.daysInYear > 366)) return 'Days in a year must be 360 to 366.'
  const input = o.input
  if (input.kind === 'cashflows') {
    if (!input.deals.length) return 'Add at least one deal.'
    if (input.deals.length > 8) return 'At most 8 deals.'
    if (!rateOk(input.gpShare, 0, 1)) return 'The GP’s share of contributions must be 0% to 100%.'
    for (const deal of input.deals) {
      if (!deal.name.trim()) return 'Give every deal a name.'
      if (deal.name.length > 40) return `${deal.name}: a name can be at most 40 characters.`
      if ([...deal.contributions, ...deal.distributions].some((x) => !finite(x) || x < 0)) return `${deal.name}: contributions and distributions are zero or more.`
    }
    if (!input.deals.some((d) => d.contributions.some((x) => x > 0))) return 'Some deal needs a contribution.'
  } else {
    if (!finite(input.lpCommitment) || input.lpCommitment < 0 || !finite(input.gpCommitment) || input.gpCommitment < 0) return 'Commitments are zero or more.'
    if (input.lpCommitment + input.gpCommitment <= 0) return 'Enter the LP and GP commitments.'
    if (!finite(input.exitProceeds) || input.exitProceeds < 0) return 'The exit proceeds are zero or more.'
    if (!Number.isInteger(input.callPeriod) || input.callPeriod < 1 || !Number.isInteger(input.exitPeriod) || input.exitPeriod < 1) return 'Choose the call and exit periods.'
    if (input.exitPeriod < input.callPeriod) return 'The exit comes after the capital is called.'
    if (o.timeline.kind === 'new' && input.exitPeriod > o.timeline.count) return `The exit period is past the timeline’s ${o.timeline.count} periods.`
  }
  return null
}

export interface WaterfallPreview {
  sheetName: string
  isNewSheet: boolean
  firstRow: number
  lastRow: number
  firstColumn: number
  lastColumn: number
  periods: number
  overwrites: number
}

interface Planned {
  site: BlockSite
  plan: RowPlan
  cells: Record<number, Record<number, ICellData>>
  names: Array<{ name: string; ref: string; comment: string }>
  nameMap: Record<string, string>
  tests: Array<{ name: string; range: string; message: string }>
  units: Array<{ key: string; name: string }>
  scenarioInputs: string[]
  noteColumn: number
}

const TIERS = ['roc', 'pref', 'cu', 's1', 's2'] as const

function planWaterfall(api: FUniver, o: WaterfallOptions, runId: string): Planned {
  const problem = waterfallProblem(o)
  if (problem) throw new Error(problem)
  const injector = injectorOf(api)
  const workbook = workbookOf(injector, o.unitId)
  const unitId = workbook.getUnitId()
  const site = resolveSite(injector, workbook, { timeline: o.timeline, placement: o.placement, base: 'Waterfall', runId })
  const tl: ResolvedTimeline = site.timeline
  if (site.labelColumn >= tl.columns[0]) throw new Error('The block’s labels must be left of the timeline’s first period column: choose a cell further left, or a new sheet.')
  const n = tl.periods.length
  const input = o.input
  if (input.kind === 'commitments' && input.exitPeriod > n) throw new Error(`The exit period is past the timeline’s ${n} periods.`)
  const T = tlArg(tl)
  const hasCatchUp = o.catchUp > 0
  const tier2 = !!o.secondTier
  const deals = input.kind === 'cashflows' ? input.deals : [{ name: 'Fund', contributions: [], distributions: [] }]
  const dealSlugs = uniqueSlugs(deals.map((d) => d.name), 'Deal')
  const american = o.structure === 'american' && input.kind === 'cashflows' && deals.length > 1

  const keys = ['PrefRate', 'Carry', 'GPShare', 'DaysInYear', 'Tolerance', 'LP_IRR', 'GP_IRR', 'LP_MOIC', 'GP_MOIC', 'GP_Carry', 'LP_Distributions', 'GP_Distributions', 'Check',
    ...(hasCatchUp ? ['CatchUp'] : []), ...(tier2 ? ['Hurdle2', 'Carry2'] : []),
    ...(input.kind === 'commitments' ? ['LPCommitment', 'GPCommitment', 'CallPeriod', 'ExitPeriod', 'ExitProceeds'] : [])]
  const prefix = freePrefix(injector, unitId, 'WF', (pre) => keys.map((k) => `${pre}_${k}`))
  const N = (key: string) => `${prefix}_${key}`

  const startRow = site.startRow
  const body = site.newTimeline ? site.newTimeline.anchor.row + HEADER_ROWS.length + 1 : startRow + 6
  const plan = new RowPlan(body, site.labelColumn, tl.columns)
  const sheetName = site.sheet.name
  const names: Planned['names'] = []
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
  const prev = (key: string, p: number) => plan.at(key, p - 1)
  const DIY = N('DaysInYear')
  const yf = `PERIOD.DAYS(${T})/${DIY}`
  const masked = (diff: string) => F(`IF(ABS(${diff})<${N('Tolerance')},0,${diff})`)
  const scenarioInputs: string[] = []
  const pctText = (x: number) => `${Math.round(x * 1000) / 10}%`

  // ================================================================ settings
  plan.add({ label: 'Terms', heading: true })
  nameCell('PrefRate', plan.add({ key: 'set.pref', label: o.pref.compounding === 'irr' ? 'Preferred return (IRR hurdle, a year)' : 'Preferred return (a year, compounding annually)', format: PCT, single: { input: o.pref.rate } }), 'Preferred return a year (waterfall)')
  if (hasCatchUp) nameCell('CatchUp', plan.add({ key: 'set.catchUp', label: 'GP catch-up (share of distributions to the GP until it has its carry)', format: PCT, single: { input: o.catchUp } }), 'GP catch-up share (waterfall)')
  nameCell('Carry', plan.add({ key: 'set.carry', label: 'Carried interest (GP share of profits above the hurdle)', format: PCT, single: { input: o.carry } }), 'Carried interest (waterfall)')
  if (tier2) {
    nameCell('Hurdle2', plan.add({ key: 'set.hurdle2', label: 'Second hurdle (investor IRR, a year)', format: PCT, single: { input: o.secondTier!.hurdle } }), 'Second hurdle IRR (waterfall)')
    nameCell('Carry2', plan.add({ key: 'set.carry2', label: 'Carried interest above the second hurdle', format: PCT, single: { input: o.secondTier!.carry } }), 'Second tier carried interest (waterfall)')
  }
  if (input.kind === 'commitments') {
    nameCell('LPCommitment', plan.add({ key: 'set.lp', label: 'LP commitment', format: MONEY, single: { input: input.lpCommitment } }), 'LP commitment (waterfall)')
    nameCell('GPCommitment', plan.add({ key: 'set.gp', label: 'GP commitment', format: MONEY, single: { input: input.gpCommitment } }), 'GP commitment (waterfall)')
    nameCell('CallPeriod', plan.add({ key: 'set.call', label: 'Capital called in period number', format: '0', single: { input: input.callPeriod } }), 'Period the commitments are called in (waterfall)')
    nameCell('ExitPeriod', plan.add({ key: 'set.exit', label: 'Exit in period number', format: '0', single: { input: input.exitPeriod } }), 'Exit period (waterfall)')
    nameCell('ExitProceeds', plan.add({ key: 'set.proceeds', label: 'Exit proceeds', format: MONEY, single: { input: input.exitProceeds } }), 'Exit proceeds (waterfall)')
    nameCell('GPShare', plan.add({ key: 'set.gpShare', label: 'GP share of capital (GP commitment ÷ all commitments)', format: PCT, single: { f: `IF(${N('LPCommitment')}+${N('GPCommitment')}=0,0,${N('GPCommitment')}/(${N('LPCommitment')}+${N('GPCommitment')}))` } }), 'GP share of capital (waterfall)')
  } else {
    nameCell('GPShare', plan.add({ key: 'set.gpShare', label: 'GP share of contributions (its commitment, invested alongside the LPs)', format: PCT, single: { input: input.gpShare } }), 'GP share of capital (waterfall)')
  }
  nameCell('DaysInYear', plan.add({ key: 'set.diy', label: 'Days in a year (365 matches XIRR)', format: '0', single: { input: o.daysInYear ?? 365 } }), 'Days in a year (waterfall)')
  nameCell('Tolerance', plan.add({ key: 'set.tolerance', label: 'Check tolerance (differences smaller than this show as 0)', format: '0.000000', single: { input: 0.000001 } }), 'Check tolerance (waterfall)')
  if (o.scenarioInputs) scenarioInputs.push(N('PrefRate'), N('Carry'), ...(input.kind === 'commitments' ? [N('ExitProceeds')] : []))
  const G = N('GPShare')

  // ================================================================ cash flows
  plan.add({})
  if (input.kind === 'cashflows') {
    plan.add({ label: 'Contributions (capital called, positive)', heading: true, note: 'Blue rows: amounts per period. Contributions and distributions are dated at period ends.' })
    deals.forEach((deal, i) => plan.add({ key: `deal${i}.cIn`, label: deal.name.trim(), format: MONEY, cell: (p) => ({ input: deal.contributions[p] ?? 0 }) }))
    plan.add({ key: 'fund.cIn', label: 'Total contributions', total: true, format: MONEY, cell: (p) => F(`SUM(${plan.letter(p)}${plan.row('deal0.cIn') + 1}:${plan.letter(p)}${plan.row(`deal${deals.length - 1}.cIn`) + 1})`) })
    plan.add({})
    plan.add({ label: 'Distributions (proceeds available to distribute)', heading: true })
    deals.forEach((deal, i) => plan.add({ key: `deal${i}.dIn`, label: deal.name.trim(), format: MONEY, cell: (p) => ({ input: deal.distributions[p] ?? 0 }) }))
    plan.add({ key: 'fund.dIn', label: 'Total distributions', total: true, format: MONEY, cell: (p) => F(`SUM(${plan.letter(p)}${plan.row('deal0.dIn') + 1}:${plan.letter(p)}${plan.row(`deal${deals.length - 1}.dIn`) + 1})`) })
  } else {
    plan.add({ label: 'Cash flows', heading: true, note: 'From the commitments: capital called in one period, proceeds in the exit period (dated at period ends).' })
    plan.add({ key: 'fund.cIn', label: 'Capital called (LP and GP commitments)', format: MONEY, cell: () => F(`IF(PERIOD.INDEX(${T})=${N('CallPeriod')},${N('LPCommitment')}+${N('GPCommitment')},0)`) })
    plan.add({ key: 'fund.dIn', label: 'Exit proceeds', format: MONEY, cell: () => F(`IF(PERIOD.INDEX(${T})=${N('ExitPeriod')},${N('ExitProceeds')},0)`) })
  }

  // ================================================================ waterfall units
  const CU = N('CatchUp')
  const CARRY = N('Carry')
  const CARRY2 = N('Carry2')
  const unit = (u: string, title: string, cKey: string, dKey: string) => {
    const k = (x: string) => `${u}.${x}`
    plan.add({})
    plan.add({ label: title, heading: true })
    plan.add({ key: k('c'), label: 'Contributions', format: MONEY, cell: (p) => F(at(cKey, p)) })
    plan.add({ key: k('d'), label: 'Distributions', format: MONEY, cell: (p) => F(at(dKey, p)) })
    // Tiers 1–2: the hurdle account.
    if (o.pref.compounding === 'annual') {
      plan.add({ key: k('accrual'), label: 'Preferred return accrued in the period (simple)', format: MONEY, cell: (p) => (p === 0 ? null : F(`${prev(k('base'), p)}*${N('PrefRate')}*${yf}`)) })
      plan.add({ key: k('hb'), label: 'Capital and preferred return due, before distributions', format: MONEY, cell: (p) => F(p === 0 ? at(k('c'), p) : `${prev(k('base'), p)}+${prev(k('acc'), p)}+${at(k('accrual'), p)}+${at(k('c'), p)}`) })
    } else {
      plan.add({ key: k('hb'), label: 'Capital and preferred return due, before distributions', format: MONEY, cell: (p) => F(p === 0 ? at(k('c'), p) : `${prev(k('ha'), p)}*(1+${N('PrefRate')})^(${yf})+${at(k('c'), p)}`) })
    }
    plan.add({ key: k('t12'), label: 'Paid to clear it (capital and preferred return)', format: MONEY, cell: (p) => F(`MIN(${at(k('d'), p)},${at(k('hb'), p)})`) })
    plan.add({ key: k('ha'), label: 'Capital and preferred return still due', format: MONEY, cell: (p) => F(`${at(k('hb'), p)}-${at(k('t12'), p)}`) })
    if (o.pref.compounding === 'annual') {
      plan.add({ key: k('acc'), label: 'of which preferred return not yet compounded', format: MONEY, cell: (p) => (p === 0 ? null : F(`IF(PERIOD.FLAG("last_of_fy",${T}),0,MIN(${prev(k('acc'), p)}+${at(k('accrual'), p)},${at(k('ha'), p)}))`)) })
      plan.add({ key: k('base'), label: 'Compounding base (capital and compounded preferred return)', format: MONEY, cell: (p) => F(p === 0 ? at(k('ha'), p) : `${at(k('ha'), p)}-${at(k('acc'), p)}`) })
    }
    plan.add({ key: k('roc'), label: 'Tier 1: return of capital', format: MONEY, cell: (p) => F(p === 0 ? `MIN(${at(k('t12'), p)},${at(k('c'), p)})` : `MIN(${at(k('t12'), p)},${prev(k('unreturned'), p)}+${at(k('c'), p)})`) })
    plan.add({ key: k('unreturned'), label: 'Capital not yet returned', format: MONEY, cell: (p) => F(p === 0 ? `${at(k('c'), p)}-${at(k('roc'), p)}` : `${prev(k('unreturned'), p)}+${at(k('c'), p)}-${at(k('roc'), p)}`) })
    plan.add({ key: k('pref'), label: `Tier 2: preferred return (${pctText(o.pref.rate)})`, format: MONEY, cell: (p) => F(`${at(k('t12'), p)}-${at(k('roc'), p)}`) })
    const invShare = (p: number) => [
      at(k('pref'), p),
      ...(hasCatchUp ? [`${at(k('cu'), p)}*(1-${CU})`] : []),
      `${at(k('s1'), p)}*(1-${CARRY})`,
      ...(tier2 ? [`${at(k('s2'), p)}*(1-${CARRY2})`] : []),
    ].join('+')
    const gpCarry = (p: number) => [
      ...(hasCatchUp ? [`${at(k('cu'), p)}*${CU}`] : []),
      `${at(k('s1'), p)}*${CARRY}`,
      ...(tier2 ? [`${at(k('s2'), p)}*${CARRY2}`] : []),
    ].join('+')
    if (hasCatchUp) {
      plan.add({
        key: k('cu'), label: `Tier 3: GP catch-up (${pctText(o.catchUp)} to the GP)`, format: MONEY,
        cell: (p) => {
          const profit = p === 0 ? at(k('pref'), p) : `${prev(k('profit'), p)}+${at(k('pref'), p)}`
          const carried = p === 0 ? '0' : prev(k('carried'), p)
          return F(`MIN(${at(k('d'), p)}-${at(k('t12'), p)},MAX(0,(${CARRY}*(${profit})-(1-${CARRY})*${carried})/(${CU}-${CARRY})))`)
        },
      })
    }
    const rem = (p: number) => `${at(k('d'), p)}-${at(k('t12'), p)}${hasCatchUp ? `-${at(k('cu'), p)}` : ''}`
    const splitText = (c: number) => `${Math.round((1 - c) * 1000) / 10}/${Math.round(c * 1000) / 10}`
    if (tier2) {
      plan.add({ key: k('h2b'), label: `Capital and ${pctText(o.secondTier!.hurdle)} IRR due (second hurdle), before distributions`, format: MONEY, cell: (p) => F(p === 0 ? at(k('c'), p) : `${prev(k('h2a'), p)}*(1+${N('Hurdle2')})^(${yf})+${at(k('c'), p)}`) })
      plan.add({
        key: k('s1'), label: `Tier 4: carried interest split (${splitText(o.carry)}) up to the second hurdle`, format: MONEY,
        cell: (p) => F(`MIN(${rem(p)},MAX(0,${at(k('h2b'), p)}-${at(k('t12'), p)}${hasCatchUp ? `-${at(k('cu'), p)}*(1-${CU})` : ''})/(1-${CARRY}))`),
      })
      plan.add({ key: k('s2'), label: `Tier 5: carried interest split above it (${splitText(o.secondTier!.carry)})`, format: MONEY, cell: (p) => F(`${rem(p)}-${at(k('s1'), p)}`) })
      plan.add({ key: k('h2a'), label: 'Second hurdle still due', format: MONEY, cell: (p) => F(`MAX(0,${at(k('h2b'), p)}-${at(k('roc'), p)}-(${invShare(p)}))`) })
    } else {
      plan.add({ key: k('s1'), label: `Tier 4: carried interest split (${splitText(o.carry)})`, format: MONEY, cell: (p) => F(rem(p)) })
    }
    plan.add({ key: k('profit'), label: 'Investors’ profit distributed, cumulative', format: MONEY, cell: (p) => F(p === 0 ? invShare(p) : `${prev(k('profit'), p)}+${invShare(p)}`) })
    plan.add({ key: k('carried'), label: 'GP carried interest, cumulative', format: MONEY, cell: (p) => F(p === 0 ? gpCarry(p) : `${prev(k('carried'), p)}+${gpCarry(p)}`) })
    plan.add({ key: k('check'), label: 'Check: tiers − distributions', format: MONEY, cell: (p) => masked(`${[at(k('roc'), p), at(k('pref'), p), ...(hasCatchUp ? [at(k('cu'), p)] : []), at(k('s1'), p), ...(tier2 ? [at(k('s2'), p)] : [])].join('+')}-${at(k('d'), p)}`) })
  }
  const units: Planned['units'] = []
  if (american) {
    deals.forEach((deal, i) => {
      unit(`deal${i}`, `Waterfall — ${deal.name.trim()} (American: deal by deal)`, `deal${i}.cIn`, `deal${i}.dIn`)
      units.push({ key: `deal${i}`, name: deal.name.trim() })
    })
  } else {
    unit('fund', `Waterfall — whole fund (${o.structure === 'american' ? 'one deal' : 'European'})`, 'fund.cIn', 'fund.dIn')
    units.push({ key: 'fund', name: 'Fund' })
  }
  const tierRow = (tier: typeof TIERS[number]) => (american ? `all.${tier}` : `fund.${tier}`)
  const tiers = TIERS.filter((t) => (t !== 'cu' || hasCatchUp) && (t !== 's2' || tier2))
  if (american) {
    plan.add({})
    plan.add({ label: 'All deals', heading: true })
    const tierLabel: Record<string, string> = { roc: 'Return of capital', pref: 'Preferred return', cu: 'GP catch-up', s1: 'Carried interest split', s2: 'Carried interest split above the second hurdle' }
    for (const tier of tiers) plan.add({ key: `all.${tier}`, label: tierLabel[tier], format: MONEY, cell: (p) => F(deals.map((_, i) => at(`deal${i}.${tier}`, p)).join('+')) })
  }

  // ================================================================ LP / GP
  const share = { lp: `(1-${G})`, gp: G }
  const tierLabels: Record<string, string> = {
    roc: 'Return of capital', pref: 'Preferred return', cu: 'Catch-up',
    s1: tier2 ? 'Carried interest split (to the second hurdle)' : 'Carried interest split', s2: 'Carried interest split (above the second hurdle)',
  }
  const investorPart = (tier: string, p: number) => {
    const t = at(tierRow(tier as typeof TIERS[number]), p)
    if (tier === 'cu') return `${t}*(1-${CU})`
    if (tier === 's1') return `${t}*(1-${CARRY})`
    if (tier === 's2') return `${t}*(1-${CARRY2})`
    return t
  }
  const carryPart = (tier: string, p: number) => {
    const t = at(tierRow(tier as typeof TIERS[number]), p)
    if (tier === 'cu') return `${t}*${CU}`
    if (tier === 's1') return `${t}*${CARRY}`
    if (tier === 's2') return `${t}*${CARRY2}`
    return null
  }
  for (const who of ['lp', 'gp'] as const) {
    plan.add({})
    plan.add({ label: who === 'lp' ? 'To the LPs' : 'To the GP (as investor, plus carried interest)', heading: true })
    for (const tier of tiers) {
      plan.add({
        key: `${who}.${tier}`, label: tierLabels[tier], format: MONEY,
        cell: (p) => {
          const inv = `${investorPart(tier, p)}*${share[who]}`
          const carry = who === 'gp' ? carryPart(tier, p) : null
          return F(carry ? `${carry}+${inv}` : inv)
        },
      })
    }
    const firstTier = plan.row(`${who}.${tiers[0]}`) + 1
    const lastTier = plan.row(`${who}.${tiers[tiers.length - 1]}`) + 1
    plan.add({ key: `${who}.total`, label: who === 'lp' ? 'Total to the LPs' : 'Total to the GP', total: true, format: MONEY, cell: (p) => F(`SUM(${plan.letter(p)}${firstTier}:${plan.letter(p)}${lastTier})`) })
  }
  nameRow('LP_Distributions', plan.row('lp.total'), 'Distributions to the LPs per period (waterfall)')
  nameRow('GP_Distributions', plan.row('gp.total'), 'Distributions to the GP per period (waterfall)')
  plan.add({})
  plan.add({ label: 'Carried interest and checks', heading: true })
  plan.add({ key: 'gp.carry', label: 'GP carried interest in the period', format: MONEY, cell: (p) => F(tiers.map((tier) => carryPart(tier, p)).filter(Boolean).join('+')) })
  plan.add({ key: 'check', label: 'Check: LP + GP − distributions (0 when the tiers add up)', format: MONEY, cell: (p) => masked(`${at('lp.total', p)}+${at('gp.total', p)}-${at('fund.dIn', p)}`) })
  nameRow('Check', plan.row('check'), 'Waterfall check: 0 when every period’s tiers add up to its distributions')

  plan.add({})
  plan.add({ label: 'Cumulative', heading: true })
  plan.add({ key: 'cum.lp', label: 'LP distributions, cumulative', format: MONEY, cell: (p) => F(`SUM(${plan.range('lp.total', 0, p, true)})`) })
  plan.add({ key: 'cum.gp', label: 'GP distributions, cumulative', format: MONEY, cell: (p) => F(`SUM(${plan.range('gp.total', 0, p, true)})`) })
  plan.add({ key: 'cum.carry', label: 'GP carried interest, cumulative', format: MONEY, cell: (p) => F(`SUM(${plan.range('gp.carry', 0, p, true)})`) })

  plan.add({})
  plan.add({ label: 'Cash flows by investor (dated at period ends)', heading: true })
  plan.add({ key: 'lp.contributions', label: 'LP contributions', format: MONEY, cell: (p) => F(`${at('fund.cIn', p)}*(1-${G})`) })
  plan.add({ key: 'gp.contributions', label: 'GP contributions', format: MONEY, cell: (p) => F(`${at('fund.cIn', p)}*${G}`) })
  plan.add({ key: 'lp.flow', label: 'LP cash flow (distributions − contributions)', format: MONEY, cell: (p) => F(`${at('lp.total', p)}-${at('lp.contributions', p)}`) })
  plan.add({ key: 'gp.flow', label: 'GP cash flow (distributions − contributions)', format: MONEY, cell: (p) => F(`${at('gp.total', p)}-${at('gp.contributions', p)}`) })

  // Dates: the timeline header's End row (period end dates).
  const tlSheetName = site.newTimeline ? sheetName : workbook.getSheetBySheetId(tl.timeline.sheetId)!.getName()
  const endRow = tl.timeline.anchor.row + HEADER_ROWS.findIndex((r) => r.key === 'End')
  const dates = absRow(tlSheetName, endRow, tl.columns[0], tl.columns[n - 1]).replace(`${quoteSheet(tlSheetName)}!`, site.newTimeline || tl.timeline.sheetId === site.sheet.id ? '' : `${quoteSheet(tlSheetName)}!`)
  const whole = (key: string) => plan.range(key, 0, n - 1)
  plan.add({})
  plan.add({ label: 'Returns', heading: true, note: 'IRR: XIRR over the period-end dates; n/a when there is no sign change. MOIC: distributions ÷ contributions.' })
  nameCell('LP_IRR', plan.add({ key: 'res.lpIrr', label: 'LP IRR', format: PCT, single: F(`IFERROR(XIRR(${whole('lp.flow')},${dates}),"n/a")`) }), 'LP IRR (waterfall)')
  nameCell('GP_IRR', plan.add({ key: 'res.gpIrr', label: 'GP IRR', format: PCT, single: F(`IFERROR(XIRR(${whole('gp.flow')},${dates}),"n/a")`) }), 'GP IRR (waterfall)')
  nameCell('LP_MOIC', plan.add({ key: 'res.lpMoic', label: 'LP multiple of invested capital (MOIC)', format: FMT.multiple, single: F(`IF(SUM(${whole('lp.contributions')})=0,"n/a",SUM(${whole('lp.total')})/SUM(${whole('lp.contributions')}))`) }), 'LP MOIC (waterfall)')
  nameCell('GP_MOIC', plan.add({ key: 'res.gpMoic', label: 'GP multiple of invested capital (MOIC, with carry)', format: FMT.multiple, single: F(`IF(SUM(${whole('gp.contributions')})=0,"n/a",SUM(${whole('gp.total')})/SUM(${whole('gp.contributions')}))`) }), 'GP MOIC (waterfall)')
  nameCell('GP_Carry', plan.add({ key: 'res.gpCarry', label: 'GP carried interest, all periods', format: MONEY, single: F(`SUM(${whole('gp.carry')})`) }), 'GP carried interest, all periods (waterfall)')
  plan.add({ key: 'res.distributions', label: 'Distributions, all periods', format: MONEY, single: F(`SUM(${whole('fund.dIn')})`) })

  const noteColumn = tl.columns[n - 1] + 2
  const cells = plan.cells(noteColumn)
  const put = (row: number, column: number, cell: ICellData) => {
    ;(cells[row] ??= {})[column] = cell
  }
  const structureText = american ? 'American (deal by deal)' : o.structure === 'american' ? 'one deal' : 'European (whole fund)'
  put(startRow, site.labelColumn, { v: `Distribution waterfall — ${structureText}`, t: 1, s: styled('title') })
  put(startRow + 1, site.labelColumn, { v: `Blue cells are inputs, black cells formulas. ${pctText(o.pref.rate)} preferred return, ${hasCatchUp ? `${pctText(o.catchUp)} catch-up, ` : 'no catch-up, '}${Math.round((1 - o.carry) * 100)}/${Math.round(o.carry * 100)} split${tier2 ? `, ${Math.round((1 - o.secondTier!.carry) * 100)}/${Math.round(o.secondTier!.carry * 100)} above ${pctText(o.secondTier!.hurdle)}` : ''}.`, t: 1, s: styled('note') })
  if (!site.newTimeline) {
    const headerRow = (key: string) => tl.timeline.anchor.row + HEADER_ROWS.findIndex((r) => r.key === key)
    const lines: Array<[string, number, string | undefined]> = [['Period ending', headerRow('End'), FMT.date], ['Fiscal year', headerRow('FY'), '"FY"0']]
    lines.forEach(([text, row, format], j) => {
      put(startRow + 3 + j, site.labelColumn, { v: text, t: 1, s: styled('header') })
      tl.columns.forEach((column) => put(startRow + 3 + j, column, { f: `=${quoteSheet(tlSheetName)}!${columnLabel(column)}$${row + 1}`, s: { ...styled('link', format, true), ht: 3 } }))
    })
  }
  const range = (key: string) => `${quoteSheet(sheetName)}!${columnLabel(tl.columns[0])}${plan.row(key) + 1}:${columnLabel(tl.columns[n - 1])}${plan.row(key) + 1}`
  const tests = [{ name: `Waterfall tiers add up to the distributions (${sheetName})`, range: range('check'), message: 'Some period’s LP and GP amounts differ from its distributions.' }]
  return { site, plan, cells, names, nameMap, tests, units, scenarioInputs, noteColumn }
}

/** The block's size and place for the dialog (throws the problem when it cannot be built). */
export function previewWaterfall(api: FUniver, o: WaterfallOptions): WaterfallPreview {
  const planned = planWaterfall(api, o, 'preview')
  const workbook = workbookOf(injectorOf(api), o.unitId)
  const rows = Object.keys(planned.cells).map(Number)
  return {
    sheetName: planned.site.sheet.name,
    isNewSheet: planned.site.sheet.isNew,
    firstRow: Math.min(...rows),
    lastRow: Math.max(...rows),
    firstColumn: planned.site.labelColumn,
    lastColumn: planned.noteColumn,
    periods: planned.site.timeline.periods.length,
    overwrites: planned.site.sheet.isNew ? 0 : overwrites(workbook, planned.site.sheet.id, planned.cells),
  }
}

let runs = 0

/** Builds the waterfall as one undo step and returns where everything is. Throws (changing nothing) on bad options. */
export async function buildWaterfall(api: FUniver, o: WaterfallOptions, deps: BlockDependencies = {}): Promise<Waterfall> {
  const runId = `${++runs}-${Math.random().toString(36).slice(2, 8)}`
  const planned = planWaterfall(api, o, runId)
  const { site, plan } = planned
  const injector = injectorOf(api)
  const workbook = workbookOf(injector, o.unitId)
  const unitId = workbook.getUnitId()
  if (!site.sheet.isNew) {
    const n = overwrites(workbook, site.sheet.id, planned.cells)
    if (n) throw new Error(`The block would write over ${n} cell${n === 1 ? '' : 's'} with something in ${n === 1 ? 'it' : 'them'}: choose another place or a new sheet.`)
  }
  const tl = site.timeline
  const widths: Record<number, number> = { [site.labelColumn]: 380 }
  for (const c of tl.columns) widths[c] = 92
  const tests = await writeBlock(api, {
    unitId,
    label: WATERFALL_LABEL,
    group: 'waterfall',
    site,
    cells: planned.cells,
    sheetShape: { rowCount: Math.max(200, plan.endRow + 40), columnCount: Math.max(26, planned.noteColumn + 6), widths, freeze: { rows: site.newTimeline ? site.newTimeline.anchor.row + HEADER_ROWS.length : site.startRow + 5, columns: site.labelColumn + 1 } },
    names: planned.names,
    tests: planned.tests,
  }, deps)
  const resolved = getTimeline(unitId, tl.timeline.name) ?? tl
  const rows = plan.rows
  const sheetName = site.sheet.name
  return {
    unitId,
    sheet: { id: site.sheet.id, name: sheetName },
    timeline: { name: resolved.timeline.name, columns: resolved.columns },
    startRow: site.startRow,
    endRow: plan.endRow,
    labelColumn: site.labelColumn,
    rows,
    units: planned.units,
    results: { lpIrr: rows['res.lpIrr'], gpIrr: rows['res.gpIrr'], lpMoic: rows['res.lpMoic'], gpMoic: rows['res.gpMoic'], gpCarry: rows['res.gpCarry'], distributions: rows['res.distributions'] },
    names: planned.nameMap,
    scenarioInputs: planned.scenarioInputs,
    tests,
    a1: (key, period) => {
      const row = rows[key]
      if (row === undefined) throw new Error(`The waterfall has no line ${key}.`)
      return `${quoteSheet(sheetName)}!${columnLabel(resolved.columns[period])}${row + 1}`
    },
  }
}
