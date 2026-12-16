/**
 * Cap table and dilution (Finance › Build Model › Schedules › Cap Table…): founders' common
 * shares and an option pool, priced rounds (pre-money, investment, option-pool top-up before or
 * after the money) and SAFEs / convertible notes (cap and discount) converting at a round; shares
 * and fully diluted ownership after each round; and a waterfall at exit for 1x non-participating
 * preferred against common. Columns are the rounds (events), not timeline periods; each round has
 * a date. ONE undo step ("Build cap table").
 *
 * Per round (README "Cap table"), with E = fully diluted shares before it and pool P:
 * - pool top-up before the money (target t of post-money, k = (pre + investment) ÷ pre):
 *   X = (t·k·E − P) ÷ (1 − t·k), at least 0 — the target is of the post-money shares before
 *   SAFEs and notes convert (they dilute the pool like everyone else);
 * - price = pre-money ÷ (E + X); new shares = investment ÷ price;
 * - a SAFE or note converts at min(price × (1 − discount), cap ÷ E) (cap 0 = none); a note's
 *   amount accrues simple interest from its issue date to the round's date;
 * - pool top-up after the money: X' = (t·(E + new + converted) − P) ÷ (1 − t), at least 0.
 *
 * Exit waterfall, 1x non-participating: each series (a round's investors plus the SAFEs and notes
 * converting into it) takes the larger of its preference (cash invested) and converting to common.
 * The price per common share is the smallest, over every set S of converting series, of
 * (exit − preferences of the others) ÷ (common + shares of S), and at least 0 — the equilibrium
 * where exactly the series whose preference per share is below it convert. Below the total
 * preference, the preferences share the exit pro rata (pari passu) and common gets nothing.
 *
 * Linked into a three-statement model (optional): the Assumptions "Share issuance" row in the
 * forecast periods takes the rounds' investments (by round date) and the SAFE/note cash (by issue
 * date).
 *
 * No UI imports: runs headless (tests/finance/schedules.test.ts).
 */
import type { FUniver, ICellData } from '@univerjs/presets'
import { columnLabel } from '../../audit/formula/parse'
import {
  absCell, absRow, type BlockDependencies, type BlockPlacement, type BlockSite, finite, freePrefix, freeSheetName, injectorOf, quoteSheet, RowPlan, type Spec, styled,
  uniqueSlugs, workbookOf,
} from '../blocks/common'
import { FMT } from '../templates/builder'
import { getTimeline, type ResolvedTimeline } from '../timeline/api'
import { dayOf, serialOf } from '../timeline/periods'
import { type Cells, forecastColumns, type ModelTarget, modelRow, previewOf, rewriteRow, type Schedule, type SchedulePlanned, type SchedulePreview, writeSchedule } from './common'

export const CAP_TABLE_LABEL = 'Build cap table'
export const MAX_ROUNDS = 5

export interface CapRound {
  name: string
  /** ISO date. */
  date: string
  preMoney: number
  investment: number
  /** Option pool as a share of the post-money fully diluted shares after the round; 0 = no top-up. */
  poolTarget: number
  poolTiming: 'pre' | 'post'
}

export interface CapNote {
  name: string
  kind: 'safe' | 'note'
  amount: number
  /** Valuation cap (0 = none). */
  cap: number
  discount: number
  /** Notes: simple interest a year. */
  interestRate: number
  /** ISO date the cash came in. */
  issueDate: string
  /** Index of the round it converts in. */
  round: number
}

export interface CapTableOptions {
  unitId?: string
  placement: BlockPlacement
  founders: Array<{ name: string; shares: number }>
  /** Option pool shares at founding. */
  pool: number
  rounds: CapRound[]
  notes: CapNote[]
  exitValue: number
  link?: ModelTarget | null
}

export function defaultCapTableOptions(today = new Date()): CapTableOptions {
  const y = today.getFullYear()
  return {
    placement: { kind: 'new-sheet' },
    founders: [{ name: 'Founder A', shares: 6_000_000 }, { name: 'Founder B', shares: 4_000_000 }],
    pool: 0,
    rounds: [
      { name: 'Seed', date: `${y}-06-30`, preMoney: 12_000_000, investment: 3_000_000, poolTarget: 0.1, poolTiming: 'pre' },
      { name: 'Series A', date: `${y + 1}-12-31`, preMoney: 40_000_000, investment: 10_000_000, poolTarget: 0, poolTiming: 'pre' },
    ],
    notes: [{ name: 'SAFE', kind: 'safe', amount: 500_000, cap: 8_000_000, discount: 0.2, interestRate: 0, issueDate: `${y}-01-15`, round: 0 }],
    exitValue: 100_000_000,
  }
}

export function capTableProblem(o: CapTableOptions): string | null {
  if (!o.founders.length) return 'Add at least one founder (common shareholder).'
  if (o.founders.length > 10) return 'At most 10 founders.'
  for (const f of o.founders) {
    if (!f.name.trim()) return 'Give every founder a name.'
    if (!finite(f.shares) || f.shares <= 0) return `${f.name}: shares are more than 0.`
  }
  if (!finite(o.pool) || o.pool < 0) return 'The option pool is 0 shares or more.'
  if (!o.rounds.length) return 'Add at least one round.'
  if (o.rounds.length > MAX_ROUNDS) return `At most ${MAX_ROUNDS} rounds.`
  for (const r of o.rounds) {
    const name = r.name.trim() || 'A round'
    if (!r.name.trim()) return 'Give every round a name.'
    if (dayOf(r.date) === null) return `${name}: enter the round’s date.`
    if (!finite(r.preMoney) || r.preMoney <= 0) return `${name}: the pre-money valuation is more than 0.`
    if (!finite(r.investment) || r.investment < 0) return `${name}: the investment is 0 or more.`
    if (!finite(r.poolTarget) || r.poolTarget < 0 || r.poolTarget >= 0.5) return `${name}: the option pool target is 0% to under 50%.`
  }
  if (o.notes.length > 8) return 'At most 8 SAFEs and notes.'
  for (const nt of o.notes) {
    const name = nt.name.trim() || 'A SAFE or note'
    if (!nt.name.trim()) return 'Give every SAFE and note a name.'
    if (!finite(nt.amount) || nt.amount <= 0) return `${name}: the amount is more than 0.`
    if (!finite(nt.cap) || nt.cap < 0) return `${name}: the valuation cap is 0 (none) or more.`
    if (!finite(nt.discount) || nt.discount < 0 || nt.discount >= 1) return `${name}: the discount is 0% to under 100%.`
    if (!finite(nt.interestRate) || nt.interestRate < 0 || nt.interestRate > 1) return `${name}: the interest rate is 0% to 100%.`
    if (dayOf(nt.issueDate) === null) return `${name}: enter its issue date.`
    if (!Number.isInteger(nt.round) || !o.rounds[nt.round]) return `${name}: choose the round it converts in.`
  }
  if (!finite(o.exitValue) || o.exitValue < 0) return 'The exit value is 0 or more.'
  return null
}

const SHARES = '#,##0'
const MONEY = '#,##0_);(#,##0)'
const PRICE = '#,##0.0000'
const PCT = '0.00%'

function planCapTable(api: FUniver, o: CapTableOptions, runId: string): SchedulePlanned {
  const problem = capTableProblem(o)
  if (problem) throw new Error(problem)
  const injector = injectorOf(api)
  const workbook = workbookOf(injector, o.unitId)
  const unitId = workbook.getUnitId()
  let sheet: BlockSite['sheet']
  const placement = o.placement
  if (placement.kind === 'new-sheet') sheet = { id: `cap-table-${runId}`, name: freeSheetName(workbook, placement.name?.trim() || 'Cap Table'), isNew: true }
  else {
    const found = workbook.getSheetBySheetId(placement.sheetId)
    if (!found) throw new Error('That sheet no longer exists.')
    if (!Number.isInteger(placement.row) || placement.row < 0) throw new Error('Choose the row the block starts at.')
    sheet = { id: found.getSheetId(), name: found.getName(), isNew: false }
  }
  const startRow = placement.kind === 'at' ? placement.row : 0
  const labelColumn = placement.kind === 'at' ? placement.column ?? 0 : 0
  const R = o.rounds.length
  const stages = R + 1
  const columns = Array.from({ length: stages }, (_, s) => labelColumn + 1 + s)
  // The site of a block without a timeline: writeBlock and writeSchedule read only the sheet and rows.
  const site = { timeline: null as unknown as ResolvedTimeline, newTimeline: null, sheet, labelColumn, startRow } as BlockSite
  const roundSlugs = uniqueSlugs(o.rounds.map((r) => r.name), 'Round')
  const noteSlugs = uniqueSlugs(o.notes.map((nt) => nt.name), 'Note')
  const keys = ['Exit', 'PPS', 'Check', 'Check_Ownership', 'Shares', 'Price', 'Dates', 'Investments', ...noteSlugs.flatMap((s) => ['Amount', 'Cap', 'Discount', 'Rate', 'Issued'].map((k) => `${s}_${k}`))]
  const prefix = freePrefix(injector, unitId, 'Cap', (pre) => keys.map((k) => `${pre}_${k}`))
  const N = (key: string) => `${prefix}_${key}`
  const sheetName = sheet.name
  const plan = new RowPlan(startRow + 4, labelColumn, columns)
  const names: SchedulePlanned['names'] = []
  const nameMap: Record<string, string> = {}
  const nameCell = (key: string, row: number, comment: string) => {
    names.push({ name: N(key), ref: absCell(sheetName, row, columns[0]), comment })
    nameMap[key] = N(key)
  }
  const nameRow = (key: string, row: number, comment: string) => {
    names.push({ name: N(key), ref: absRow(sheetName, row, columns[0], columns[stages - 1]), comment })
    nameMap[key] = N(key)
  }
  const F = (f: string): Spec => ({ f })
  const at = (key: string, s: number) => plan.at(key, s)
  const round = (s: number) => s - 1 // stage s ≥ 1 is round s − 1
  const date = (iso: string) => serialOf(dayOf(iso)!)
  const inRounds = (spec: (s: number) => Spec | null) => (s: number) => (s === 0 ? null : spec(s))

  // ================================================================ rounds
  plan.add({ label: 'Rounds', heading: true, note: 'Blue cells are inputs: change them and everything below follows.' })
  nameRow('Dates', plan.add({ key: 'r.date', label: 'Date', format: FMT.date, cell: inRounds((s) => ({ input: date(o.rounds[round(s)].date) })) }), 'Round dates (cap table)')
  plan.add({ key: 'r.pre', label: 'Pre-money valuation', format: MONEY, cell: inRounds((s) => ({ input: o.rounds[round(s)].preMoney })) })
  nameRow('Investments', plan.add({ key: 'r.investment', label: 'Investment', format: MONEY, cell: inRounds((s) => ({ input: o.rounds[round(s)].investment })) }), 'New money per round (cap table)')
  plan.add({ key: 'r.target', label: 'Option pool target (% of post-money fully diluted; 0 = no top-up)', format: PCT, cell: inRounds((s) => ({ input: o.rounds[round(s)].poolTarget })) })
  plan.add({ key: 'r.timing', label: 'Pool top-up before the money (1) or after (0)', format: '0', cell: inRounds((s) => ({ input: o.rounds[round(s)].poolTiming === 'pre' ? 1 : 0 })) })

  // ================================================================ SAFEs and notes
  if (o.notes.length) {
    plan.add({})
    plan.add({ label: 'SAFEs and convertible notes', heading: true, note: 'Each converts at the lower of the round price less its discount and its cap ÷ the fully diluted shares before the round.' })
    o.notes.forEach((nt, j) => {
      const s = noteSlugs[j]
      plan.add({ label: `${nt.name.trim()} (${nt.kind === 'safe' ? 'SAFE' : 'note'}, converts at ${o.rounds[nt.round].name.trim()})`, bold: true })
      nameCell(`${s}_Amount`, plan.add({ key: `n${j}.amount`, label: 'Amount invested', format: MONEY, single: { input: nt.amount } }), `${nt.name.trim()}: amount invested`)
      nameCell(`${s}_Cap`, plan.add({ key: `n${j}.cap`, label: 'Valuation cap (0 = none)', format: MONEY, single: { input: nt.cap } }), `${nt.name.trim()}: valuation cap`)
      nameCell(`${s}_Discount`, plan.add({ key: `n${j}.discount`, label: 'Discount to the round price', format: PCT, single: { input: nt.discount } }), `${nt.name.trim()}: discount`)
      nameCell(`${s}_Rate`, plan.add({ key: `n${j}.rate`, label: 'Interest a year (simple; 0 for a SAFE)', format: PCT, single: { input: nt.kind === 'note' ? nt.interestRate : 0 } }), `${nt.name.trim()}: interest rate`)
      nameCell(`${s}_Issued`, plan.add({ key: `n${j}.issued`, label: 'Issued on', format: FMT.date, single: { input: date(nt.issueDate) } }), `${nt.name.trim()}: issue date`)
    })
  }

  // ================================================================ pricing
  plan.add({})
  plan.add({ label: 'Pricing and conversion', heading: true })
  const target = (s: number) => at('r.target', s)
  const k = (s: number) => `(${at('r.pre', s)}+${at('r.investment', s)})/${at('r.pre', s)}`
  plan.add({ key: 'p.before', label: 'Fully diluted shares before the round', format: SHARES, cell: inRounds((s) => F(at('sh.total', s - 1))) })
  plan.add({ key: 'p.topPre', label: 'Option pool top-up before the money', format: SHARES, cell: inRounds((s) => F(`IF(AND(${at('r.timing', s)}=1,${target(s)}>0),MAX(0,(${target(s)}*${k(s)}*${at('p.before', s)}-${at('sh.pool', s - 1)})/(1-${target(s)}*${k(s)})),0)`)) })
  nameRow('Price', plan.add({ key: 'p.price', label: 'Price per share', format: PRICE, cell: inRounds((s) => F(`${at('r.pre', s)}/(${at('p.before', s)}+${at('p.topPre', s)})`)) }), 'Price per share of each round (cap table)')
  plan.add({ key: 'p.new', label: 'New shares for the round’s investors', format: SHARES, cell: inRounds((s) => F(`${at('r.investment', s)}/${at('p.price', s)}`)) })
  o.notes.forEach((nt, j) => {
    const s0 = nt.round + 1
    const ns = noteSlugs[j]
    const only = (spec: (s: number) => Spec) => (s: number) => (s === s0 ? spec(s) : null)
    plan.add({ key: `n${j}.convAmount`, label: `${nt.name.trim()}: amount converting (with interest)`, format: MONEY, cell: only((s) => F(`${N(`${ns}_Amount`)}*(1+${N(`${ns}_Rate`)}*MAX(0,${at('r.date', s)}-${N(`${ns}_Issued`)})/365)`)) })
    plan.add({ key: `n${j}.convPrice`, label: `${nt.name.trim()}: conversion price`, format: PRICE, cell: only((s) => F(`IF(${N(`${ns}_Cap`)}>0,MIN(${at('p.price', s)}*(1-${N(`${ns}_Discount`)}),${N(`${ns}_Cap`)}/${at('p.before', s)}),${at('p.price', s)}*(1-${N(`${ns}_Discount`)}))`)) })
    plan.add({ key: `n${j}.convShares`, label: `${nt.name.trim()}: shares on conversion`, format: SHARES, cell: only((s) => F(`${at(`n${j}.convAmount`, s)}/${at(`n${j}.convPrice`, s)}`)) })
  })
  const converting = (s: number) => o.notes.map((nt, j) => (nt.round + 1 === s ? at(`n${j}.convShares`, s) : null)).filter(Boolean) as string[]
  plan.add({
    key: 'p.topPost', label: 'Option pool top-up after the money', format: SHARES,
    cell: inRounds((s) => F(`IF(AND(${at('r.timing', s)}=0,${target(s)}>0),MAX(0,(${target(s)}*(${[at('p.before', s), at('p.new', s), ...converting(s)].join('+')})-${at('sh.pool', s - 1)})/(1-${target(s)})),0)`)),
  })
  plan.add({ key: 'p.post', label: 'Post-money valuation (price × fully diluted shares after)', format: MONEY, cell: inRounds((s) => F(`${at('p.price', s)}*${at('sh.total', s)}`)) })

  // ================================================================ shares
  plan.add({})
  plan.add({ label: 'Shares (fully diluted)', heading: true })
  const holders: Array<{ key: string; name: string }> = []
  o.founders.forEach((f, i) => {
    plan.add({ key: `sh.f${i}`, label: `${f.name.trim()} (common)`, format: SHARES, cell: (s) => (s === 0 ? { input: f.shares } : F(at(`sh.f${i}`, s - 1))) })
    holders.push({ key: `sh.f${i}`, name: f.name.trim() })
  })
  plan.add({ key: 'sh.pool', label: 'Option pool', format: SHARES, cell: (s) => (s === 0 ? { input: o.pool } : F(`${at('sh.pool', s - 1)}+${at('p.topPre', s)}+${at('p.topPost', s)}`)) })
  holders.push({ key: 'sh.pool', name: 'Option pool' })
  o.rounds.forEach((r, i) => {
    const s0 = i + 1
    plan.add({ key: `sh.r${i}`, label: `${r.name.trim()} investors (preferred)`, format: SHARES, cell: (s) => F(s < s0 ? '0' : s === s0 ? at('p.new', s) : at(`sh.r${i}`, s - 1)) })
    holders.push({ key: `sh.r${i}`, name: `${r.name.trim()} investors` })
  })
  o.notes.forEach((nt, j) => {
    const s0 = nt.round + 1
    plan.add({ key: `sh.n${j}`, label: `${nt.name.trim()} holders (${o.rounds[nt.round].name.trim()} preferred)`, format: SHARES, cell: (s) => F(s < s0 ? '0' : s === s0 ? at(`n${j}.convShares`, s) : at(`sh.n${j}`, s - 1)) })
    holders.push({ key: `sh.n${j}`, name: `${nt.name.trim()} holders` })
  })
  const first = plan.row(holders[0].key) + 1
  const last = plan.row(holders[holders.length - 1].key) + 1
  nameRow('Shares', plan.add({ key: 'sh.total', label: 'Fully diluted shares', total: true, format: SHARES, cell: (s) => F(`SUM(${plan.letter(s)}${first}:${plan.letter(s)}${last})`) }), 'Fully diluted shares after each round (cap table)')

  plan.add({})
  plan.add({ label: 'Ownership (fully diluted)', heading: true })
  for (const h of holders) plan.add({ key: `own.${h.key}`, label: h.name, format: PCT, cell: (s) => F(`${at(h.key, s)}/${at('sh.total', s)}`) })
  const oFirst = plan.row(`own.${holders[0].key}`) + 1
  const oLast = plan.row(`own.${holders[holders.length - 1].key}`) + 1
  plan.add({ key: 'own.total', label: 'Total', total: true, format: PCT, cell: (s) => F(`SUM(${plan.letter(s)}${oFirst}:${plan.letter(s)}${oLast})`) })
  nameRow('Check_Ownership', plan.add({ key: 'own.check', label: 'Check: ownership adds up to 100%', format: '0.000000', cell: (s) => F(`IF(ABS(${at('own.total', s)}-1)<0.000000001,0,${at('own.total', s)}-1)`) }), 'Cap table check: ownership adds up to 100% after every round')

  // ================================================================ exit waterfall
  const end = stages - 1
  plan.add({})
  plan.add({ label: 'Exit waterfall (1x non-participating preferred, pari passu)', heading: true, note: 'Shares after the last round. Each series takes the larger of its preference and converting to common.' })
  nameCell('Exit', plan.add({ key: 'x.exit', label: 'Exit equity value', format: MONEY, single: { input: o.exitValue } }), 'Equity value at exit (cap table)')
  const lastCol = (key: string) => `$${columnLabel(columns[end])}$${plan.row(key) + 1}`
  o.rounds.forEach((r, i) => {
    const notesIn = o.notes.map((nt, j) => (nt.round === i ? j : -1)).filter((j) => j >= 0)
    plan.add({ key: `x.s${i}`, label: `${r.name.trim()} series: shares (investors and converted SAFEs/notes)`, format: SHARES, single: F([lastCol(`sh.r${i}`), ...notesIn.map((j) => lastCol(`sh.n${j}`))].join('+')) })
    plan.add({ key: `x.p${i}`, label: `${r.name.trim()} series: liquidation preference (1x cash invested)`, format: MONEY, single: F([`$${columnLabel(columns[i + 1])}$${plan.row('r.investment') + 1}`, ...notesIn.map((j) => N(`${noteSlugs[j]}_Amount`))].join('+')) })
    plan.add({ key: `x.o${i}`, label: `${r.name.trim()} series: preference per share`, format: PRICE, single: F(`IF(${plan.single(`x.s${i}`)}=0,0,${plan.single(`x.p${i}`)}/${plan.single(`x.s${i}`)})`) })
  })
  const commonKeys = [...o.founders.map((_, i) => `sh.f${i}`), 'sh.pool']
  plan.add({ key: 'x.common', label: 'Common shares (founders and the option pool, as if exercised)', format: SHARES, single: F(commonKeys.map(lastCol).join('+')) })
  const EXIT = N('Exit')
  const S_ = (i: number) => plan.single(`x.s${i}`)
  const P_ = (i: number) => plan.single(`x.p${i}`)
  const terms: string[] = []
  for (let mask = 0; mask < 1 << R; mask++) {
    const conv = o.rounds.map((_, i) => i).filter((i) => mask & (1 << i))
    const rest = o.rounds.map((_, i) => i).filter((i) => !(mask & (1 << i)))
    terms.push(`(${EXIT}${rest.map((i) => `-${P_(i)}`).join('')})/(${plan.single('x.common')}${conv.map((i) => `+${S_(i)}`).join('')})`)
  }
  nameCell('PPS', plan.add({ key: 'x.pps', label: 'Value per common share', format: PRICE, single: F(`MAX(0,MIN(${terms.join(',')}))`) }), 'Value per common share at exit (cap table)')
  const PPS = N('PPS')
  const totalPref = o.rounds.map((_, i) => P_(i)).join('+')
  o.rounds.forEach((r, i) => {
    plan.add({ key: `x.pay${i}`, label: `${r.name.trim()} series receives`, format: MONEY, single: F(`IF(${PPS}>0,IF(${plan.single(`x.o${i}`)}<=${PPS},${S_(i)}*${PPS},${P_(i)}),IF((${totalPref})=0,0,${P_(i)}*MIN(1,${EXIT}/(${totalPref}))))`) })
    plan.add({ key: `x.conv${i}`, label: `${r.name.trim()} series converts (1) or takes its preference (0)`, format: '0', single: F(`IF(AND(${PPS}>0,${plan.single(`x.o${i}`)}<=${PPS}),1,0)`) })
  })
  o.founders.forEach((f, i) => plan.add({ key: `x.f${i}`, label: `${f.name.trim()} receives`, format: MONEY, single: F(`${lastCol(`sh.f${i}`)}*${PPS}`) }))
  plan.add({ key: 'x.pool', label: 'Option pool receives', format: MONEY, single: F(`${lastCol('sh.pool')}*${PPS}`) })
  const payKeys = [...o.rounds.map((_, i) => `x.pay${i}`), ...o.founders.map((_, i) => `x.f${i}`), 'x.pool']
  nameCell('Check', plan.add({ key: 'x.check', label: 'Check: payouts − exit value (0 when it adds up)', format: MONEY, single: F(`IF(ABS(${payKeys.map((key) => plan.single(key)).join('+')}-${EXIT})<0.0001,0,${payKeys.map((key) => plan.single(key)).join('+')}-${EXIT})`) }), 'Cap table check: exit payouts add up to the exit value')

  // ================================================================ link
  let more: SchedulePlanned['more']
  if (o.link?.sheets.assumptions) {
    const issuance = modelRow(api, unitId, o.link, 'assumptions', (l) => l.startsWith('Share issuance'))
    if (issuance === null) throw new Error('The model’s Assumptions sheet has no Share issuance row to link.')
    const tl = getTimeline(unitId, o.link.timelineName)
    const T = `"${tl?.timeline.name ?? o.link.timelineName}"`
    const PS = `PERIOD.START(${T})`
    const PE = `PERIOD.END(${T})`
    const notesCash = o.notes.map((_, j) => `IF(AND(${N(`${noteSlugs[j]}_Issued`)}>=${PS},${N(`${noteSlugs[j]}_Issued`)}<=${PE}),${N(`${noteSlugs[j]}_Amount`)},0)`)
    more = [rewriteRow(api, unitId, o.link, 'assumptions', issuance, forecastColumns(o.link, unitId), () => [`SUMPRODUCT((${N('Dates')}>=${PS})*(${N('Dates')}<=${PE})*${N('Investments')})`, ...notesCash].join('+'), MONEY)]
  } else if (o.link) throw new Error('The model has no Assumptions sheet to link the share issuance into.')

  const noteColumn = columns[stages - 1] + 2
  const cells: Cells = plan.cells(noteColumn)
  const put = (row: number, column: number, cell: ICellData) => {
    ;(cells[row] ??= {})[column] = cell
  }
  put(startRow, labelColumn, { v: 'Cap table and dilution', t: 1, s: styled('title') })
  put(startRow + 1, labelColumn, { v: `Blue cells are inputs. Columns are the rounds; the exit waterfall uses the shares after the last one.${o.link ? ` Feeds ${o.link.title}: share issuance in the forecast periods.` : ''}`, t: 1, s: styled('note') })
  put(startRow + 3, labelColumn, { v: 'Stage', t: 1, s: styled('header') })
  columns.forEach((c, s) => put(startRow + 3, c, { v: s === 0 ? 'Founding' : o.rounds[s - 1].name.trim(), t: 1, s: { ...styled('header'), ht: 3 } }))
  const range = (key: string, from = 0) => `${quoteSheet(sheetName)}!${columnLabel(columns[from])}${plan.row(key) + 1}:${columnLabel(columns[stages - 1])}${plan.row(key) + 1}`
  return {
    site, plan, cells, names, nameMap, noteColumn, more, columns, labelWidth: 420,
    tests: [
      { name: `Cap table ownership adds up to 100% (${sheetName})`, range: range('own.check'), message: 'Ownership after some round does not add up to 100%.' },
      { name: `Cap table exit payouts add up (${sheetName})`, range: `${quoteSheet(sheetName)}!${columnLabel(columns[0])}${plan.row('x.check') + 1}`, message: 'The exit payouts differ from the exit value.' },
    ],
  }
}

export const previewCapTable = (api: FUniver, o: CapTableOptions): SchedulePreview => previewOf(api, o.unitId, planCapTable(api, o, 'preview'))

let runs = 0

export async function buildCapTable(api: FUniver, o: CapTableOptions, deps: BlockDependencies = {}): Promise<Schedule> {
  return writeSchedule(api, o.unitId, planCapTable(api, o, `${++runs}-${Math.random().toString(36).slice(2, 8)}`), CAP_TABLE_LABEL, 'cap-table', deps)
}
