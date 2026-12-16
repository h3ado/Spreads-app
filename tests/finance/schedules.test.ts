import type { Injector, IWorkbookData, Workbook } from '@univerjs/presets'
import { ICommandService, IUniverInstanceService, UniverInstanceType } from '@univerjs/presets'
import { afterEach, describe, expect, it } from 'vitest'
import { ChecksRunner } from '../../src/checks/runner'
import { ChecksStore } from '../../src/checks/store'
import { runIntegrity } from '../../src/finance/integrity/engine'
import { readIntegrityView } from '../../src/finance/integrity/view'
import { findModelTargets, type Schedule } from '../../src/finance/schedules/common'
import { buildThreeStatement, defaultOptions } from '../../src/finance/templates/three-statement'
import { buildDepreciation, type DepreciationOptions, depreciationProblem } from '../../src/finance/schedules/depreciation'
import { buildLease, defaultLeaseOptions, leaseProblem, type LeaseOptions } from '../../src/finance/schedules/leases'
import { buildDeferredRevenue, type DeferredRevenueOptions, deferredRevenueProblem } from '../../src/finance/schedules/deferred-revenue'
import { buildCapTable, type CapTableOptions, capTableProblem, defaultCapTableOptions } from '../../src/finance/schedules/cap-table'
import { setTimelineService } from '../../src/finance/timeline/api'
import { setTimelines } from '../../src/finance/timeline/functions'
import { TimelineService } from '../../src/finance/timeline/service'
import { createHeadlessEngine, type HeadlessEngine } from '../parity/engine'

const BOOK = { id: 'book', sheetOrder: ['s1'], sheets: { s1: { id: 's1', name: 'Sheet1', rowCount: 2100, columnCount: 60 } } } as Partial<IWorkbookData>

export interface Ctx { engine: HeadlessEngine; injector: Injector; service: TimelineService; checks: ChecksStore; runner: ChecksRunner; settle(): Promise<void> }
let ctx: Ctx | null = null
afterEach(() => {
  ctx?.runner.dispose()
  ctx?.checks.dispose()
  ctx?.service.dispose()
  ctx?.engine.dispose()
  ctx = null
  setTimelineService(null)
  setTimelines({})
})

export function setup(book: Partial<IWorkbookData> = BOOK): Ctx {
  const engine = createHeadlessEngine({ workbook: structuredClone(book) })
  const injector = (engine.univerAPI as unknown as { _injector: Injector })._injector
  injector.get(IUniverInstanceService).focusUnit('book')
  const service = new TimelineService(injector)
  setTimelineService(service)
  service.store.subscribe(() => setTimelines(service.all()))
  const checks = new ChecksStore(injector)
  const runner = new ChecksRunner(engine.univerAPI, checks, { delay: 5 })
  const settle = async () => {
    setTimelines(service.all())
    engine.univerAPI.getFormula().executeCalculation()
    await engine.univerAPI.getFormula().onCalculationResultApplied()
  }
  ctx = { engine, injector, service, checks, runner, settle }
  return ctx
}

const workbook = (c: Ctx) => c.injector.get(IUniverInstanceService).getUnit<Workbook>('book', UniverInstanceType.UNIVER_SHEET)!

function errorsIn(c: Ctx, sheetId: string): string[] {
  const out: string[] = []
  workbook(c).getSheetBySheetId(sheetId)!.getCellMatrix().forValue((row, column, cell) => {
    if (typeof cell?.v === 'string' && /^#[A-Z/0!?_]+/.test(cell.v)) out.push(`${row},${column}: ${cell.v} ${cell.f ?? ''}`)
    if (cell?.f && (cell.v === undefined || cell.v === null)) out.push(`${row},${column}: not calculated ${cell.f}`)
  })
  return out
}

function reader(c: Ctx, s: Schedule) {
  const columns = s.columns
  const value = (key: string, i: number): number => {
    const row = s.rows[key]
    if (row === undefined) throw new Error(`no row ${key}`)
    const cell = workbook(c).getSheetBySheetId(s.sheet.id)!.getCellRaw(row, columns[i])
    if (typeof cell?.v !== 'number') throw new Error(`${key}[${i}] = ${JSON.stringify(cell?.v)} (${cell?.f ?? ''})`)
    return cell.v
  }
  const all = (key: string) => columns.map((_, i) => Math.round(value(key, i) * 1e6) / 1e6)
  return { value, all }
}

const findings = (c: Ctx) => runIntegrity(readIntegrityView(c.injector, 'book')!).findings.map((f) => `${f.rule}@${f.sheetId}!${f.row},${f.column}: ${f.message}`)
const undo = (c: Ctx) => c.injector.get(ICommandService).executeCommand('univer.command.undo')

describe('depreciation schedule', () => {
  /** Five calendar years from 2025. */
  const options = (patch: Partial<DepreciationOptions> = {}): DepreciationOptions => ({
    unitId: 'book',
    timeline: { kind: 'new', firstPeriodStart: '2025-01-01', periodicity: 'year', count: 5, fiscalYearEndMonth: 12 },
    placement: { kind: 'new-sheet' },
    convention: 'full',
    assets: [
      { name: 'Line A', cost: 1000, inService: '2025-01-01', life: 5, salvage: 100, method: 'SL' },
      { name: 'Line B', cost: 1000, inService: '2025-07-01', life: 5, salvage: 100, method: 'DDB', convention: 'half' },
      { name: 'Line C', cost: 600, inService: '2026-04-01', life: 3, salvage: 0, method: 'SYD', convention: 'mid' },
      { name: 'Line D', cost: 1000, inService: '2023-01-01', life: 5, salvage: 100, method: 'DB', factor: 1.5 },
    ],
    ...patch,
  })

  it('checks the options', () => {
    expect(depreciationProblem(options())).toBeNull()
    expect(depreciationProblem(options({ assets: [] }))).toMatch(/at least one asset/)
    expect(depreciationProblem(options({ assets: [{ name: 'X', cost: 10, inService: '2025-01-01', life: 0, salvage: 0, method: 'SL' }] }))).toMatch(/useful life/)
    expect(depreciationProblem(options({ assets: [{ name: 'X', cost: 10, inService: '2025-01-01', life: 3, salvage: 10, method: 'SL' }] }))).toMatch(/salvage/)
  })

  it('SL / DDB half-year / SYD mid-period / DB on an older asset: hand-computed depreciation, NBV and roll-forward; integrity clean; one undo step', async () => {
    const c = setup()
    const s = await buildDepreciation(c.engine.univerAPI, options(), { checks: c.checks })
    await c.settle()
    expect(errorsIn(c, s.sheet.id)).toEqual([])
    const { all } = reader(c, s)
    // A: (1000 − 100) / 5 a year from January 2025.
    expect(all('a0.dep')).toEqual([180, 180, 180, 180, 180])
    expect(all('a0.nbv')).toEqual([820, 640, 460, 280, 100])
    // B: DDB years 400, 240, 144, 86.4, 29.6 (switch to SL capped at salvage); half a year in 2025.
    expect(all('a1.dep')).toEqual([200, 320, 192, 115.2, 58])
    expect(all('a1.nbv')).toEqual([800, 480, 288, 172.8, 114.8])
    // C: SYD 300, 200, 100 starting mid-2026.
    expect(all('a2.dep')).toEqual([0, 150, 250, 150, 50])
    expect(all('a2.add')).toEqual([0, 600, 0, 0, 0])
    // D: 1.5× declining balance (30% a year: 300, 210, 147, 102.9, then 72.03 to VDB's total 831.93); in service since 2023.
    expect(all('a3.dep')).toEqual([147, 102.9, 72.03, 0, 0])
    // Roll-forward.
    expect(all('rf.opening')[0]).toBe(490)
    expect(all('rf.additions')).toEqual([2000, 600, 0, 0, 0])
    expect(all('rf.depreciation')).toEqual([527, 752.9, 694.03, 445.2, 288])
    expect(all('rf.closing')[0]).toBe(1963)
    expect(all('rf.check')).toEqual([0, 0, 0, 0, 0])
    expect(s.names).toMatchObject({ Depreciation: 'Dep_Depreciation', Check: 'Dep_Check', 'LineA_Cost': 'Dep_LineA_Cost' })
    expect(findings(c)).toEqual([])
    // Live inputs: switch A to SYD.
    c.engine.univerAPI.getActiveWorkbook()!.getSheetBySheetId(s.sheet.id)!.getRange(s.rows['a0.method'], s.timeline!.columns[0]).setValue('SYD')
    await c.settle()
    expect(all('a0.dep')).toEqual([300, 240, 180, 120, 60])
    await undo(c)
    await undo(c)
    expect(workbook(c).getSheets().length).toBe(1)
  })
})

describe('lease schedule', () => {
  const options = (patch: Partial<LeaseOptions> = {}): LeaseOptions => ({
    unitId: 'book',
    timeline: { kind: 'new', firstPeriodStart: '2025-01-01', periodicity: 'year', count: 5, fiscalYearEndMonth: 12 },
    placement: { kind: 'new-sheet' },
    name: 'Office', standard: 'ifrs16', commencement: 1, term: 3, payment: 100, escalation: 0, timing: 'arrears', rate: 0.1, initialDirectCosts: 5, incentives: 3,
    ...patch,
  })
  const near = (xs: number[], ys: number[]) => xs.forEach((x, i) => expect(x).toBeCloseTo(ys[i], 5))
  const pv = 100 / 1.1 + 100 / 1.1 ** 2 + 100 / 1.1 ** 3 // 248.685199

  it('checks the options', () => {
    expect(leaseProblem(options())).toBeNull()
    expect(leaseProblem(options({ term: 6 }))).toMatch(/runs past the timeline/)
    expect(leaseProblem(options({ payment: 0 }))).toMatch(/payment/)
  })

  it('IFRS 16, payments in arrears: hand-computed liability, interest, current split and ROU amortisation; runs off to 0', async () => {
    const c = setup()
    const s = await buildLease(c.engine.univerAPI, options(), { checks: c.checks })
    await c.settle()
    expect(errorsIn(c, s.sheet.id)).toEqual([])
    const { all, value } = reader(c, s)
    expect(workbook(c).getSheetBySheetId(s.sheet.id)!.getCellRaw(s.rows.liability0, s.columns[0])?.v).toBeCloseTo(pv, 6)
    near(all('liab.interest'), [pv * 0.1, (pv * 1.1 - 100) * 0.1, ((pv * 1.1 - 100) * 1.1 - 100) * 0.1, 0, 0])
    near(all('liab.closing'), [pv * 1.1 - 100, 100 / 1.1, 0, 0, 0])
    near(all('liab.current'), [pv * 1.1 - 100 - 100 / 1.1, 100 / 1.1, 0, 0, 0])
    near(all('liab.nonCurrent'), [100 / 1.1, 0, 0, 0, 0])
    near(all('rou.amortisation'), [(pv + 2) / 3, (pv + 2) / 3, (pv + 2) / 3, 0, 0])
    near(all('rou.closing'), [(pv + 2) * 2 / 3, (pv + 2) / 3, 0, 0, 0])
    near(all('pl.total'), [pv * 0.1 + (pv + 2) / 3, (pv * 1.1 - 100) * 0.1 + (pv + 2) / 3, 100 / 11 + (pv + 2) / 3, 0, 0])
    expect(all('check')).toEqual([0, 0, 0, 0, 0])
    expect(value('liab.payment', 2)).toBe(100)
    expect(findings(c)).toEqual([])
  })

  it('ASC 842 operating: one straight-line cost, the ROU amortisation is the plug', async () => {
    const c = setup()
    const s = await buildLease(c.engine.univerAPI, options({ standard: 'asc842-operating' }), { checks: c.checks })
    await c.settle()
    const { all } = reader(c, s)
    const cost = (300 + 5 - 3) / 3
    near(all('pl.cost'), [cost, cost, cost, 0, 0])
    near(all('rou.amortisation'), [cost - pv * 0.1, cost - (pv * 1.1 - 100) * 0.1, cost - 100 / 11, 0, 0])
    near(all('rou.closing'), [pv + 2 - (cost - pv * 0.1), pv + 2 - 2 * cost + pv * 0.1 + (pv * 1.1 - 100) * 0.1, 0, 0, 0])
    expect(all('check')).toEqual([0, 0, 0, 0, 0])
  })

  it('payments in advance with a 3% escalation a year', async () => {
    const d = setup()
    const adv = await buildLease(d.engine.univerAPI, options({ timing: 'advance', escalation: 0.03 }), { checks: d.checks })
    await d.settle()
    const r = reader(d, adv)
    near(r.all('pay'), [100, 103, 106.09, 0, 0])
    const l0 = 100 + 103 / 1.1 + 106.09 / 1.21
    expect(workbook(d).getSheetBySheetId(adv.sheet.id)!.getCellRaw(adv.rows.liability0, adv.columns[0])?.v).toBeCloseTo(l0, 6)
    near(r.all('liab.interest'), [(l0 - 100) * 0.1, ((l0 - 100) * 1.1 - 103) * 0.1, 0, 0, 0])
    near(r.all('liab.closing'), [(l0 - 100) * 1.1, 106.09, 0, 0, 0])
    expect(r.all('check')).toEqual([0, 0, 0, 0, 0])
  })
})

describe('deferred revenue schedule', () => {
  it('monthly and daily contracts billed before, in and after the service: hand-computed recognition and roll-forward', async () => {
    const c = setup()
    const o: DeferredRevenueOptions = {
      unitId: 'book',
      timeline: { kind: 'new', firstPeriodStart: '2025-01-01', periodicity: 'month', count: 6, fiscalYearEndMonth: 12 },
      placement: { kind: 'new-sheet' },
      contracts: [
        { name: 'Annual plan', amount: 1200, billingDate: '2025-01-01', serviceStart: '2025-01-01', serviceEnd: '2025-12-31', recognition: 'monthly' },
        { name: 'Support', amount: 365, billingDate: '2024-12-15', serviceStart: '2024-12-01', serviceEnd: '2025-11-30', recognition: 'daily' },
        { name: 'Project', amount: 600, billingDate: '2025-04-15', serviceStart: '2025-03-01', serviceEnd: '2025-08-31', recognition: 'monthly' },
      ],
    }
    expect(deferredRevenueProblem(o)).toBeNull()
    expect(deferredRevenueProblem({ ...o, contracts: [{ ...o.contracts[0], serviceEnd: '2024-01-01' }] })).toMatch(/ends before it starts/)
    const s = await buildDeferredRevenue(c.engine.univerAPI, o, { checks: c.checks })
    await c.settle()
    expect(errorsIn(c, s.sheet.id)).toEqual([])
    expect(s.sheet.name).toBe('Deferred revenue')
    const { all } = reader(c, s)
    expect(all('c0.recognised')).toEqual([100, 100, 100, 100, 100, 100])
    expect(all('c1.recognised')).toEqual([31, 28, 31, 30, 31, 30])
    expect(all('c2.recognised')).toEqual([0, 0, 100, 100, 100, 100])
    expect(all('c2.balance')).toEqual([0, 0, -100, 400, 300, 200])
    expect(all('rf.opening')[0]).toBe(334)
    expect(all('rf.billings')).toEqual([1200, 0, 0, 600, 0, 0])
    expect(all('rf.recognised')).toEqual([131, 128, 231, 230, 231, 230])
    expect(all('rf.closing')).toEqual([1403, 1275, 1044, 1414, 1183, 953])
    expect(all('rf.check')).toEqual([0, 0, 0, 0, 0, 0])
    expect(s.names).toMatchObject({ Recognised: 'DefRev_Recognised', Balance: 'DefRev_Balance' })
    expect(findings(c)).toEqual([])
    // Switch the project to daily recognition: 600 over 184 days.
    c.engine.univerAPI.getActiveWorkbook()!.getSheetBySheetId(s.sheet.id)!.getRange(s.rows['c2.method'], s.columns[0]).setValue('daily')
    await c.settle()
    expect(all('c2.recognised').map((x) => Math.round(x * 100) / 100)).toEqual([0, 0, 101.09, 97.83, 101.09, 97.83])
  })
})

describe('cap table', () => {
  const options = (patch: Partial<CapTableOptions> = {}): CapTableOptions => ({
    unitId: 'book',
    placement: { kind: 'new-sheet' },
    founders: [{ name: 'Alice', shares: 6_000_000 }, { name: 'Bob', shares: 4_000_000 }],
    pool: 0,
    rounds: [
      { name: 'Seed', date: '2025-06-30', preMoney: 12_000_000, investment: 3_000_000, poolTarget: 0.1, poolTiming: 'pre' },
      { name: 'Series A', date: '2026-12-31', preMoney: 40_000_000, investment: 10_000_000, poolTarget: 0, poolTiming: 'pre' },
    ],
    notes: [{ name: 'SAFE', kind: 'safe', amount: 500_000, cap: 8_000_000, discount: 0.2, interestRate: 0, issueDate: '2025-01-15', round: 0 }],
    exitValue: 30_000_000,
    ...patch,
  })

  it('a SAFE with cap and discount, a pre-money pool top-up, two rounds: hand-computed shares, prices, ownership and exit waterfall', async () => {
    const c = setup()
    expect(capTableProblem(options())).toBeNull()
    expect(capTableProblem(options({ rounds: [] }))).toMatch(/at least one round/)
    const s = await buildCapTable(c.engine.univerAPI, options(), { checks: c.checks })
    await c.settle()
    expect(errorsIn(c, s.sheet.id)).toEqual([])
    const sheet = () => workbook(c).getSheetBySheetId(s.sheet.id)!
    const v = (key: string, stage: number) => sheet().getCellRaw(s.rows[key], s.columns[stage])?.v as number
    // Seed: E = 10m; pool before the money X = (0.1 × 15/12 × 10m) / (1 − 0.125) = 1,428,571.43; price = 12m / 11,428,571.43 = 1.05.
    const X = (0.1 * 15 / 12 * 10_000_000) / (1 - 0.125)
    expect(v('p.topPre', 1)).toBeCloseTo(X, 4)
    expect(v('p.price', 1)).toBeCloseTo(1.05, 10)
    expect(v('p.new', 1)).toBeCloseTo(3_000_000 / 1.05, 4)
    // SAFE: min(1.05 × 0.8 = 0.84, cap 8m / 10m = 0.80) = 0.80 → 625,000 shares.
    expect(v('n0.convPrice', 1)).toBeCloseTo(0.8, 10)
    expect(v('n0.convShares', 1)).toBeCloseTo(625_000, 4)
    const seedTotal = 10_000_000 + X + 3_000_000 / 1.05 + 625_000
    expect(v('sh.total', 1)).toBeCloseTo(seedTotal, 4)
    expect(v('own.sh.f0', 1)).toBeCloseTo(6_000_000 / seedTotal, 10)
    // Series A: price = 40m / seedTotal; no pool top-up.
    const priceA = 40_000_000 / seedTotal
    expect(v('p.price', 2)).toBeCloseTo(priceA, 10)
    const total = seedTotal + 10_000_000 / priceA
    expect(v('sh.total', 2)).toBeCloseTo(total, 4)
    expect(v('own.sh.f0', 2)).toBeCloseTo(6_000_000 / total, 10)
    expect(v('own.check', 1)).toBe(0)
    expect(v('own.check', 2)).toBe(0)
    // Exit 30m: Seed (pref 3.5m, OIP ≈ 1.005) converts, Series A (pref 10m, OIP ≈ 2.68) takes its preference.
    const common = 10_000_000 + X
    const seedShares = 3_000_000 / 1.05 + 625_000
    const pps = (30_000_000 - 10_000_000) / (common + seedShares)
    const single = (key: string) => sheet().getCellRaw(s.rows[key], s.columns[0])?.v as number
    expect(single('x.pps')).toBeCloseTo(pps, 10)
    expect(single('x.conv0')).toBe(1)
    expect(single('x.conv1')).toBe(0)
    expect(single('x.pay0')).toBeCloseTo(seedShares * pps, 4)
    expect(single('x.pay1')).toBeCloseTo(10_000_000, 4)
    expect(single('x.f0')).toBeCloseTo(6_000_000 * pps, 4)
    expect(single('x.check')).toBe(0)
    // Exit 10m: nobody converts (common gets 10m − 13.5m < 0): preferences pro rata, common nothing.
    c.engine.univerAPI.getActiveWorkbook()!.getSheetBySheetId(s.sheet.id)!.getRange(s.rows['x.exit'], s.columns[0]).setValue(10_000_000)
    await c.settle()
    expect(single('x.pps')).toBe(0)
    expect(single('x.pay0')).toBeCloseTo(3_500_000 * 10 / 13.5, 4)
    expect(single('x.pay1')).toBeCloseTo(10_000_000 * 10 / 13.5, 4)
    expect(single('x.check')).toBe(0)
    // Exit 100m: everyone converts.
    c.engine.univerAPI.getActiveWorkbook()!.getSheetBySheetId(s.sheet.id)!.getRange(s.rows['x.exit'], s.columns[0]).setValue(100_000_000)
    await c.settle()
    expect(single('x.pps')).toBeCloseTo(100_000_000 / total, 10)
    expect(single('x.conv1')).toBe(1)
    expect(findings(c)).toEqual([])
  })
})

describe('schedules linked into a three-statement model', () => {
  it('depreciation, a lease, deferred revenue and a cap table feed the model; it still balances and checks clean', async () => {
    const c = setup()
    const api = c.engine.univerAPI
    const o = defaultOptions(new Date(2026, 5, 1))
    o.unitId = 'book'
    const model = await buildThreeStatement(api, o, { checks: c.checks })
    await c.settle()
    const [target] = findModelTargets(api, 'book')
    expect(target).toMatchObject({ timelineName: model.timeline.name, labelColumn: model.timeline.labelColumn })
    const timeline = { kind: 'existing' as const, name: target.timelineName }
    const fc = model.timeline.columns.map((col, i) => (model.timeline.forecastColumns.includes(col) ? i : -1)).filter((i) => i >= 0)

    const dep = await buildDepreciation(api, {
      unitId: 'book', timeline, placement: { kind: 'new-sheet' }, convention: 'full', link: target,
      assets: [{ name: 'Existing plant', cost: 900, inService: '2024-01-01', life: 10, salvage: 0, method: 'SL' }, { name: 'New line', cost: 300, inService: '2027-01-01', life: 5, salvage: 0, method: 'SL' }],
    }, { checks: c.checks })
    const lease = await buildLease(api, { ...defaultLeaseOptions(), unitId: 'book', timeline, placement: { kind: 'new-sheet' }, commencement: fc[0] + 1, term: 3, payment: 20, escalation: 0, link: target }, { checks: c.checks })
    const rev = await buildDeferredRevenue(api, {
      unitId: 'book', timeline, placement: { kind: 'new-sheet' }, link: target,
      contracts: [{ name: 'Big contract', amount: 6000, billingDate: '2026-01-01', serviceStart: '2026-01-01', serviceEnd: '2030-12-31', recognition: 'monthly' }],
    }, { checks: c.checks })
    const cap = await buildCapTable(api, { ...defaultCapTableOptions(new Date(2026, 0, 1)), unitId: 'book', link: target }, { checks: c.checks })
    await c.settle()
    for (const s of [dep, lease, rev, cap]) expect(errorsIn(c, s.sheet.id)).toEqual([])
    for (const { id } of Object.values(model.sheets)) expect(errorsIn(c, id)).toEqual([])
    const cell = (sheet: 'is' | 'bs' | 'schedules' | 'assumptions', key: string, p: number) => workbook(c).getSheetBySheetId(model.sheets[sheet].id)!.getCellRaw(model.rows[sheet][key], model.timeline.columns[p])?.v as number
    const block = (s: Schedule, key: string, p: number) => workbook(c).getSheetBySheetId(s.sheet.id)!.getCellRaw(s.rows[key], s.columns[p])?.v as number
    for (const p of fc) {
      expect(cell('bs', 'balanceCheck', p)).toBe(0)
      expect(cell('bs', 'cashCheck', p)).toBe(0)
      expect(cell('is', 'revenue', p)).toBeCloseTo(block(rev, 'rf.recognised', p), 6)
      expect(cell('schedules', 'depreciation', p)).toBeCloseTo(block(dep, 'rf.depreciation', p) + block(lease, 'rou.amortisation', p), 6)
      expect(cell('schedules', 'capex', p)).toBeCloseTo(block(dep, 'rf.additions', p) + block(lease, 'rou.recognised', p), 6)
    }
    // 2026 revenue: 6000 over 60 months; the default cap table's Seed (mid-2026) and SAFE (January 2026) come in as share issuance.
    expect(cell('is', 'revenue', fc[0])).toBeCloseTo(1200, 6)
    expect(cell('assumptions', 'shareIssuance', fc[0])).toBe(3_500_000)
    expect(cell('assumptions', 'shareIssuance', fc[1])).toBe(10_000_000)
    expect(findings(c)).toEqual([])
  })
})
