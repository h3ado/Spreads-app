import type { Injector, IWorkbookData, Workbook } from '@univerjs/presets'
import { ICommandService, IUniverInstanceService, UniverInstanceType } from '@univerjs/presets'
import { afterEach, describe, expect, it } from 'vitest'
import { buildWaterfall, defaultWaterfallOptions, type Waterfall, type WaterfallOptions, waterfallProblem } from '../../src/finance/blocks/waterfall'
import { runIntegrity } from '../../src/finance/integrity/engine'
import { readIntegrityView } from '../../src/finance/integrity/view'
import { ChecksRunner } from '../../src/checks/runner'
import { ChecksStore } from '../../src/checks/store'
import { setTimelineService } from '../../src/finance/timeline/api'
import { setTimelines } from '../../src/finance/timeline/functions'
import { TimelineService } from '../../src/finance/timeline/service'
import { createHeadlessEngine, type HeadlessEngine } from '../parity/engine'

const BOOK = { id: 'book', sheetOrder: ['s1'], sheets: { s1: { id: 's1', name: 'Sheet1', rowCount: 2100, columnCount: 60 } } } as Partial<IWorkbookData>

interface Ctx {
  engine: HeadlessEngine
  injector: Injector
  service: TimelineService
  checks: ChecksStore
  runner: ChecksRunner
  settle(): Promise<void>
}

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

function setup(): Ctx {
  const engine = createHeadlessEngine({ workbook: structuredClone(BOOK) })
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

function reader(c: Ctx, w: Waterfall) {
  const sheet = () => workbook(c).getSheetBySheetId(w.sheet.id)!
  const value = (key: string, p: number): number => {
    const row = w.rows[key]
    if (row === undefined) throw new Error(`no row ${key}`)
    const cell = sheet().getCellRaw(row, w.timeline.columns[p])
    if (typeof cell?.v !== 'number') throw new Error(`${key}[${p}] = ${JSON.stringify(cell?.v)} (${cell?.f ?? ''})`)
    return cell.v
  }
  const total = (key: string) => w.timeline.columns.reduce((sum, _, p) => sum + value(key, p), 0)
  const result = (key: keyof Waterfall['results']) => sheet().getCellRaw(w.results[key], w.timeline.columns[0])?.v
  return { value, total, result }
}

function errorsIn(c: Ctx, sheetId: string): string[] {
  const out: string[] = []
  workbook(c).getSheetBySheetId(sheetId)!.getCellMatrix().forValue((row, column, cell) => {
    if (typeof cell?.v === 'string' && /^#[A-Z/0!?_]+/.test(cell.v)) out.push(`${row},${column}: ${cell.v} ${cell.f ?? ''}`)
    if (cell?.f && (cell.v === undefined || cell.v === null)) out.push(`${row},${column}: not calculated ${cell.f}`)
  })
  return out
}

const findings = (c: Ctx) => runIntegrity(readIntegrityView(c.injector, 'book')!).findings.map((f) => `${f.rule}@${f.sheetId}!${f.row},${f.column}: ${f.message}`)

/** Three yearly periods from 2025 (365-day years): 8% pref, 100% catch-up, 80/20. */
function options(patch: Partial<WaterfallOptions> = {}): WaterfallOptions {
  return {
    unitId: 'book',
    timeline: { kind: 'new', firstPeriodStart: '2025-01-01', periodicity: 'year', count: 3, fiscalYearEndMonth: 12 },
    placement: { kind: 'new-sheet' },
    structure: 'european',
    input: { kind: 'cashflows', gpShare: 0, deals: [{ name: 'Deal', contributions: [1000], distributions: [0, 0, 1500] }] },
    pref: { rate: 0.08, compounding: 'annual' },
    catchUp: 1,
    carry: 0.2,
    secondTier: null,
    ...patch,
  }
}

async function build(c: Ctx, o: WaterfallOptions): Promise<Waterfall> {
  const w = await buildWaterfall(c.engine.univerAPI, o, { checks: c.checks })
  await c.settle()
  expect(errorsIn(c, w.sheet.id)).toEqual([])
  return w
}

describe('waterfall: options', () => {
  it('checks the options', () => {
    const o = defaultWaterfallOptions()
    expect(waterfallProblem(o)).toBeNull()
    expect(waterfallProblem({ ...o, catchUp: 0.1 })).toMatch(/catch-up share must be more/)
    expect(waterfallProblem({ ...o, catchUp: 0 })).toBeNull()
    expect(waterfallProblem({ ...o, secondTier: { hurdle: 0.05, carry: 0.3 } })).toMatch(/above the preferred return/)
    expect(waterfallProblem({ ...o, input: { kind: 'cashflows', gpShare: 0, deals: [] } })).toMatch(/at least one deal/)
    expect(waterfallProblem({ ...o, input: { kind: 'commitments', lpCommitment: 0, gpCommitment: 0, callPeriod: 1, exitPeriod: 3, exitProceeds: 10 } })).toMatch(/commitments/)
  })
})

describe('waterfall (real engine)', () => {
  it('8% pref, 100% catch-up, 80/20: hand-computed LP/GP splits, check row, XIRR, MOIC, names, undo', async () => {
    const c = setup()
    const w = await build(c, options())
    const { value, total, result } = reader(c, w)
    // 1,000 in at the end of 2025, 1,500 out at the end of 2027: hurdle 1,000 × 1.08² = 1,166.4.
    expect(value('fund.roc', 2)).toBeCloseTo(1000, 9)
    expect(value('fund.pref', 2)).toBeCloseTo(166.4, 9)
    // Catch-up: GP gets 20% of profit so far: 0.2 × 166.4 / 0.8 = 41.6.
    expect(value('fund.cu', 2)).toBeCloseTo(41.6, 9)
    expect(value('fund.s1', 2)).toBeCloseTo(292, 9)
    expect(value('lp.total', 2)).toBeCloseTo(1000 + 166.4 + 292 * 0.8, 9) // 1,400
    expect(value('gp.total', 2)).toBeCloseTo(41.6 + 292 * 0.2, 9) // 100
    expect(result('gpCarry')).toBeCloseTo(100, 9) // 20% of the 500 profit
    for (let p = 0; p < 3; p++) expect(value('check', p)).toBe(0)
    expect(total('lp.total') + total('gp.total')).toBeCloseTo(1500, 9)
    // LP: −1,000 then +1,400 two years later; XIRR on the period-end dates.
    expect(result('lpIrr')).toBeCloseTo(Math.sqrt(1.4) - 1, 6)
    expect(result('lpMoic')).toBeCloseTo(1.4, 9)
    expect(result('gpIrr')).toBe('n/a') // no GP capital
    expect(await c.runner.runAll()).toMatchObject({ passed: 1, failed: 0 })
    expect(findings(c)).toEqual([])
    await c.injector.get(ICommandService).executeCommand('univer.command.undo')
    expect(workbook(c).getSheets().map((s) => s.getName())).toEqual(['Sheet1'])
    expect(c.service.list('book')).toEqual([])
  })

  it('distributions below the pref stop at tier 2; the IRR hurdle compounds as XIRR does', async () => {
    const c = setup()
    const w = await build(c, options({ input: { kind: 'cashflows', gpShare: 0.1, deals: [{ name: 'Deal', contributions: [1000], distributions: [0, 600, 560] }] }, pref: { rate: 0.08, compounding: 'irr' } }))
    const { value, result } = reader(c, w)
    expect(value('fund.roc', 1)).toBeCloseTo(600, 9)
    expect(value('fund.cu', 1)).toBe(0)
    // 2026: 1,080 due, 600 paid; 2027: 480 × 1.08 = 518.4 due → 400 capital, 118.4 pref; then catch-up 29.6, split 12.
    expect(value('fund.roc', 2)).toBeCloseTo(400, 9)
    expect(value('fund.pref', 2)).toBeCloseTo(118.4, 9)
    expect(value('fund.cu', 2)).toBeCloseTo(29.6, 9)
    expect(value('fund.s1', 2)).toBeCloseTo(12, 9)
    // GP: 10% of capital as investor plus carry 29.6 + 2.4 = 32.
    expect(result('gpCarry')).toBeCloseTo(32, 9)
    expect(value('gp.total', 2)).toBeCloseTo(32 + 0.1 * (400 + 118.4 + 9.6), 9)
    expect(typeof result('gpIrr')).toBe('number')
    expect(findings(c)).toEqual([])
  })

  it('European against American on two deals: a loss on one deal nets against the other only in the European waterfall', async () => {
    const c = setup()
    const deals = [
      { name: 'Deal A', contributions: [500], distributions: [0, 250] },
      { name: 'Deal B', contributions: [500], distributions: [0, 0, 1000] },
    ]
    const european = await build(c, options({ input: { kind: 'cashflows', gpShare: 0, deals } }))
    const american = await build(c, options({ structure: 'american', input: { kind: 'cashflows', gpShare: 0, deals } }))
    const e = reader(c, european)
    const a = reader(c, american)
    // European: 250 back in 2026 (capital), 2027: 830 × 1.08 = 896.4 due → 750 + 146.4; catch-up 36.6; split 67.
    expect(e.value('fund.pref', 2)).toBeCloseTo(146.4, 9)
    expect(e.result('gpCarry')).toBeCloseTo(50, 9) // 20% of the fund's 250 profit
    // American: deal B alone: 583.2 due → 500 + 83.2; catch-up 20.8; split 396 → carry 100. Deal A gives none.
    expect(american.units.map((u) => u.key)).toEqual(['deal0', 'deal1'])
    expect(a.value('deal0.roc', 1)).toBeCloseTo(250, 9)
    expect(a.value('deal1.cu', 2)).toBeCloseTo(20.8, 9)
    expect(a.result('gpCarry')).toBeCloseTo(100, 9)
    expect(a.total('lp.total') + a.total('gp.total')).toBeCloseTo(1250, 9)
    for (let p = 0; p < 3; p++) expect(a.value('check', p)).toBe(0)
    expect(american.names.GP_Carry).toBe('WF2_GP_Carry')
    expect(findings(c)).toEqual([])
  })

  it('a second hurdle tier: 80/20 to a 15% investor IRR, then 70/30', async () => {
    const c = setup()
    const w = await build(c, options({ secondTier: { hurdle: 0.15, carry: 0.3 }, pref: { rate: 0.08, compounding: 'irr' } }))
    const { value } = reader(c, w)
    // Investors need 1,000 × 1.15² = 1,322.5; they have 1,166.4 after tier 2, so tier 4 gives them 156.1 (195.125 in all).
    expect(value('fund.s1', 2)).toBeCloseTo(156.1 / 0.8, 6)
    const s2 = 1500 - 1166.4 - 41.6 - 156.1 / 0.8
    expect(value('fund.s2', 2)).toBeCloseTo(s2, 6)
    expect(value('lp.total', 2)).toBeCloseTo(1322.5 + s2 * 0.7, 6)
    expect(value('check', 2)).toBe(0)
    expect(findings(c)).toEqual([])
  })

  it('commitments and exit proceeds; the default example builds clean', async () => {
    const c = setup()
    const w = await build(c, options({ input: { kind: 'commitments', lpCommitment: 900, gpCommitment: 100, callPeriod: 1, exitPeriod: 3, exitProceeds: 1500 } }))
    const { value, result } = reader(c, w)
    expect(value('fund.cIn', 0)).toBe(1000)
    expect(value('fund.dIn', 2)).toBe(1500)
    expect(result('gpCarry')).toBeCloseTo(100, 9)
    expect(value('gp.total', 2)).toBeCloseTo(100 + 0.1 * 1400, 9)
    expect(result('gpMoic')).toBeCloseTo(240 / 100, 9)
    const o = defaultWaterfallOptions(new Date(2026, 0, 1))
    o.unitId = 'book'
    const d = await build(c, o)
    expect(reader(c, d).result('gpCarry')).toBeGreaterThan(0)
    expect(findings(c)).toEqual([])
  })
})
