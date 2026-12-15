import type { Injector, IWorkbookData, Workbook } from '@univerjs/presets'
import { ICommandService, IUniverInstanceService, UniverInstanceType } from '@univerjs/presets'
import { IDefinedNamesService } from '@univerjs/engine-formula'
import { afterEach, describe, expect, it } from 'vitest'
import { buildDebtSchedule, debtProblem, defaultDebtOptions, type DebtOptions, type DebtSchedule, type TrancheOptions } from '../../src/finance/blocks/debt'
import { findModels, linkOf } from '../../src/finance/blocks/link'
import { runIntegrity } from '../../src/finance/integrity/engine'
import { readIntegrityView } from '../../src/finance/integrity/view'
import { ChecksRunner } from '../../src/checks/runner'
import { ChecksStore } from '../../src/checks/store'
import { buildThreeStatement, defaultOptions, type ThreeStatementModel } from '../../src/finance/templates/three-statement'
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

/** The value of a block line (`rows` key) in calculated period `k` (0-based). */
function reader(c: Ctx, d: DebtSchedule) {
  return (key: string, k: number): number => {
    const row = d.rows[key]
    if (row === undefined) throw new Error(`no row ${key}`)
    const cell = workbook(c).getSheetBySheetId(d.sheet.id)!.getCellRaw(row, d.timeline.columns[d.timeline.computed[k]])
    if (typeof cell?.v !== 'number') throw new Error(`${key}[${k}] = ${JSON.stringify(cell?.v)} (${cell?.f ?? ''})`)
    return cell.v
  }
}

function errorsIn(c: Ctx, sheetId: string): string[] {
  const out: string[] = []
  const sheet = workbook(c).getSheetBySheetId(sheetId)!
  sheet.getCellMatrix().forValue((row, column, cell) => {
    if (typeof cell?.v === 'string' && /^#[A-Z/0!?_]+/.test(cell.v)) out.push(`${row},${column}: ${cell.v} ${cell.f ?? ''}`)
    if (cell?.f && (cell.v === undefined || cell.v === null)) out.push(`${row},${column}: not calculated ${cell.f}`)
  })
  return out
}

/** Three yearly periods from 2025 (365-day years), no revolver, a big cash flow. */
function simple(tranches: TrancheOptions[], patch: Partial<DebtOptions> = {}): DebtOptions {
  return {
    unitId: 'book',
    timeline: { kind: 'new', firstPeriodStart: '2025-01-01', periodicity: 'year', count: 3, fiscalYearEndMonth: 12 },
    placement: { kind: 'new-sheet' },
    tranches,
    minimumCash: 0,
    openingCash: 0,
    cashFlow: [10_000],
    ebitda: null,
    ...patch,
  }
}

async function build(c: Ctx, o: DebtOptions): Promise<DebtSchedule> {
  const d = await buildDebtSchedule(c.engine.univerAPI, o, { checks: c.checks })
  await c.settle()
  expect(errorsIn(c, d.sheet.id)).toEqual([])
  return d
}

const findings = (c: Ctx) => runIntegrity(readIntegrityView(c.injector, 'book')!).findings.map((f) => `${f.rule}@${f.sheetId}!${f.row},${f.column}: ${f.message}`)

describe('debt schedule: options', () => {
  it('checks the options', () => {
    const o = defaultDebtOptions()
    expect(debtProblem(o)).toBeNull()
    expect(debtProblem({ ...o, tranches: [] })).toMatch(/at least one tranche/)
    expect(debtProblem({ ...o, tranches: [...o.tranches, { ...o.tranches[2], name: 'RCF 2' }] })).toMatch(/one revolver/)
    expect(debtProblem({ ...o, tranches: [{ ...o.tranches[0], opening: -1 }] })).toMatch(/opening balance/)
    expect(debtProblem({ ...o, tranches: [{ ...o.tranches[2], limit: 0 }] })).toMatch(/limit/)
    expect(debtProblem({ ...o, tranches: [{ ...o.tranches[1], maturityPeriod: 0 }] })).toMatch(/maturity/)
    expect(debtProblem({ ...o, minimumCash: -5 })).toMatch(/minimum cash/)
  })
})

describe('debt schedule (real engine)', () => {
  it('amortising term loan: 1,000 at 8% with 10% a year repaid (hand-checked), names, one undo step', async () => {
    const c = setup()
    const d = await build(c, simple([{ name: 'Term loan', kind: 'term', opening: 1000, amortisation: { method: 'percent', value: 0.1 }, rate: { kind: 'fixed', value: 0.08 }, basis: 'opening' }]))
    const v = reader(c, d)
    const k = 't0'
    expect([0, 1, 2].map((p) => v(`${k}.opening`, p))).toEqual([1000, 900, 800])
    expect([0, 1, 2].map((p) => v(`${k}.cashInterest`, p))).toEqual([80, 72, 64].map((x) => expect.closeTo(x, 9)))
    expect([0, 1, 2].map((p) => v(`${k}.repayments`, p))).toEqual([100, 100, 100])
    expect([0, 1, 2].map((p) => v(`${k}.closing`, p))).toEqual([900, 800, 700])
    expect(v('totals.debt', 2)).toBe(700)
    expect(v('totals.interest', 1)).toBeCloseTo(72, 9)
    expect(d.names.TermLoan_Rate).toBe('Debt_TermLoan_Rate')
    // Inputs are typed (blue), the schedule is formulas.
    const sheet = workbook(c).getSheetBySheetId(d.sheet.id)!
    expect(sheet.getCellRaw(d.rows['t0.set.rate'], d.timeline.columns[0])?.f).toBeFalsy()
    expect(sheet.getCellRaw(d.rows['t0.cashInterest'], d.timeline.columns[1])?.f).toBe(`=C${d.rows['t0.opening'] + 1}*Debt_TermLoan_Rate*PERIOD.DAYS("Debt")/Debt_DaysInYear`)
    expect(findings(c)).toEqual([])
    expect(workbook(c).getSheets().map((s) => s.getName())).toEqual(['Sheet1', 'Debt'])
    await c.injector.get(ICommandService).executeCommand('univer.command.undo')
    expect(workbook(c).getSheets().map((s) => s.getName())).toEqual(['Sheet1'])
    expect(c.service.list('book')).toEqual([])
    expect(Object.keys(c.injector.get(IDefinedNamesService).getDefinedNameMap('book') ?? {})).toHaveLength(0)
    await c.injector.get(ICommandService).executeCommand('univer.command.redo')
    expect(workbook(c).getSheets().map((s) => s.getName())).toEqual(['Sheet1', 'Debt'])
    expect(await c.engine.evaluate('=SUM(Debt_TermLoan_Interest)')).toBeCloseTo(216, 9)
  })

  it('fixed repayments cap at the balance; bullet with capitalised PIK repaid at maturity', async () => {
    const c = setup()
    const d = await build(c, simple([
      { name: 'Loan', kind: 'term', opening: 250, amortisation: { method: 'amount', value: 100 }, rate: { kind: 'fixed', value: 0.1 }, basis: 'opening' },
      { name: 'Notes', kind: 'bullet', opening: 500, maturityPeriod: 3, rate: { kind: 'fixed', value: 0.1 }, pikRate: 0.05, basis: 'opening' },
    ]))
    const v = reader(c, d)
    expect([0, 1, 2].map((p) => v('t0.repayments', p))).toEqual([100, 100, 50])
    expect(v('t0.closing', 2)).toBe(0)
    // PIK 5% on the opening balance, capitalised: 25, 26.25, 27.5625; repaid in full at maturity.
    expect(v('t1.pik', 0)).toBeCloseTo(25, 9)
    expect(v('t1.opening', 1)).toBeCloseTo(525, 9)
    expect(v('t1.pik', 1)).toBeCloseTo(26.25, 9)
    expect(v('t1.repayments', 1)).toBe(0)
    expect(v('t1.cashInterest', 1)).toBeCloseTo(52.5, 9)
    expect(v('t1.repayments', 2)).toBeCloseTo(551.25 + 27.5625, 9)
    expect(v('t1.closing', 2)).toBeCloseTo(0, 9)
    expect(v('totals.pik', 0)).toBeCloseTo(25, 9)
    expect(v('totals.interest', 0)).toBeCloseTo(25 + 50 + 25, 9)
    expect(findings(c)).toEqual([])
  })

  it('upfront fee: paid when drawn, amortised straight line, in interest expense', async () => {
    const c = setup()
    const d = await build(c, simple([{ name: 'Loan', kind: 'term', opening: 1000, amortisation: { method: 'percent', value: 0 }, rate: { kind: 'fixed', value: 0.05 }, basis: 'opening', fee: { percent: 0.02, years: 2 } }], { openingCash: 100, cashFlow: [0] }))
    const v = reader(c, d)
    expect([0, 1, 2].map((p) => v('t0.feesPaid', p))).toEqual([20, 0, 0])
    expect([0, 1, 2].map((p) => v('t0.feeAmort', p))).toEqual([10, 10, 0].map((x) => expect.closeTo(x, 9)))
    expect([0, 1, 2].map((p) => v('t0.unamortised', p))).toEqual([10, 0, 0].map((x) => expect.closeTo(x, 9)))
    expect(v('totals.interest', 0)).toBeCloseTo(50 + 10, 9)
    expect(v('totals.carrying', 0)).toBeCloseTo(990, 9)
    // Cash: 100 − 50 interest − 20 fee.
    expect(v('cash.after', 0)).toBeCloseTo(30, 9)
    expect(findings(c)).toEqual([])
  })

  it('average balance with CircBreaker = 0 gives the opening-balance figures; without the name it falls back', async () => {
    const c = setup()
    const tranche: TrancheOptions = { name: 'Term loan', kind: 'term', opening: 1000, amortisation: { method: 'percent', value: 0.1 }, rate: { kind: 'fixed', value: 0.08 }, basis: 'average' }
    const fallback = await build(c, simple([tranche]))
    expect(fallback.breaker).toBe(false)
    const v0 = reader(c, fallback)
    expect([0, 1, 2].map((p) => v0('t0.cashInterest', p))).toEqual([80, 72, 64].map((x) => expect.closeTo(x, 9)))
    // Now with a breaker switched off.
    c.engine.univerAPI.getActiveWorkbook()!.getSheetBySheetId('s1')!.getRange('B1').setValue(0)
    c.engine.univerAPI.getActiveWorkbook()!.insertDefinedName('CircBreaker', 'Sheet1!$B$1')
    const d = await build(c, simple([tranche]))
    expect(d.breaker).toBe(true)
    const f = workbook(c).getSheetBySheetId(d.sheet.id)!.getCellRaw(d.rows['t0.cashInterest'], d.timeline.columns[1])?.f
    expect(f).toMatch(/^=IF\(CircBreaker=1,AVERAGE\(/)
    const v = reader(c, d)
    expect([0, 1, 2].map((p) => v('t0.cashInterest', p))).toEqual([80, 72, 64].map((x) => expect.closeTo(x, 9)))
  })

  it('revolver draws to the minimum cash and repays from excess; the cash sweep runs in seniority order', async () => {
    const c = setup()
    const rcf = await build(c, simple([{ name: 'RCF', kind: 'revolver', opening: 0, limit: 300, rate: { kind: 'fixed', value: 0.05 }, basis: 'opening' }], { openingCash: 100, minimumCash: 50, cashFlow: [-100, 30, 200] }))
    const r = reader(c, rcf)
    expect(r('t0.draws', 0)).toBeCloseTo(50, 9) // cash 0 → drawn to 50
    expect(r('cash.after', 0)).toBeCloseTo(50, 9)
    expect(r('t0.cashInterest', 1)).toBeCloseTo(2.5, 9)
    expect(r('t0.repayments', 1)).toBeCloseTo(27.5, 9) // 50 + 30 − 2.5 = 77.5 → 27.5 over the minimum
    expect(r('t0.closing', 1)).toBeCloseTo(22.5, 9)
    expect(r('t0.repayments', 2)).toBeCloseTo(22.5, 9)
    expect(r('cash.after', 2)).toBeCloseTo(50 + 200 - 1.125 - 22.5, 9)
    expect(r('t0.undrawn', 2)).toBe(300)
    expect(r('check.limit', 0)).toBe(0)

    const d = await build(c, simple([
      { name: 'A', kind: 'term', opening: 1000, amortisation: { method: 'percent', value: 0.1 }, rate: { kind: 'fixed', value: 0.08 }, basis: 'opening', sweepPercent: 0.5 },
      { name: 'B', kind: 'bullet', opening: 500, maturityPeriod: 3, rate: { kind: 'fixed', value: 0.1 }, basis: 'opening', sweepPercent: 1 },
    ], { openingCash: 100, minimumCash: 50, cashFlow: [300] }))
    const v = reader(c, d)
    // Year 1: 100 + 300 − 130 interest − 100 scheduled = 170 → 120 excess: 60 to A, then all of the rest (60) to B.
    expect(v('cash.excess', 0)).toBeCloseTo(120, 9)
    expect(v('t0.sweep', 0)).toBeCloseTo(60, 9)
    expect(v('t1.sweep', 0)).toBeCloseTo(60, 9)
    expect(v('t0.closing', 0)).toBeCloseTo(840, 9)
    expect(v('t1.closing', 0)).toBeCloseTo(440, 9)
    expect(v('cash.after', 0)).toBeCloseTo(50, 9)
    // Year 2: 50 + 300 − 67.2 − 44 − 100 = 138.8 → 88.8 excess: 44.4 and 44.4.
    expect(v('t0.sweep', 1)).toBeCloseTo(44.4, 9)
    expect(v('t1.sweep', 1)).toBeCloseTo(44.4, 9)
    expect(v('t0.closing', 1)).toBeCloseTo(695.6, 9)
    expect(findings(c)).toEqual([])
  })

  it('the default example builds clean (ratios, base rate, three tranches)', async () => {
    const c = setup()
    const o = defaultDebtOptions(new Date(2026, 0, 1))
    o.unitId = 'book'
    const d = await build(c, o)
    const v = reader(c, d)
    expect(d.tranches.map((t) => t.slug)).toEqual(['TermLoanA', 'SeniorNotes', 'Revolver'])
    for (let k = 0; k < 5; k++) {
      expect(v('cash.after', k)).toBeGreaterThanOrEqual(50 - 1e-9)
      expect(v('totals.debt', k)).toBeCloseTo(v('t0.closing', k) + v('t1.closing', k) + v('t2.closing', k), 9)
    }
    expect(v('t2.draws', 1)).toBeGreaterThan(0) // the weak year draws on the revolver
    expect(v('totals.leverage', 0)).toBeGreaterThan(0)
    expect(findings(c)).toEqual([])
  })
})

describe('debt schedule linked into a three-statement model', () => {
  async function model(c: Ctx): Promise<ThreeStatementModel> {
    const options = defaultOptions(new Date(2026, 5, 1))
    options.unitId = 'book'
    const m = await buildThreeStatement(c.engine.univerAPI, options, { checks: c.checks })
    await c.settle()
    return m
  }

  function expectBalanced(c: Ctx, m: ThreeStatementModel) {
    const sheetOf = (key: keyof ThreeStatementModel['sheets']) => workbook(c).getSheetBySheetId(m.sheets[key].id)!
    const v = (key: keyof ThreeStatementModel['sheets'], line: string, p: number) => sheetOf(key).getCellRaw(m.rows[key][line], m.timeline.columns[p])?.v as number
    for (let p = 0; p < m.timeline.columns.length; p++) {
      expect(Math.abs(v('bs', 'totalAssets', p) - v('bs', 'totalLiabilitiesEquity', p)), `balance ${p}`).toBeLessThan(1e-6)
      expect(v('bs', 'balanceCheck', p)).toBe(0)
      if (p === 0) continue
      expect(Math.abs(v('bs', 'cash', p) - v('cf', 'endingCash', p)), `cash ${p}`).toBeLessThan(1e-6)
      expect(v('bs', 'cashCheck', p)).toBe(0)
    }
  }

  it('replaces the term loan: interest → IS, flows → CF, closing → BS; balanced, checks 0, integrity clean, undo', async () => {
    const c = setup()
    const m = await model(c)
    const link = linkOf(m)
    const found = findModels(c.engine.univerAPI, 'book')
    expect(found).toHaveLength(1)
    expect(found[0].rows).toEqual(link.rows)
    expect(found[0].linked).toBe(false)
    const schedulesBefore = workbook(c).getSheetBySheetId(m.sheets.schedules.id)!.getCellRaw(m.rows.schedules.interest, m.timeline.columns[3])?.f
    const lastActual = m.timeline.actualColumns[m.timeline.actualColumns.length - 1]
    const openingDebt = workbook(c).getSheetBySheetId(m.sheets.bs.id)!.getCellRaw(m.rows.bs.debt, lastActual)?.v as number
    expect(openingDebt).toBe(400)
    const d = await build(c, {
      unitId: 'book',
      timeline: { kind: 'existing', name: 'ignored' },
      placement: { kind: 'new-sheet' },
      link,
      tranches: [
        { name: 'Term loan B', kind: 'term', opening: openingDebt, amortisation: { method: 'percent', value: 0.1 }, rate: { kind: 'base', margin: 0.03 }, basis: 'opening', fee: { percent: 0.01, years: 3 }, sweepPercent: 0.25 },
        { name: 'PIK notes', kind: 'bullet', opening: 0, drawAmount: 100, drawPeriod: 2, maturityPeriod: 5, rate: { kind: 'fixed', value: 0.06 }, pikRate: 0.04, basis: 'opening' },
        { name: 'Revolver', kind: 'revolver', opening: 0, limit: 500, rate: { kind: 'base', margin: 0.025 }, basis: 'opening' },
      ],
      baseRate: [0.04],
      minimumCash: 400,
    })
    expect(d.linked).toBe(true)
    expect(d.timeline.computed).toEqual([2, 3, 4, 5, 6])
    const v = reader(c, d)
    // The model's balance sheet and cash flow still tie, and the block's own checks are 0.
    expectBalanced(c, m)
    for (let k = 0; k < 5; k++) {
      expect(v('check.debt', k)).toBe(0)
      expect(v('check.cash', k)).toBe(0)
    }
    // The revolver keeps the minimum cash: drawn in some period, cash never below 400.
    expect(Math.max(...[0, 1, 2, 3, 4].map((k) => v('t2.draws', k)))).toBeGreaterThan(0)
    for (let k = 0; k < 5; k++) expect(v('cash.after', k)).toBeGreaterThanOrEqual(400 - 1e-6)
    // Interest on the IS is the schedule's total interest.
    const is = workbook(c).getSheetBySheetId(m.sheets.is.id)!
    for (let k = 0; k < 5; k++) expect(is.getCellRaw(m.rows.is.interest, m.timeline.columns[2 + k])?.v).toBeCloseTo(-v('totals.interest', k), 9)
    // The Schedules rows link to the Debt sheet, labelled so; the model is now marked as linked.
    const sched = workbook(c).getSheetBySheetId(m.sheets.schedules.id)!
    expect(sched.getCellRaw(m.rows.schedules.interest, m.timeline.columns[3])?.f).toBe(`=Debt!E${d.rows['totals.interest'] + 1}`)
    expect(findModels(c.engine.univerAPI, 'book')[0].linked).toBe(true)
    // Spreadsheet tests pass (the model's two and the block's two).
    expect(d.tests).toHaveLength(2)
    expect(await c.runner.runAll()).toMatchObject({ passed: 4, failed: 0 })
    expect(findings(c)).toEqual([])

    // A driver change keeps everything balanced.
    const assumptions = c.engine.univerAPI.getActiveWorkbook()!.getSheetBySheetId(m.sheets.assumptions.id)!
    assumptions.getRange(m.rows.assumptions.revenueGrowth, m.timeline.columns[3]).setValue(-0.4)
    await c.settle()
    expectBalanced(c, m)
    for (let k = 0; k < 5; k++) expect(v('check.cash', k)).toBe(0)

    // One undo step for the block (the edit first).
    await c.injector.get(ICommandService).executeCommand('univer.command.undo')
    await c.injector.get(ICommandService).executeCommand('univer.command.undo')
    await c.settle()
    expect(workbook(c).getSheets().map((s) => s.getName())).not.toContain('Debt')
    expect(sched.getCellRaw(m.rows.schedules.interest, m.timeline.columns[3])?.f).toBe(schedulesBefore)
    expectBalanced(c, m)
  }, 30_000)
})
