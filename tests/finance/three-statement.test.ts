import type { Injector, IWorkbookData, Workbook } from '@univerjs/presets'
import { ICommandService, IUniverInstanceService, UniverInstanceType } from '@univerjs/presets'
import { IDefinedNamesService } from '@univerjs/engine-formula'
import { afterEach, describe, expect, it } from 'vitest'
import { createAuditEngine } from '../../src/audit/engine'
import { runIntegrity } from '../../src/finance/integrity/engine'
import { readIntegrityView } from '../../src/finance/integrity/view'
import { ChecksRunner } from '../../src/checks/runner'
import { ChecksStore } from '../../src/checks/store'
import { DEFAULT_ALLOW_LIST } from '../../src/finance/store'
import {
  buildThreeStatement, defaultOptions, optionsProblem, planThreeStatement, type ThreeStatementModel, type ThreeStatementOptions,
} from '../../src/finance/templates/three-statement'
import { FINANCE_TEMPLATES } from '../../src/finance/templates'
import { TEMPLATE_CATALOG } from '../../src/finance/templates/catalog'
import { setTimelineService } from '../../src/finance/timeline/api'
import { setTimelines } from '../../src/finance/timeline/functions'
import { TimelineService } from '../../src/finance/timeline/service'
import { lintContextFor } from '../../src/lint/context'
import { lintFormula } from '../../src/lint/engine'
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

/** Reads a model line's value in a period. */
function reader(c: Ctx, model: ThreeStatementModel) {
  const book = workbook(c)
  return (sheet: keyof ThreeStatementModel['sheets'], key: string, p: number): number => {
    const row = model.rows[sheet][key]
    if (row === undefined) throw new Error(`no row ${sheet}.${key}`)
    const cell = book.getSheetBySheetId(model.sheets[sheet].id)!.getCellRaw(row, model.timeline.columns[p])
    const v = cell?.v
    if (typeof v !== 'number') throw new Error(`${sheet}.${key}[${p}] = ${JSON.stringify(v)} (${cell?.f ?? ''})`)
    return v
  }
}

async function build(c: Ctx, patch: (o: ThreeStatementOptions) => void = () => {}): Promise<ThreeStatementModel> {
  const options = defaultOptions(new Date(2026, 5, 1))
  options.unitId = 'book'
  patch(options)
  const model = await buildThreeStatement(c.engine.univerAPI, options, { checks: c.checks })
  await c.settle()
  return model
}

/** No cell of the model holds an error or an uncalculated formula. */
function errorsIn(c: Ctx, model: ThreeStatementModel): string[] {
  const out: string[] = []
  for (const { id } of Object.values(model.sheets)) {
    const sheet = workbook(c).getSheetBySheetId(id)!
    sheet.getCellMatrix().forValue((row, column, cell) => {
      if (typeof cell?.v === 'string' && /^#[A-Z/0!?_]+/.test(cell.v)) out.push(`${sheet.getName()}!${row},${column}: ${cell.v} ${cell.f ?? ''}`)
      if (cell?.f && (cell.v === undefined || cell.v === null)) out.push(`${sheet.getName()}!${row},${column}: not calculated ${cell.f}`)
    })
  }
  return out
}

/** Every identity the model must hold, period by period. */
function expectTies(c: Ctx, model: ThreeStatementModel, options: { debt: boolean; actualCash?: boolean } = { debt: true }) {
  const v = reader(c, model)
  const n = model.timeline.columns.length
  const forecast = model.timeline.columns.map((col) => model.timeline.forecastColumns.includes(col))
  for (let p = 0; p < n; p++) {
    // Balance (raw difference, not the masked check row) — in every period, actuals included (the example figures balance).
    const diff = v('bs', 'totalAssets', p) - v('bs', 'totalLiabilitiesEquity', p)
    expect(Math.abs(diff), `balance ${p}`).toBeLessThan(1e-6)
    expect(v('bs', 'balanceCheck', p)).toBe(0)
    if (p === 0) continue
    expect(Math.abs(v('bs', 'cash', p) - v('cf', 'endingCash', p)), `cash ${p}`).toBeLessThan(1e-6)
    expect(v('bs', 'cashCheck', p)).toBe(0)
    if (!forecast[p]) continue
    // Net income → retained earnings (dividends out).
    expect(v('schedules', 'retained', p)).toBeCloseTo(v('schedules', 'retained', p - 1) + v('is', 'netIncome', p) + v('schedules', 'dividends', p), 9)
    expect(v('bs', 'retained', p)).toBe(v('schedules', 'retained', p))
    expect(v('schedules', 'reNetIncome', p)).toBe(v('is', 'netIncome', p))
    // D&A: IS, CF add-back and the PP&E roll-forward.
    expect(v('is', 'da', p)).toBeCloseTo(-v('schedules', 'depreciation', p), 9)
    expect(v('cf', 'da', p)).toBeCloseTo(v('schedules', 'depreciation', p), 9)
    expect(v('schedules', 'ppeClosing', p)).toBeCloseTo(v('schedules', 'ppeOpening', p) + v('schedules', 'capex', p) - v('schedules', 'depreciation', p), 9)
    expect(v('schedules', 'ppeOpening', p)).toBe(v('schedules', 'ppeClosing', p - 1))
    expect(v('cf', 'capex', p)).toBeCloseTo(-v('schedules', 'capex', p), 9)
    // Working capital changes on the CF are the BS movements.
    expect(v('cf', 'changeAr', p)).toBeCloseTo(v('bs', 'ar', p - 1) - v('bs', 'ar', p), 9)
    expect(v('cf', 'changeAp', p)).toBeCloseTo(v('bs', 'ap', p) - v('bs', 'ap', p - 1), 9)
    if (options.debt) {
      const opening = v('schedules', 'debtOpening', p)
      expect(opening).toBe(v('schedules', 'debtClosing', p - 1))
      expect(v('schedules', 'debtClosing', p)).toBeCloseTo(opening + v('schedules', 'drawdowns', p) + v('schedules', 'repayments', p), 9)
      expect(v('bs', 'debt', p)).toBe(v('schedules', 'debtClosing', p))
      expect(v('cf', 'debtFlow', p)).toBeCloseTo(v('bs', 'debt', p) - v('bs', 'debt', p - 1), 9)
      expect(v('is', 'interest', p)).toBeCloseTo(-v('schedules', 'interest', p), 9)
      expect(v('bs', 'debt', p)).toBeGreaterThanOrEqual(0)
    }
    // Net debt and free cash flow.
    expect(v('schedules', 'netDebt', p)).toBeCloseTo((options.debt ? v('bs', 'debt', p) : 0) - v('bs', 'cash', p), 9)
    expect(v('cf', 'fcf', p)).toBeCloseTo(v('cf', 'operating', p) + v('cf', 'capex', p), 9)
  }
}

/** The forecast-break lint rule over every formula of the model's forecast columns: no findings. */
function forecastLint(c: Ctx, model: ThreeStatementModel): string[] {
  const out: string[] = []
  let linted = 0
  for (const { id } of Object.values(model.sheets)) {
    const sheet = workbook(c).getSheetBySheetId(id)!
    sheet.getCellMatrix().forValue((row, column, cell) => {
      if (!cell?.f || !model.timeline.forecastColumns.includes(column)) return
      const context = lintContextFor(c.injector, { unitId: 'book', sheetId: id, row, column })
      if (!context?.forecast) return
      linted++
      for (const problem of lintFormula(cell.f, context)) if (problem.rule === 'forecast-break') out.push(`${sheet.getName()}!${row},${column} ${cell.f}: ${problem.message}`)
    })
  }
  expect(linted).toBeGreaterThan(50)
  return out
}

describe('three-statement builder: options and plan', () => {
  it('checks the options', () => {
    const o = defaultOptions()
    expect(optionsProblem(o)).toBeNull()
    expect(optionsProblem({ ...o, companyName: ' ' })).toMatch(/company name/)
    expect(optionsProblem({ ...o, currency: 'US' })).toMatch(/three-letter/)
    expect(optionsProblem({ ...o, timeline: { ...o.timeline, actualPeriods: 0 } as ThreeStatementOptions['timeline'] })).toMatch(/at least one actual period/)
    expect(optionsProblem({ ...o, taxRate: 1.5 })).toMatch(/tax rate/)
    expect(optionsProblem({ ...o, depreciation: { method: 'straight-line', rate: 0.1, years: 0 } })).toMatch(/useful life/)
  })

  it('the catalog keeps the three-statement entry, as a builder (not a fixed template)', () => {
    expect(TEMPLATE_CATALOG.map((t) => t.id)).toContain('three-statement')
    expect(FINANCE_TEMPLATES.map((t) => t.id)).not.toContain('three-statement')
  })

  it('refuses a timeline with no actual period before the forecast', () => {
    const o = defaultOptions()
    const periods = [{ actual: false }, { actual: false }] as never
    expect(() => planThreeStatement(o, { periods, periodicity: 'year', columns: [1, 2], labelColumn: 0, sheetNames: {} as never, names: {} as never, nameSuffix: '', header: { sheetName: 'X', endRow: 0, daysRow: 0, fyRow: 0, afRow: 0 }, newTimelineRow: null })).toThrow(/actual period/)
  })
})

describe('three-statement builder (real engine)', () => {
  it('annual, December year end: links, balance, checks, names, tests, lint, model check, undo', async () => {
    const c = setup()
    const model = await build(c)
    expect(errorsIn(c, model)).toEqual([])
    const names = workbook(c).getSheets().map((s) => s.getName())
    expect(names).toEqual(['Sheet1', 'Assumptions', 'IS', 'BS', 'CF', 'Schedules'])
    expect(model.timeline.columns).toEqual([1, 2, 3, 4, 5, 6, 7])
    expect(model.timeline.actualColumns).toEqual([1, 2])
    expect(model.timeline.name).toBe('Model')
    expect(c.service.list('book')).toHaveLength(1)
    expectTies(c, model)

    // Labels the integrity rules recognise.
    const label = (sheet: keyof ThreeStatementModel['sheets'], key: string) => workbook(c).getSheetBySheetId(model.sheets[sheet].id)!.getCellRaw(model.rows[sheet][key], 0)?.v
    expect(label('bs', 'totalAssets')).toBe('Total assets')
    expect(label('bs', 'totalLiabilitiesEquity')).toBe('Total liabilities and equity')
    expect(label('bs', 'cash')).toBe('Cash')
    expect(label('cf', 'endingCash')).toBe('Ending cash')

    // Inputs blue on Assumptions: forecast drivers filled, historical figures in actual columns.
    const assumptions = workbook(c).getSheetBySheetId(model.sheets.assumptions.id)!
    const growth = assumptions.getCellRaw(model.rows.assumptions.revenueGrowth, 3)
    expect(growth?.v).toBeCloseTo(0.05, 9)
    expect(growth?.f).toBeFalsy()
    expect(assumptions.getCellRaw(model.rows.assumptions.revenueGrowth, 1)?.v ?? null).toBeNull()
    expect(typeof assumptions.getCellRaw(model.rows.assumptions.histRevenue, 1)?.v).toBe('number')

    // Named key outputs.
    const defined = Object.values(c.injector.get(IDefinedNamesService).getDefinedNameMap('book') ?? {}).map((n) => `${n.name}=${n.formulaOrRefString}`)
    expect(defined).toEqual(expect.arrayContaining([
      `Revenue=IS!$B$${model.rows.is.revenue + 1}:$H$${model.rows.is.revenue + 1}`,
      `EBITDA=IS!$B$${model.rows.is.ebitda + 1}:$H$${model.rows.is.ebitda + 1}`,
      `NetIncome=IS!$B$${model.rows.is.netIncome + 1}:$H$${model.rows.is.netIncome + 1}`,
      `FCF=CF!$C$${model.rows.cf.fcf + 1}:$H$${model.rows.cf.fcf + 1}`,
      `NetDebt=Schedules!$B$${model.rows.schedules.netDebt + 1}:$H$${model.rows.schedules.netDebt + 1}`,
    ]))
    expect(model.debt?.rows.closing).toBe(model.rows.schedules.debtClosing)
    expect(model.a1('is', 'ebitda', 2)).toBe(`IS!D${model.rows.is.ebitda + 1}`)

    // Spreadsheet tests created and passing.
    expect(model.tests).toHaveLength(2)
    expect(c.checks.get('book').rules.map((r) => r.name)).toEqual(['Balance sheet balances (BS)', 'Cash ties to the cash flow (BS)'])
    const summary = await c.runner.runAll()
    expect(summary).toMatchObject({ passed: 2, failed: 0, invalid: 0 })

    // Consistent forecast formulas: the timeline's forecast-break lint has nothing to say.
    expect(forecastLint(c, model)).toEqual([])

    // The model check (hard-coded numbers, inconsistent formulas, loops) finds nothing serious.
    const result = await createAuditEngine(c.injector).modelCheck({ unitId: 'book', allow: DEFAULT_ALLOW_LIST })
    expect(result.findings.filter((f) => f.severity !== 'low').map((f) => `${f.rule} ${f.sheetId}!${f.row},${f.column} ${f.formula}`)).toEqual([])

    // One undo step removes everything: sheets, timeline, names, tests.
    await c.injector.get(ICommandService).executeCommand('univer.command.undo')
    expect(workbook(c).getSheets().map((s) => s.getName())).toEqual(['Sheet1'])
    expect(c.service.list('book')).toEqual([])
    expect(Object.keys(c.injector.get(IDefinedNamesService).getDefinedNameMap('book') ?? {})).toHaveLength(0)
    expect(c.checks.get('book').rules).toEqual([])
    // …and redo brings it back.
    await c.injector.get(ICommandService).executeCommand('univer.command.redo')
    expect(workbook(c).getSheets()).toHaveLength(6)
    expect(c.service.list('book')).toHaveLength(1)
    expect(c.checks.get('book').rules).toHaveLength(2)
    // The names work in formulas.
    expect(await c.engine.evaluate('=SUM(Revenue)')).toBeGreaterThan(5000)
  })

  it('changing an assumption keeps it balanced and moves net income', async () => {
    const c = setup()
    const model = await build(c)
    const v = reader(c, model)
    const last = model.timeline.columns.length - 1
    const before = v('is', 'netIncome', last)
    const sheet = c.engine.univerAPI.getWorkbook('book')!.getSheetBySheetId(model.sheets.assumptions.id)!
    sheet.getRange(model.rows.assumptions.revenueGrowth, model.timeline.columns[2]).setValue(0.25)
    sheet.getRange(model.rows.assumptions.dso, model.timeline.columns[4]).setValue(90)
    sheet.getRange(model.rows.assumptions.payout, model.timeline.columns[5]).setValue(1)
    await c.settle()
    expect(v('is', 'netIncome', last)).toBeGreaterThan(before)
    expectTies(c, model)
    // A historical that breaks the actual balance sheet shows in the check row and the test.
    sheet.getRange(model.rows.assumptions.histCash, model.timeline.columns[1]).setValue(999)
    await c.settle()
    expect(v('bs', 'balanceCheck', 1)).not.toBe(0)
    const summary = await c.runner.runAll()
    expect(summary?.failed).toBeGreaterThan(0)
  })

  it('quarterly, June year end, price × volume, straight-line depreciation, interest on the average balance', async () => {
    const c = setup()
    const model = await build(c, (o) => {
      o.timeline = { kind: 'new', firstPeriodStart: '2024-07-01', periodicity: 'quarter', fiscalYearEndMonth: 6, actualPeriods: 3, forecastPeriods: 9 }
      o.revenue.method = 'price-volume'
      o.depreciation = { method: 'straight-line', rate: 0.1, years: 8 }
      o.debt.basis = 'average'
      o.rnd = { include: true, method: 'growth', value: 0.04 }
    })
    expect(errorsIn(c, model)).toEqual([])
    expectTies(c, model)
    const v = reader(c, model)
    // Revenue = units × price, the IS reads it.
    for (let p = 0; p < 12; p++) expect(v('is', 'revenue', p)).toBeCloseTo(v('schedules', 'units', p) * v('schedules', 'price', p), 9)
    // Quarterly repayment = 50 / 4.
    expect(v('schedules', 'repayments', 3)).toBeCloseTo(-12.5, 9)
    // Interest on the average balance, for the quarter's days (index 3 is Apr–Jun 2025: 91 days).
    const avg = (v('schedules', 'debtOpening', 3) + v('schedules', 'debtClosing', 3)) / 2
    expect(v('schedules', 'interest', 3)).toBeCloseTo(avg * 0.06 * 91 / 365, 9)
    expect(forecastLint(c, model)).toEqual([])
  })

  it('monthly, March year end, no debt, SG&A on growth', async () => {
    const c = setup()
    const model = await build(c, (o) => {
      o.timeline = { kind: 'new', firstPeriodStart: '2025-01-01', periodicity: 'month', fiscalYearEndMonth: 3, actualPeriods: 2, forecastPeriods: 12 }
      o.debt.include = false
      o.sga = { include: true, method: 'growth', value: 0.03 }
      o.rnd.include = false
    })
    expect(errorsIn(c, model)).toEqual([])
    expect(model.debt).toBeNull()
    expect(model.rows.is.interest).toBeUndefined()
    expectTies(c, model, { debt: false })
    const v = reader(c, model)
    // SG&A grows at the monthly equivalent of 3% a year.
    expect(v('is', 'sga', 5) / v('is', 'sga', 4)).toBeCloseTo(1.03 ** (1 / 12), 7)
    expect(forecastLint(c, model)).toEqual([])
    // The statements' fiscal-year header repeats over the months: the cash tie still matches month to month.
    expect(runIntegrity(readIntegrityView(c.injector, 'book')!).findings.map((f) => `${f.rule}@${f.row},${f.column}: ${f.message}`)).toEqual([])
  })

  it('working-capital days give the hand-checked balances (revenue 1,200 a year, DSO 30 → AR 98.6)', async () => {
    const c = setup()
    const model = await build(c, (o) => {
      // 2024 is actual (366 days), 2025 is the forecast year (365 days).
      o.timeline = { kind: 'new', firstPeriodStart: '2024-01-01', periodicity: 'year', fiscalYearEndMonth: 12, actualPeriods: 1, forecastPeriods: 1 }
      o.revenue.growth = 0
      o.cogsPercent = 0.6
      o.workingCapital = { dso: 30, dio: 73, dpo: 36.5 }
      o.exampleActuals = false
    })
    const sheet = c.engine.univerAPI.getWorkbook('book')!.getSheetBySheetId(model.sheets.assumptions.id)!
    sheet.getRange(model.rows.assumptions.histRevenue, 1).setValue(1200)
    await c.settle()
    const v = reader(c, model)
    expect(v('is', 'revenue', 1)).toBe(1200)
    expect(v('bs', 'ar', 1)).toBeCloseTo(98.6301, 4)
    expect(v('bs', 'ar', 1)).toBeCloseTo(1200 * 30 / 365, 12)
    expect(v('bs', 'inventory', 1)).toBeCloseTo(720 * 73 / 365, 12) // 144
    expect(v('bs', 'ap', 1)).toBeCloseTo(720 * 36.5 / 365, 12) // 72
    // The blank historicals balance (all zero), so the forecast balances too.
    expectTies(c, model)
  })

  it('builds on an existing timeline (its columns, its header) and a second model gets free names', async () => {
    const c = setup()
    await c.service.insert('book', { name: 'Plan', sheetId: 's1', anchor: { row: 1, column: 1 }, firstPeriodStart: '2023-01-01', periodicity: 'year', count: 6, fiscalYearEndMonth: 12, actualsThrough: '2024-12-31' })
    const model = await build(c, (o) => {
      o.timeline = { kind: 'existing', name: 'Plan' }
    })
    expect(model.timeline.columns).toEqual([2, 3, 4, 5, 6, 7])
    expect(model.timeline.labelColumn).toBe(1)
    expect(errorsIn(c, model)).toEqual([])
    expectTies(c, model)
    // The header rows link to the timeline's block on Sheet1.
    const is = workbook(c).getSheetBySheetId(model.sheets.is.id)!
    expect(is.getCellRaw(4, 2)?.f).toBe('=Sheet1!C$6')
    expect(is.getCellRaw(4, 2)?.v).toBe(2023)

    const second = await build(c, (o) => {
      o.timeline = { kind: 'existing', name: 'Plan' }
      o.debt.include = false
    })
    expect(second.sheets.is.name).toBe('IS 2')
    expect(second.names.revenue).toBe('Revenue_2')
    expect(errorsIn(c, second)).toEqual([])
    expectTies(c, second, { debt: false })
    expect(c.checks.get('book').rules).toHaveLength(4)
  })

  it('names the key drivers’ forecast cells when asked (for scenario inputs)', async () => {
    const c = setup()
    const model = await build(c, (o) => { o.scenarioDrivers = true })
    expect(model.scenarioDrivers).toEqual([
      'RevenueGrowth_F1', 'RevenueGrowth_F2', 'RevenueGrowth_F3', 'RevenueGrowth_F4', 'RevenueGrowth_F5',
      'COGSPercent_F1', 'COGSPercent_F2', 'COGSPercent_F3', 'COGSPercent_F4', 'COGSPercent_F5',
      'SGAPercent_F1', 'SGAPercent_F2', 'SGAPercent_F3', 'SGAPercent_F4', 'SGAPercent_F5',
    ])
    expect(await c.engine.evaluate('=RevenueGrowth_F1')).toBeCloseTo(0.05, 9)
  })
  it('the integrity checks find nothing in a built model, and catch a typed share-capital figure', async () => {
    const c = setup()
    const model = await build(c)
    const findings = () => runIntegrity(readIntegrityView(c.injector, 'book')!).findings
    expect(findings().map((f) => `${f.rule}@${f.row},${f.column}`)).toEqual([])
    // Type over the balance sheet's share capital in the first forecast period: the balance sheet no longer
    // balances (from that period on) and the typed number is a forecast hard-code.
    const bs = workbook(c).getSheetBySheetId(model.sheets.bs.id)!
    const column = model.timeline.forecastColumns[0]
    c.engine.univerAPI.getActiveWorkbook()!.getSheetBySheetId(model.sheets.bs.id)!.getRange(model.rows.bs.shareCapital, column).setValue(999_999)
    await c.settle()
    expect(bs.getCellRaw(model.rows.bs.shareCapital, column)?.v).toBe(999_999)
    const rules = new Set(findings().map((f) => f.rule))
    expect(rules.has('totals-tie')).toBe(true)
    expect(rules.has('forecast-hardcode')).toBe(true)
  }, 30_000)
})
