import type { Injector, IWorkbookData, Workbook } from '@univerjs/presets'
import { ICommandService, IUniverInstanceService, UniverInstanceType } from '@univerjs/presets'
import { IDefinedNamesService } from '@univerjs/engine-formula'
import { afterEach, describe, expect, it } from 'vitest'
import { createAuditEngine } from '../../src/audit/engine'
import { runIntegrity } from '../../src/finance/integrity/engine'
import { readIntegrityView } from '../../src/finance/integrity/view'
import { ScenarioService } from '../../src/finance/scenarios/service'
import { ScenarioStore } from '../../src/finance/scenarios/store'
import { DEFAULT_ALLOW_LIST } from '../../src/finance/store'
import { buildComps, compsOptionsProblem, defaultCompsOptions, medianName, type CompsOptions } from '../../src/finance/templates/comps'
import { buildDcf, dcfOptionsProblem, defaultDcfOptions, type DcfModel, type DcfOptions } from '../../src/finance/templates/dcf'
import { buildLbo, defaultLboOptions, lboOptionsProblem, type LboModel, type LboOptions, simpleDebtBlock } from '../../src/finance/templates/lbo'
import { findThreeStatementModels, linkedModelOf } from '../../src/finance/templates/linked-model'
import { buildThreeStatement, defaultOptions as defaultThreeStatement } from '../../src/finance/templates/three-statement'
import { BUILDER_TEMPLATES, TEMPLATE_CATALOG } from '../../src/finance/templates/catalog'
import { FINANCE_BUILDERS, FINANCE_TEMPLATES } from '../../src/finance/templates'
import type { WriteDependencies } from '../../src/finance/templates/valuation-kit'
import { setTimelineService } from '../../src/finance/timeline/api'
import { setTimelines } from '../../src/finance/timeline/functions'
import { TimelineService } from '../../src/finance/timeline/service'
import { WhatIfService } from '../../src/whatif/service'
import { WhatIfStore } from '../../src/whatif/store'
import { createHeadlessEngine, type HeadlessEngine } from '../parity/engine'

const BOOK = { id: 'book', sheetOrder: ['s1'], sheets: { s1: { id: 's1', name: 'Sheet1', rowCount: 2100, columnCount: 60 } } } as Partial<IWorkbookData>

interface Ctx {
  engine: HeadlessEngine
  injector: Injector
  service: TimelineService
  deps: WriteDependencies
  settle(): Promise<void>
  dispose(): void
}

let ctx: Ctx | null = null
afterEach(() => {
  ctx?.dispose()
  ctx = null
  setTimelineService(null)
  setTimelines({})
})

function setup(grids = true): Ctx {
  const engine = createHeadlessEngine({ workbook: structuredClone(BOOK) })
  const injector = (engine.univerAPI as unknown as { _injector: Injector })._injector
  injector.get(IUniverInstanceService).focusUnit('book')
  const service = new TimelineService(injector)
  setTimelineService(service)
  service.store.subscribe(() => setTimelines(service.all()))
  const whatIfStore = new WhatIfStore(injector)
  const whatIf = new WhatIfService(engine.univerAPI, whatIfStore)
  const scenarioStore = new ScenarioStore(injector)
  const scenarios = new ScenarioService(engine.univerAPI, scenarioStore, whatIf)
  const settle = async () => {
    setTimelines(service.all())
    engine.univerAPI.getFormula().executeCalculation()
    await engine.univerAPI.getFormula().onCalculationResultApplied()
  }
  const deps: WriteDependencies = {
    sensitivity: grids ? async (request, unitId) => {
      setTimelines(service.all())
      return scenarios.computeGrid(request, {}, unitId)
    } : null,
    auditButton: null,
  }
  ctx = {
    engine, injector, service, deps, settle,
    dispose: () => {
      scenarioStore.dispose()
      whatIf.dispose()
      whatIfStore.dispose()
      service.dispose()
      engine.dispose()
    },
  }
  return ctx
}

const workbook = (c: Ctx) => c.injector.get(IUniverInstanceService).getUnit<Workbook>('book', UniverInstanceType.UNIVER_SHEET)!

function cellOf(c: Ctx, sheetId: string, row: number, column: number) {
  return workbook(c).getSheetBySheetId(sheetId)!.getCellRaw(row, column)
}

function num(c: Ctx, sheetId: string, row: number, column: number): number {
  const cell = cellOf(c, sheetId, row, column)
  if (typeof cell?.v !== 'number') throw new Error(`${row},${column} = ${JSON.stringify(cell?.v)} (${cell?.f ?? ''})`)
  return cell.v
}

/** No cell of a sheet holds an error or an uncalculated formula (grid cells marked #N/A on purpose aside). */
function errorsIn(c: Ctx, sheetId: string): string[] {
  const out: string[] = []
  const sheet = workbook(c).getSheetBySheetId(sheetId)!
  sheet.getCellMatrix().forValue((row, column, cell) => {
    if (typeof cell?.v === 'string' && /^#[A-Z/0!?_]+/.test(cell.v)) out.push(`${row},${column}: ${cell.v} ${cell.f ?? ''}`)
    if (cell?.f && (cell.v === undefined || cell.v === null)) out.push(`${row},${column}: not calculated ${cell.f}`)
  })
  return out
}

const findings = (c: Ctx) => runIntegrity(readIntegrityView(c.injector, 'book')!).findings.map((f) => `${f.rule}@${f.sheetId}!${f.row},${f.column}: ${f.message}`)

async function modelCheck(c: Ctx): Promise<string[]> {
  const result = await createAuditEngine(c.injector).modelCheck({ unitId: 'book', allow: DEFAULT_ALLOW_LIST })
  return result.findings.filter((f) => f.severity !== 'low').map((f) => `${f.rule} ${f.sheetId}!${f.row},${f.column} ${f.formula}`)
}

async function dcf(c: Ctx, patch: (o: DcfOptions) => void = () => {}): Promise<DcfModel> {
  const o = defaultDcfOptions(new Date(2026, 5, 1))
  o.unitId = 'book'
  patch(o)
  const model = await buildDcf(c.engine.univerAPI, o, c.deps)
  await c.settle()
  return model
}

/** A DCF line's value: a scalar (value column, `i` columns right) or a period. */
const dcfValue = (c: Ctx, m: DcfModel) => ({
  at: (key: string, p: number) => num(c, m.sheet.id, m.rows[key], m.timeline.columns[p]),
  v: (key: string, i = 0) => num(c, m.sheet.id, m.rows[key], m.valueColumn + i),
})

const setInput = async (c: Ctx, sheetId: string, row: number, column: number, value: number) => {
  c.engine.univerAPI.getWorkbook('book')!.getSheetBySheetId(sheetId)!.getRange(row, column).setValue(value)
  await c.settle()
}

describe('valuation builders: options', () => {
  it('validates the options with readable messages', () => {
    expect(dcfOptionsProblem(defaultDcfOptions())).toBeNull()
    expect(dcfOptionsProblem({ ...defaultDcfOptions(), terminal: { growth: 0.12, exitMultiple: 10 } })).toMatch(/must be above terminal growth/)
    expect(dcfOptionsProblem({ ...defaultDcfOptions(), currency: 'US' })).toMatch(/three-letter/)
    expect(compsOptionsProblem(defaultCompsOptions())).toBeNull()
    expect(compsOptionsProblem({ ...defaultCompsOptions(), multiples: [] })).toMatch(/at least one multiple/)
    expect(lboOptionsProblem(defaultLboOptions())).toBeNull()
    expect(lboOptionsProblem({ ...defaultLboOptions(), entryMultiple: 4 })).toMatch(/sponsor equity would not be positive/)
  })

  it('the catalog lists the three builders (no fixed DCF or LBO workbook any more)', () => {
    expect(TEMPLATE_CATALOG.map((t) => t.id)).toEqual(expect.arrayContaining(['dcf', 'comps', 'lbo', 'three-statement']))
    for (const id of ['dcf', 'comps', 'lbo', 'three-statement']) expect(BUILDER_TEMPLATES.has(id)).toBe(true)
    expect(FINANCE_TEMPLATES.map((t) => t.id)).not.toContain('dcf')
    expect(FINANCE_TEMPLATES.map((t) => t.id)).not.toContain('lbo')
    expect(FINANCE_BUILDERS.map((t) => t.id)).toEqual(['three-statement', 'dcf', 'comps', 'lbo', 'portfolio'])
  })
})

describe('DCF builder (real engine)', () => {
  it('builds with defaults: no errors, integrity clean, model check clean, names, grids', async () => {
    const c = setup()
    const m = await dcf(c)
    expect(errorsIn(c, m.sheet.id)).toEqual([])
    expect(findings(c)).toEqual([])
    expect(await modelCheck(c)).toEqual([])
    expect(workbook(c).getSheets().map((s) => s.getName())).toEqual(['Sheet1', 'DCF'])
    expect(c.service.list('book').map((t) => t.name)).toEqual(['DCF'])
    const x = dcfValue(c, m)
    expect(x.v('perShare')).toBeGreaterThan(5)
    expect(m.problems).toEqual([])
    // Named key outputs.
    const defined = new Map(Object.values(c.injector.get(IDefinedNamesService).getDefinedNameMap('book') ?? {}).map((n) => [n.name, n.formulaOrRefString]))
    for (const name of ['DCF_WACC', 'DCF_EV', 'DCF_EV_Exit', 'DCF_EquityValue', 'DCF_ValuePerShare', 'DCF_ValuePerShare_Exit', 'DCF_TerminalGrowth', 'DCF_MidYear']) expect(defined.has(name), name).toBe(true)
    // Checks TRUE.
    for (const key of ['checkWacc', 'checkTvShare', 'checkImplied']) expect(cellOf(c, m.sheet.id, m.rows[key], m.valueColumn)?.v, key).toBeTruthy()

    // Sensitivity grids (values): the middle cell is the base case; value falls as WACC rises, rises with g.
    expect(Object.keys(m.grids).sort()).toEqual(['waccGrowth', 'waccMultiple'])
    const g = m.grids.waccGrowth
    expect(g.values[2][2] as number).toBeCloseTo(x.v('perShare'), 6)
    expect(g.values[0][2] as number).toBeGreaterThan(g.values[4][2] as number)
    expect(g.values[2][4] as number).toBeGreaterThan(g.values[2][0] as number)
    expect(m.grids.waccMultiple.values[2][2] as number).toBeCloseTo(x.v('perShare', 1), 6)
    // The grid is written as values under the model, and the football field reads its extremes.
    const values = g.values.flat() as number[]
    expect(x.v('ffGordon')).toBeCloseTo(Math.min(...values), 9)
    expect(x.v('ffGordon', 2)).toBeCloseTo(Math.max(...values), 9)
    expect(x.v('ffGordon', 1)).toBeCloseTo(x.v('perShare'), 12)

    // One undo step removes everything (sheet, timeline, names); redo brings it back.
    await c.injector.get(ICommandService).executeCommand('univer.command.undo')
    expect(workbook(c).getSheets().map((s) => s.getName())).toEqual(['Sheet1'])
    expect(c.service.list('book')).toEqual([])
    expect(Object.keys(c.injector.get(IDefinedNamesService).getDefinedNameMap('book') ?? {})).toHaveLength(0)
    await c.injector.get(ICommandService).executeCommand('univer.command.redo')
    expect(workbook(c).getSheets().map((s) => s.getName())).toEqual(['Sheet1', 'DCF'])
    expect(c.service.list('book')).toHaveLength(1)
    // The names work in formulas.
    expect(await c.engine.evaluate('=DCF_ValuePerShare')).toBeCloseTo(x.v('perShare'), 9)
  }, 60_000)

  it('matches the closed-form DCF by hand (5 years, WACC 9%, g 2.5%), mid-year on and off; both terminal values, cross-checks, bridge', async () => {
    const c = setup(false)
    const m = await dcf(c, (o) => {
      o.wacc = { ...o.wacc, riskFree: 0.04, beta: 1, equityRiskPremium: 0.05, targetDebtWeight: 0 }
      o.terminal = { growth: 0.025, exitMultiple: 9 }
      o.bridge = { netDebt: 300, minorities: 20, associates: 10, shares: 50 }
    })
    expect(errorsIn(c, m.sheet.id)).toEqual([])
    expect(findings(c)).toEqual([])
    const x = dcfValue(c, m)
    const r = x.v('wacc')
    expect(r).toBeCloseTo(0.09, 12)
    // Free cash flow by hand from the drivers: revenue 1,000 growing 6%, EBITDA 22%, D&A 4%, capex 5%, NWC 12% of revenue, tax 25%.
    const fcf: number[] = []
    const ebitda: number[] = []
    let revenue = 1000
    let nwc = 120
    for (let t = 1; t <= 5; t++) {
      revenue *= 1.06
      const e = revenue * 0.22
      const ebit = e - revenue * 0.04
      const nopat = ebit * 0.75
      const nextNwc = revenue * 0.12
      fcf.push(nopat + revenue * 0.04 - revenue * 0.05 - (nextNwc - nwc))
      ebitda.push(e)
      nwc = nextNwc
    }
    fcf.forEach((f, i) => expect(x.at('fcf', i + 1)).toBeCloseTo(f, 9))
    const g = 0.025
    const tvGordon = fcf[4] * (1 + g) / (r - g)
    const tvExit = ebitda[4] * 9
    expect(x.v('tvGordon')).toBeCloseTo(tvGordon, 8)
    expect(x.v('tvExit')).toBeCloseTo(tvExit, 8)
    expect(x.v('impliedMultiple')).toBeCloseTo(tvGordon / ebitda[4], 10)
    expect(x.v('revenueCagr')).toBeCloseTo(0.06, 10)
    expect(x.v('impliedGrowth')).toBeCloseTo((tvExit * r - fcf[4]) / (tvExit + fcf[4]), 10)
    const closedForm = (mid: boolean) => {
      const shift = mid ? 0.5 : 0
      const pv = fcf.reduce((sum, f, i) => sum + f / (1 + r) ** (i + 1 - shift), 0)
      return { gordon: pv + tvGordon / (1 + r) ** (5 - shift), exit: pv + tvExit / (1 + r) ** 5 }
    }
    // Mid-year on (the default).
    let expected = closedForm(true)
    expect(Math.abs(x.v('ev') - expected.gordon)).toBeLessThan(1e-6)
    expect(Math.abs(x.v('ev', 1) - expected.exit)).toBeLessThan(1e-6)
    // The equity bridge: EV − net debt − minorities + associates; ÷ shares.
    expect(x.v('equity')).toBeCloseTo(expected.gordon - 300 - 20 + 10, 6)
    expect(x.v('perShare')).toBeCloseTo((expected.gordon - 310) / 50, 8)
    expect(x.v('perShare', 1)).toBeCloseTo((expected.exit - 310) / 50, 8)
    expect(x.v('tvShare')).toBeCloseTo((tvGordon / (1 + r) ** 4.5) / expected.gordon, 10)
    // Mid-year off: the switch is live.
    await setInput(c, m.sheet.id, m.rows.midYear, m.valueColumn, 0)
    expected = closedForm(false)
    expect(Math.abs(x.v('ev') - expected.gordon)).toBeLessThan(1e-6)
    expect(Math.abs(x.v('ev', 1) - expected.exit)).toBeLessThan(1e-6)
    // WACC moves the value; WACC ≤ g: the Gordon value is #N/A and its check FALSE.
    const before = x.v('perShare')
    await setInput(c, m.sheet.id, m.rows.riskFree, m.valueColumn, 0.05)
    expect(x.v('perShare')).toBeLessThan(before)
    await setInput(c, m.sheet.id, m.rows.tg, m.valueColumn, 0.2)
    expect(cellOf(c, m.sheet.id, m.rows.tvGordon, m.valueColumn)?.v).toBe('#N/A')
    expect(cellOf(c, m.sheet.id, m.rows.checkWacc, m.valueColumn)?.v).toBeFalsy()
  }, 60_000)

  it('a valuation date inside the first forecast year makes it a stub (discount times from the dates)', async () => {
    const c = setup(false)
    const m = await dcf(c, (o) => {
      o.discounting = 'dates'
      o.valuationDate = '2026-07-01' // 2026 is the first forecast year (base 2025)
      o.midYear = false
    })
    expect(errorsIn(c, m.sheet.id)).toEqual([])
    const x = dcfValue(c, m)
    // 2026-07-01 … 2026-12-31: 184 of 365 days counted; the year ends 183 days after the valuation date.
    expect(x.at('share', 1)).toBeCloseTo(183 / 365, 12)
    expect(x.at('length', 1)).toBeCloseTo(183 / 365.25, 12)
    expect(x.at('tEnd', 2)).toBeCloseTo((183 + 365) / 365.25, 12)
    expect(x.at('pv', 1)).toBeCloseTo(x.at('fcf', 1) * (183 / 365) / (1 + x.v('wacc')) ** (183 / 365.25), 9)
    expect(findings(c)).toEqual([])
  }, 60_000)

  it('linked to a three-statement model: ties to its rows, net debt from the model, integrity clean', async () => {
    const c = setup(false)
    const options = defaultThreeStatement(new Date(2026, 5, 1))
    options.unitId = 'book'
    const ts = await buildThreeStatement(c.engine.univerAPI, options, { checks: null })
    await c.settle()
    const found = findThreeStatementModels(c.engine.univerAPI, 'book')
    expect(found).toHaveLength(1)
    expect(found[0]).toEqual(linkedModelOf(ts))
    const m = await dcf(c, (o) => {
      o.source = { kind: 'linked', model: found[0] }
      o.bridge = { ...o.bridge, netDebt: 'model' }
    })
    expect(errorsIn(c, m.sheet.id)).toEqual([])
    expect(m.timeline.name).toBe('Model')
    expect(m.timeline.base).toBe(1)
    const x = dcfValue(c, m)
    const book = workbook(c)
    const tsValue = (sheet: keyof typeof ts.sheets, key: string, p: number) => book.getSheetBySheetId(ts.sheets[sheet].id)!.getCellRaw(ts.rows[sheet][key], ts.timeline.columns[p])!.v as number
    for (let p = 2; p < 7; p++) {
      expect(x.at('ebitda', p)).toBe(tsValue('is', 'ebitda', p))
      expect(x.at('da', p)).toBe(tsValue('is', 'da', p))
      expect(x.at('capex', p)).toBe(tsValue('cf', 'capex', p))
      expect(x.at('changeNwc', p)).toBeCloseTo(tsValue('cf', 'changeAr', p) + tsValue('cf', 'changeInventory', p) + tsValue('cf', 'changeAp', p), 9)
      expect(x.at('taxes', p)).toBeCloseTo(-Math.max(0, x.at('ebit', p)) * 0.25, 9)
    }
    expect(x.v('netDebt')).toBe(tsValue('schedules', 'netDebt', 1))
    // The DCF sheet's header lines link to the model's timeline.
    expect(cellOf(c, m.sheet.id, 3, 1)?.f).toBe('=Assumptions!B$6')
    expect(findings(c)).toEqual([])
    expect(await modelCheck(c)).toEqual([])
    // A model change flows through.
    const before = x.v('perShare')
    c.engine.univerAPI.getWorkbook('book')!.getSheetBySheetId(ts.sheets.assumptions.id)!.getRange(ts.rows.assumptions.cogsPercent, ts.timeline.columns[3]).setValue(0.5)
    await c.settle()
    expect(x.v('perShare')).toBeGreaterThan(before)
  }, 60_000)

  it('a second DCF gets free names; with no grid runner it leaves a note instead', async () => {
    const c = setup(false)
    await dcf(c)
    const second = await dcf(c, (o) => { o.sensitivity = true })
    expect(second.sheet.name).toBe('DCF 2')
    expect(second.names.wacc).toBe('DCF_WACC_2')
    expect(second.timeline.name).toBe('DCF2')
    expect(second.grids).toEqual({})
    expect(errorsIn(c, second.sheet.id)).toEqual([])
    expect(findings(c)).toEqual([])
  }, 60_000)
})

/** The figures of the default peers, by hand. */
function compsByHand(o: CompsOptions) {
  const multiples = o.peers.map((p) => {
    const ev = p.price! * p.shares + p.netDebt
    const div = (a: number, b: number) => (b > 0 ? a / b : null)
    return { evEbitdaNtm: div(ev, p.ebitdaNtm), evRevenueLtm: div(ev, p.revenueLtm), peLtm: div(p.price!, p.epsLtm), peNtm: div(p.price!, p.epsNtm) }
  })
  const stats = (values: Array<number | null>) => {
    const xs = values.filter((v): v is number => v !== null).sort((a, b) => a - b)
    const pct = (k: number) => {
      const h = (xs.length - 1) * k
      const lo = Math.floor(h)
      return xs[lo] + (h - lo) * ((xs[lo + 1] ?? xs[lo]) - xs[lo])
    }
    return { max: xs[xs.length - 1], p75: pct(0.75), median: pct(0.5), mean: xs.reduce((a, b) => a + b, 0) / xs.length, p25: pct(0.25), min: xs[0], count: xs.length }
  }
  return { multiples, stats }
}

describe('trading comps builder (real engine)', () => {
  it('statistics leave out n.m. and match the hand figures; implied valuation; integrity clean; undo', async () => {
    const c = setup(false)
    const o = defaultCompsOptions()
    o.unitId = 'book'
    const m = await buildComps(c.engine.univerAPI, o, c.deps)
    await c.settle()
    expect(errorsIn(c, m.sheet.id)).toEqual([])
    expect(findings(c)).toEqual([])
    expect(await modelCheck(c)).toEqual([])
    const v = (row: number, column: number) => cellOf(c, m.sheet.id, row, column)?.v
    const hand = compsByHand(o)
    // Cedar Ridge has a loss (EPS LTM −0.35): its P/E LTM is n.m. and left out.
    const cedar = m.peerRows[4]
    expect(v(cedar, m.columns.peLtm)).toBe('n.m.')
    for (const key of ['evEbitdaNtm', 'evRevenueLtm', 'peLtm', 'peNtm'] as const) {
      const expected = hand.stats(hand.multiples.map((x) => x[key]))
      for (const stat of ['max', 'p75', 'median', 'mean', 'p25', 'min', 'count'] as const) {
        expect(v(m.statRows[stat], m.columns[key]) as number, `${key} ${stat}`).toBeCloseTo(expected[stat], 9)
      }
    }
    expect(v(m.statRows.count, m.columns.peLtm)).toBe(5)
    // Implied value per share at the median EV/EBITDA NTM: (EBITDA × multiple − net debt) ÷ shares.
    const median = hand.stats(hand.multiples.map((x) => x.evEbitdaNtm)).median
    const row = m.impliedRows.evEbitdaNtm!
    expect(v(row, m.implied.ev[1]) as number).toBeCloseTo(520 * median, 9)
    expect(v(row, m.implied.perShare[1]) as number).toBeCloseTo((520 * median - 650) / 120, 9)
    // P/E: per share = EPS × multiple.
    const pe = hand.stats(hand.multiples.map((x) => x.peNtm)).median
    expect(v(m.impliedRows.peNtm!, m.implied.perShare[1]) as number).toBeCloseTo(2.15 * pe, 9)
    // A negative EBITDA makes that peer n.m. and the statistics follow.
    c.engine.univerAPI.getWorkbook('book')!.getSheetBySheetId(m.sheet.id)!.getRange(m.peerRows[0], m.columns.ebitdaNtm).setValue(-5)
    await c.settle()
    expect(v(m.peerRows[0], m.columns.evEbitdaNtm)).toBe('n.m.')
    expect(v(m.statRows.count, m.columns.evEbitdaNtm)).toBe(5)
    // One undo for the edit, one for the build.
    await c.injector.get(ICommandService).executeCommand('univer.command.undo')
    await c.injector.get(ICommandService).executeCommand('univer.command.undo')
    expect(workbook(c).getSheets().map((s) => s.getName())).toEqual(['Sheet1'])
    expect(Object.keys(c.injector.get(IDefinedNamesService).getDefinedNameMap('book') ?? {})).toHaveLength(0)
    // Redo the build: the named outputs work in formulas (the median EV/EBITDA NTM of the six peers).
    await c.injector.get(ICommandService).executeCommand('univer.command.redo')
    await c.settle()
    expect(await c.engine.evaluate(`=${medianName('evEbitdaNtm')}`)).toBeCloseTo(hand.stats(hand.multiples.map((x) => x.evEbitdaNtm)).median, 9)
    expect(await c.engine.evaluate(`=${m.names.perShareMid}`)).toBeGreaterThan(0)
  }, 60_000)

  it('can take share prices from Stocks linked-data cells (=Sheet1!A2.Price)', async () => {
    const c = setup(false)
    const o = defaultCompsOptions()
    o.unitId = 'book'
    o.peers[0] = { ...o.peers[0], price: null, stockCell: 'Sheet1!A2' }
    const m = await buildComps(c.engine.univerAPI, o, c.deps)
    expect(cellOf(c, m.sheet.id, m.peerRows[0], m.columns.price)?.f).toBe('=Sheet1!A2.Price')
  }, 30_000)
})

async function lbo(c: Ctx, patch: (o: LboOptions) => void = () => {}, extra: Partial<Parameters<typeof buildLbo>[2]> = {}): Promise<LboModel> {
  const o = defaultLboOptions(new Date(2026, 5, 1))
  o.unitId = 'book'
  patch(o)
  const model = await buildLbo(c.engine.univerAPI, o, { ...c.deps, ...extra })
  await c.settle()
  return model
}

describe('LBO builder (real engine)', () => {
  it('builds with defaults: sources = uses, debt and cash never negative, returns, credit stats, grid, integrity clean, undo', async () => {
    const c = setup()
    let calls = 0
    const m = await lbo(c, () => {}, { debtBlock: (context) => { calls++; return simpleDebtBlock(context) } })
    expect(calls).toBe(1) // the debt seam is the one used
    expect(errorsIn(c, m.sheet.id)).toEqual([])
    expect(findings(c)).toEqual([])
    expect(await modelCheck(c)).toEqual([])
    const x = {
      v: (key: string) => num(c, m.sheet.id, m.rows[key], m.valueColumn),
      at: (key: string, p: number) => num(c, m.sheet.id, m.rows[key], m.timeline.columns[p]),
    }
    // Sources and uses: 100 EBITDA × 8.0x = 800, fees 2% = 16, cash 10 → 826; debt 3.5x + 1.5x = 500; equity 326.
    expect(x.v('totalUses')).toBeCloseTo(826, 9)
    expect(x.v('totalSources')).toBeCloseTo(826, 9)
    expect(x.v('sponsorEquity')).toBeCloseTo(326, 9)
    expect(x.v('suCheck')).toBe(0)
    for (const key of ['checkDebt', 'checkCash', 'checkSources']) expect(cellOf(c, m.sheet.id, m.rows[key], m.valueColumn)?.v, key).toBeTruthy()
    // Debt: mandatory 1% of 350 a year, the rest swept at 75%; the notes are bullet; nothing negative.
    expect(x.at('debt0Mandatory', 1)).toBeCloseTo(-3.5, 9)
    expect(x.at('debt0Sweep', 1)).toBeLessThan(0)
    expect(x.at('debt1Closing', 5)).toBeCloseTo(150, 9)
    expect(x.at('debt0Closing', 5)).toBeLessThan(350)
    expect(x.at('debt0Interest', 1)).toBeCloseTo(350 * 0.075, 9)
    for (let p = 0; p <= 5; p++) {
      expect(x.at(m.debt.debt, p)).toBeGreaterThanOrEqual(0)
      expect(x.at(m.debt.cash, p)).toBeGreaterThanOrEqual(0)
    }
    expect(x.at('leverage', 0)).toBeCloseTo(5, 9)
    expect(x.at('interestCover', 1)).toBeCloseTo(x.at('ebitda', 1) / x.at(m.debt.interest, 1), 9)
    // Returns: MOIC = proceeds ÷ equity; with nothing paid in between, IRR by period = MOIC^(1/5) − 1 and XIRR on the dates = MOIC^(365/days) − 1.
    const moic = x.v('exitEquity') / x.v('sponsorEquity')
    expect(x.v('moic')).toBeCloseTo(moic, 12)
    expect(x.v('irrPeriods')).toBeCloseTo(moic ** (1 / 5) - 1, 9)
    const days = x.at('flowDates', 5) - x.at('flowDates', 0)
    expect(days).toBe(1826)
    expect(x.v('irr')).toBeCloseTo(moic ** (365 / days) - 1, 7)
    expect(x.v('exitEquity')).toBeCloseTo(x.at('ebitda', 5) * 8 - (x.at(m.debt.debt, 5) - x.at(m.debt.cash, 5)), 9)
    // The grid: IRR over entry × exit multiples; the middle is the base case.
    const grid = m.grids.entryExit
    expect(grid.rowValues).toEqual([7, 7.5, 8, 8.5, 9])
    expect(grid.values[2][2] as number).toBeCloseTo(x.v('irr'), 9)
    expect(grid.values[0][4] as number).toBeGreaterThan(grid.values[4][0] as number)
    // One undo step.
    await c.injector.get(ICommandService).executeCommand('univer.command.undo')
    expect(workbook(c).getSheets().map((s) => s.getName())).toEqual(['Sheet1'])
    expect(c.service.list('book')).toEqual([])
  }, 60_000)

  it('the returns formulas give the hand figures on hand cash flows: 100 in, 250 out after 5 years → 20.11% IRR, 2.5x', async () => {
    const c = setup(false)
    const m = await lbo(c)
    const sheet = c.engine.univerAPI.getWorkbook('book')!.getSheetBySheetId(m.sheet.id)!
    const flows = [-100, 0, 0, 0, 0, 250]
    flows.forEach((f, p) => sheet.getRange(m.rows.flows, m.timeline.columns[p]).setValue(f))
    await c.settle()
    const irrPeriods = num(c, m.sheet.id, m.rows.irrPeriods, m.valueColumn)
    const irr = num(c, m.sheet.id, m.rows.irr, m.valueColumn)
    expect(irrPeriods).toBeCloseTo(2.5 ** (1 / 5) - 1, 10)
    expect(irrPeriods).toBeCloseTo(0.2011, 4)
    // XIRR on the dates (2025-12-31 → 2030-12-31: 1,826 days, a leap year in between).
    expect(irr).toBeCloseTo(2.5 ** (365 / 1826) - 1, 7)
    expect(await c.engine.evaluate('=XIRR({-100,250},{46022,47848})')).toBeCloseTo(irr, 9)
  }, 30_000)

  it('linked to a three-statement model, quarterly: operations from its rows, integrity clean', async () => {
    const c = setup(false)
    const options = defaultThreeStatement(new Date(2026, 5, 1))
    options.unitId = 'book'
    const ts = await buildThreeStatement(c.engine.univerAPI, options, { checks: null })
    await c.settle()
    const m = await lbo(c, (o) => { o.source = { kind: 'linked', model: linkedModelOf(ts) } })
    expect(errorsIn(c, m.sheet.id)).toEqual([])
    const book = workbook(c)
    const tsValue = (key: string, p: number) => book.getSheetBySheetId(ts.sheets.is.id)!.getCellRaw(ts.rows.is[key], ts.timeline.columns[p])!.v as number
    // Entry EBITDA is the model's last actual year.
    expect(num(c, m.sheet.id, m.rows.entryEbitda, m.valueColumn)).toBe(tsValue('ebitda', 1))
    for (let p = 2; p < 7; p++) expect(num(c, m.sheet.id, m.rows.ebitda, m.timeline.columns[p])).toBe(tsValue('ebitda', p))
    expect(findings(c)).toEqual([])
    expect(num(c, m.sheet.id, m.rows.suCheck, m.valueColumn)).toBe(0)
  }, 60_000)

  it('quarterly standalone: rates per period, exit after the last quarter', async () => {
    const c = setup(false)
    const m = await lbo(c, (o) => {
      o.source = { kind: 'standalone', firstPeriodStart: '2025-01-01', periodicity: 'quarter', fiscalYearEndMonth: 12, holdPeriods: 12 }
      o.operations = { ...o.operations, revenue: 125, ebitda: 25 }
    })
    expect(errorsIn(c, m.sheet.id)).toEqual([])
    expect(num(c, m.sheet.id, m.rows.perYear, m.valueColumn)).toBe(4)
    // LTM EBITDA is the base quarter × 4 for the leverage; interest a quarter = opening × rate ÷ 4.
    expect(num(c, m.sheet.id, m.rows.debt0Interest, m.timeline.columns[1])).toBeCloseTo(num(c, m.sheet.id, m.rows.source0, m.valueColumn) * 0.075 / 4, 9)
    expect(findings(c)).toEqual([])
  }, 60_000)
})
