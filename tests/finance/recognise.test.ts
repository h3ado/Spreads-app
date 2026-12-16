import type { Injector, IWorkbookData } from '@univerjs/presets'
import { IUndoRedoService, IUniverInstanceService } from '@univerjs/presets'
import { IDefinedNamesService } from '@univerjs/engine-formula'
import { readFileSync } from 'node:fs'
import { join } from 'node:path'
import { afterEach, describe, expect, it } from 'vitest'
import { runIntegrity } from '../../src/finance/integrity/engine'
import { plainWorkbook } from '../../src/finance/integrity/plain'
import { readIntegrityView } from '../../src/finance/integrity/view'
import { applyRecognition, recogniseWorkbook } from '../../src/finance/recognise/apply'
import { detectTimelineAt, detectTimelines, recogniseModel, statedYearEnd } from '../../src/finance/recognise/detect'
import { NAME_COMMENT, plannedNames, reportCells, validDefinedName } from '../../src/finance/recognise/plan'
import { listTimelines, setTimelineService } from '../../src/finance/timeline/api'
import { setTimelines } from '../../src/finance/timeline/functions'
import { TimelineService } from '../../src/finance/timeline/service'
import { decodeFile, FileReport } from '../../src/io'
import { createHeadlessEngine, type HeadlessEngine } from '../parity/engine'

const MODELS = join(__dirname, '..', 'fixtures', 'models')

interface Ctx { engine: HeadlessEngine; injector: Injector; timelines: TimelineService }
let ctx: Ctx | null = null
afterEach(() => {
  ctx?.timelines.dispose()
  ctx?.engine.dispose()
  ctx = null
  setTimelineService(null)
  setTimelines({})
})

/** Opens a fixture .xlsx as the app does (import, then a workbook that calculates). */
async function open(file: string): Promise<Ctx> {
  const decoded = await decodeFile(file, new Uint8Array(readFileSync(join(MODELS, file))), { report: new FileReport() }) as IWorkbookData
  const engine = createHeadlessEngine({ workbook: { ...decoded, id: 'book' } })
  const injector = (engine.univerAPI as unknown as { _injector: Injector })._injector
  injector.get(IUniverInstanceService).focusUnit('book')
  const timelines = new TimelineService(injector)
  setTimelineService(timelines)
  timelines.store.subscribe(() => setTimelines(timelines.all()))
  engine.univerAPI.getFormula().executeCalculation()
  await engine.univerAPI.getFormula().onCalculationResultApplied()
  ctx = { engine, injector, timelines }
  return ctx
}

const names = (injector: Injector) => Object.values((injector.get(IDefinedNamesService).getDefinedNameMap('book') ?? {}) as Record<string, { name: string; formulaOrRefString: string; comment?: string }>)
const choiceOf = (r: ReturnType<typeof recogniseWorkbook>, extra: { colourInputs?: boolean; report?: boolean } = {}) => ({ timelines: r.timelines, blocks: r.blocks, lines: r.lines, scalarInputs: r.scalarInputs, colourInputs: extra.colourInputs ?? false, report: extra.report ?? true })

describe('recognise model structure: three-statement model, 2019A–2028E', () => {
  it('finds one adoptable yearly timeline per sheet with the A/E split', async () => {
    const { engine } = await open('three-statement.xlsx')
    const r = recogniseWorkbook(engine.univerAPI, 'book')
    expect(r.timelines.map((t) => [t.sheetName, t.headerRow, t.columns[0], t.count, t.periodicity, t.firstPeriodStart, t.fiscalYearEndMonth, t.actualsThrough, t.flagSource])).toEqual([
      ['Assumptions', 3, 1, 10, 'year', '2019-01-01', 12, '2023-12-31', 'suffix'],
      ['IS', 3, 1, 10, 'year', '2019-01-01', 12, '2023-12-31', 'suffix'],
      ['BS', 3, 1, 10, 'year', '2019-01-01', 12, '2023-12-31', 'suffix'],
      ['CF', 3, 1, 10, 'year', '2019-01-01', 12, '2023-12-31', 'suffix'],
    ])
    expect(r.timelines.every((t) => t.adoptable && t.confidence >= 0.9)).toBe(true)
    expect(r.timelines.map((t) => t.name)).toEqual(['Assumptions', 'IS', 'BS', 'CF'])
  })

  it('finds the statement blocks, subtotals, key lines, scalar inputs and the checks they enable', async () => {
    const { engine } = await open('three-statement.xlsx')
    const r = recogniseWorkbook(engine.univerAPI, 'book')
    expect(r.blocks.map((b) => [b.name, b.kind, b.area.startRow, b.area.endRow, b.area.endColumn])).toEqual([
      ['MDL_IS', 'income', 3, 19, 10],
      ['MDL_BS', 'balance', 3, 18, 10],
      ['MDL_CF', 'cashflow', 3, 19, 10],
    ])
    expect(r.blocks.find((b) => b.kind === 'balance')!.subtotals.map((s) => s.label)).toEqual(['Total assets', 'Total liabilities', 'Total equity'])
    expect(r.blocks.find((b) => b.kind === 'cashflow')!.subtotals.map((s) => s.label)).toEqual(['Cash from operating activities'])
    expect(r.lines.map((l) => l.name)).toEqual(['MDL_Revenue', 'MDL_COGS', 'MDL_GrossProfit', 'MDL_EBITDA', 'MDL_EBIT', 'MDL_NetIncome', 'MDL_Cash', 'MDL_TotalAssets', 'MDL_TotalLiabilities', 'MDL_TotalEquity', 'MDL_TotalLiabEquity', 'MDL_EndingCash'])
    expect(r.scalarInputs.map((s) => [s.name, s.value])).toContainEqual(['MDL_Tax_rate', 0.25])
    expect(r.scalarInputs).toHaveLength(8)
    expect(r.checks).toEqual({ balance: true, cash: true, forecastColumns: true })
  })

  it('counts inputs per sheet and reports where the colour convention is broken', async () => {
    const { engine } = await open('three-statement.xlsx')
    const r = recogniseWorkbook(engine.univerAPI, 'book')
    expect(r.inputs.map((s) => [s.sheetName, s.inputs, s.blueInputs])).toEqual([['Assumptions', 13, 12], ['IS', 20, 20], ['BS', 7, 7], ['CF', 6, 6]])
    expect(r.convention).toMatchObject({ inputsBlue: true, linksGreen: true })
    // The black tax rate (Assumptions!B13) and the blue gross profit formula (IS!F8).
    const sheetOf = (id: string) => engine.univerAPI.getActiveWorkbook()!.getSheetBySheetId(id)!.getSheetName()
    expect(r.colourIssues.map((c) => [c.kind, sheetOf(c.sheetId), c.row, c.column])).toEqual([['input-not-blue', 'Assumptions', 12, 1], ['formula-blue', 'IS', 7, 5]])
  })

  it('applies as ONE undo step: timelines over the own headers, MDL_ names, the Model Map; undo removes it all', async () => {
    const { engine, injector } = await open('three-statement.xlsx')
    const header = () => engine.univerAPI.getActiveWorkbook()!.getSheetByName('IS')!.getRange('A4:K4').getValues()
    const before = JSON.stringify(header())
    const sheetsBefore = engine.univerAPI.getActiveWorkbook()!.getSheets().length
    const r = recogniseWorkbook(engine.univerAPI, 'book')
    const undo = injector.get(IUndoRedoService)
    const result = await applyRecognition(engine.univerAPI, 'book', r, choiceOf(r))
    expect(result.timelines).toEqual(['Assumptions', 'IS', 'BS', 'CF'])
    expect(listTimelines('book').every((t) => t.adopted)).toBe(true)
    // The model's own header is untouched (no 7-row timeline block written).
    expect(JSON.stringify(header())).toBe(before)
    expect(names(injector).find((n) => n.name === 'MDL_TotalAssets')).toMatchObject({ formulaOrRefString: 'BS!$B$9:$K$9', comment: NAME_COMMENT })
    expect(names(injector).find((n) => n.name === 'MDL_Tax_rate')?.formulaOrRefString).toBe('Assumptions!$B$13')
    const map = engine.univerAPI.getActiveWorkbook()!.getSheetByName('Model Map')!
    expect(map.getRange('A1').getValue()).toBe('Model Map: recognised structure')
    expect(engine.univerAPI.getActiveWorkbook()!.getSheets().length).toBe(sheetsBefore + 1)

    await engine.univerAPI.undo()
    expect(listTimelines('book')).toEqual([])
    expect(names(injector).filter((n) => n.name.startsWith('MDL_'))).toEqual([])
    expect(engine.univerAPI.getActiveWorkbook()!.getSheets().length).toBe(sheetsBefore)
    expect(undo.pitchTopUndoElement()).toBeFalsy()
  })

  it('integrity checks run on the recognised model: it balances, cash ties, and the typed forecast capex is found', async () => {
    const { engine, injector } = await open('three-statement.xlsx')
    const r = recogniseWorkbook(engine.univerAPI, 'book')
    await applyRecognition(engine.univerAPI, 'book', r, choiceOf(r, { report: false }))
    await engine.univerAPI.getFormula().onCalculationResultApplied()
    const view = readIntegrityView(injector, 'book')!
    // The adopted timelines reach the checks: forecast columns from the timeline, body from row 5.
    expect(view.timelines.map((t) => [t.name, t.headerRow, t.firstFreeRow, t.forecastColumns.length])).toContainEqual(['CF', 3, 4, 5])
    const findings = runIntegrity(view).findings
    expect(findings.map((f) => f.rule)).toEqual(['forecast-hardcode'])
    expect(findings[0].message).toContain('-15 is typed into forecast column K (2028E) of "Capital expenditure"')
    // Balance and cash checks really run: break the balance sheet and they report it.
    engine.univerAPI.getActiveWorkbook()!.getSheetByName('BS')!.getRange('B8').setValue(81)
    await engine.univerAPI.getFormula().onCalculationResultApplied()
    const broken = runIntegrity(readIntegrityView(injector, 'book')!).findings.map((f) => f.message)
    expect(broken.some((m) => /Total assets/i.test(m) && /liabilities and equity/i.test(m))).toBe(true)
  })

  it('"Apply input colouring" is an option: off leaves colours, on colours the inputs blue', async () => {
    const { engine } = await open('three-statement.xlsx')
    const colour = () => {
      const workbook = engine.univerAPI.getActiveWorkbook()!
      const raw = workbook.getSheetByName('Assumptions')!.getSheet().getCellRaw(12, 1)?.s
      const style = typeof raw === 'string' ? workbook.getWorkbook().getStyles().get(raw) : raw
      return String(style?.cl?.rgb ?? '')
    }
    const r = recogniseWorkbook(engine.univerAPI, 'book')
    await applyRecognition(engine.univerAPI, 'book', r, choiceOf(r, { report: false }))
    expect(colour().toLowerCase()).not.toBe('#0000ff')
    await engine.univerAPI.undo()
    const result = await applyRecognition(engine.univerAPI, 'book', r, choiceOf(r, { colourInputs: true, report: false }))
    expect(result.coloured).toBeGreaterThan(100)
    expect(colour().toLowerCase()).toBe('#0000ff')
  })

  it('a second run proposes no new timelines and replaces its own names', async () => {
    const { engine, injector } = await open('three-statement.xlsx')
    const r = recogniseWorkbook(engine.univerAPI, 'book')
    await applyRecognition(engine.univerAPI, 'book', r, choiceOf(r, { report: false }))
    const again = recogniseWorkbook(engine.univerAPI, 'book')
    expect(again.timelines).toEqual([])
    const result = await applyRecognition(engine.univerAPI, 'book', again, { ...choiceOf(again, { report: false }), lines: again.lines.filter((l) => l.name !== 'MDL_EBIT') })
    expect(result.skippedNames).toEqual([])
    expect(names(injector).some((n) => n.name === 'MDL_EBIT')).toBe(false)
    expect(names(injector).filter((n) => n.name === 'MDL_Revenue')).toHaveLength(1)
  })
})

describe('recognise model structure: monthly budget and DCF', () => {
  it('monthly budget: Jan-25 … Dec-25 (the FY total column left out), actuals Jan–Mar from the flag row, no colour convention', async () => {
    const { engine } = await open('monthly-budget.xlsx')
    const r = recogniseWorkbook(engine.univerAPI, 'book')
    expect(r.timelines).toHaveLength(1)
    expect(r.timelines[0]).toMatchObject({ sheetName: 'Budget 2025', name: 'Budget_2025', headerRow: 3, count: 12, periodicity: 'month', firstPeriodStart: '2025-01-01', fiscalYearEndMonth: 12, actualsThrough: '2025-03-31', flagSource: 'flag-row', flagRow: 4 })
    expect(r.timelines[0].columns).toEqual([1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12])
    expect(r.inputs[0]).toMatchObject({ inputs: 84, blueInputs: 0 })
    expect(r.convention.inputsBlue).toBe(false)
    expect(r.colourIssues).toEqual([])
    expect(r.blocks.map((b) => b.kind)).toEqual(['income'])
    expect(r.blocks[0].subtotals.map((s) => s.label)).toEqual(['Total revenue', 'Total expenses'])
    expect(r.lines.map((l) => [l.name, l.label])).toEqual([['MDL_Revenue', 'Total revenue'], ['MDL_NetIncome', 'Net income']])
  })

  it('DCF: FY2025–FY2029 with a June year end, scalar inputs, EV / equity value / value per share outputs, clean integrity', async () => {
    const { engine, injector } = await open('dcf.xlsx')
    const r = recogniseWorkbook(engine.univerAPI, 'book')
    expect(r.timelines[0]).toMatchObject({ count: 5, periodicity: 'year', firstPeriodStart: '2024-07-01', fiscalYearEndMonth: 6, flagSource: 'none' })
    expect(r.timelines[0].actualsThrough).toBeUndefined()
    const outputs = r.lines.filter((l) => l.kind === 'output')
    expect(outputs.map((l) => [l.name, l.area.startRow, l.area.startColumn])).toEqual([['MDL_EV', 31, 1], ['MDL_EquityValue', 33, 1], ['MDL_ValuePerShare', 35, 1]])
    expect(r.scalarInputs.map((s) => s.name)).toEqual(['MDL_WACC', 'MDL_Tax_rate', 'MDL_Terminal_growth_rate', 'MDL_D_A_pct_of_revenue', 'MDL_Capex_pct_of_revenue', 'MDL_Net_debt', 'MDL_Shares_outstanding'])
    expect(r.blocks.every((b) => b.kind === 'valuation')).toBe(true)
    await applyRecognition(engine.univerAPI, 'book', r, choiceOf(r))
    expect(names(injector).find((n) => n.name === 'MDL_EV')?.formulaOrRefString).toBe('DCF!$B$32')
    // The report shows the EV's value.
    const map = engine.univerAPI.getActiveWorkbook()!.getSheetByName('Model Map')!
    const rows = map.getRange('A1:E60').getValues()
    const ev = rows.find((row) => row[0] === 'MDL_EV')!
    expect(typeof ev[4]).toBe('number')
    expect(ev[4] as number).toBeGreaterThan(1000)
    expect(runIntegrity(readIntegrityView(injector, 'book')!).findings).toEqual([])
  })
})

describe('recognise model structure: pure rules', () => {
  it('reads quarters, half years and date headers; dates at month ends are period ends', () => {
    const view = plainWorkbook({
      sheets: {
        Q: { A2: 'Quarter', B2: 'Q1 2025', C2: 'Q2 2025', D2: 'Q3 2025', E2: 'Q4 2025', F2: 'Q1 2026' },
        H: { A1: 'Fiscal year ends 31 March', A3: 'Half', B3: 'H1 FY26', C3: 'H2 FY26', D3: 'H1 FY27' },
        D: { A1: 'Month ending', B1: { v: 45688, fmt: 'mmm-yy' }, C1: { v: 45716, fmt: 'mmm-yy' }, D1: { v: 45747, fmt: 'mmm-yy' } },
        Y: { A1: 'Year', B1: 2024, C1: 2025, D1: 2026, E1: 2027 },
      },
    })
    const [q, h, d, y] = detectTimelines(view)
    expect([q.periodicity, q.count, q.firstPeriodStart, q.columns[0]]).toEqual(['quarter', 5, '2025-01-01', 1])
    expect([h.periodicity, h.count, h.fiscalYearEndMonth, h.firstPeriodStart]).toEqual(['half', 3, 3, '2025-04-01'])
    expect([d.periodicity, d.count, d.firstPeriodStart]).toEqual(['month', 3, '2025-01-01'])
    expect([y.periodicity, y.count, y.firstPeriodStart, y.confidence < q.confidence]).toEqual(['year', 4, '2024-01-01', true])
  })

  it('a header starting in column A is found but cannot be adopted; a corrected row is read again', () => {
    const view = plainWorkbook({ sheets: { S: { A1: '2024A', B1: '2025E', C1: '2026E', A3: 'Revenue', B5: '2024A', C5: '2025E', D5: '2026E' } } })
    const [t] = detectTimelines(view)
    expect(t.headerRow).toBe(0)
    expect(t.adoptable).toBe(false)
    const again = detectTimelineAt(view, view.sheets[0], 4, { first: 1, last: 3 })
    expect(again).toMatchObject({ headerRow: 4, adoptable: true, actualsThrough: '2024-12-31' })
    expect(detectTimelineAt(view, view.sheets[0], 2, { first: 1, last: 3 })).toBeNull()
  })

  it('mixed A/F markers give no cut-off; a stated year end is read', () => {
    const view = plainWorkbook({ sheets: { S: { B1: '2024A', C1: '2025E', D1: '2026A' } } })
    const [t] = detectTimelines(view)
    expect(t.actualsThrough).toBeUndefined()
    expect(t.reasons.join(' ')).toMatch(/mixed/)
    expect(statedYearEnd('Fiscal year ends 30 June')).toBe(6)
    expect(statedYearEnd('FYE September')).toBe(9)
    expect(statedYearEnd('Year ending 31 March 2025')).toBe(3)
    expect(statedYearEnd('Revenue')).toBeNull()
  })

  it('names are valid Excel names, unique, and the report lists inconsistencies', () => {
    const view = plainWorkbook({
      sheets: {
        'P and L': { B1: '2024A', C1: '2025E', D1: '2026E', A2: 'Revenue', B2: 100, C2: '=B2*(1+$B$5)', D2: '=C2*(1+$B$5)', A3: 'Costs', B3: 50, C3: '=C2*0.5', D3: '=D2*0.5', A4: 'Net income', B4: '=B2-B3', C4: '=C2-C3', D4: '=D2-D3', A5: 'Growth %', B5: 0.1 },
      },
    })
    const r = recogniseModel(view)
    expect(r.lines.map((l) => l.name)).toEqual(['MDL_Revenue', 'MDL_NetIncome'])
    expect(r.scalarInputs.map((s) => s.name)).toEqual(['MDL_Growth_pct'])
    const planned = plannedNames({ timelines: r.timelines, blocks: r.blocks, lines: r.lines, scalarInputs: r.scalarInputs, colourInputs: false, report: true }, () => 'P and L')
    expect(planned.map((n) => n.ref)).toEqual(["'P and L'!$B$2:$D$2", "'P and L'!$B$4:$D$4", "'P and L'!$B$5"])
    expect(planned.every((n) => validDefinedName(n.name))).toBe(true)
    expect(validDefinedName('AB12')).toBe(false)
    expect(validDefinedName('MDL_1x')).toBe(true)
    const { cells } = reportCells({ recognition: r, choice: { timelines: r.timelines, blocks: [], lines: r.lines, scalarInputs: [], colourInputs: false, report: true }, sheetName: () => 'P and L', when: '2026-12-16 10:00' })
    const text = Object.values(cells).flatMap((row) => Object.values(row).map((c) => String(c.v)))
    expect(text).toContain('Model Map: recognised structure')
    expect(text).toContain('No colour convention found (0% of inputs are blue).')
  })
})
