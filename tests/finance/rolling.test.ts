import type { Injector, IWorkbookData, Workbook } from '@univerjs/presets'
import { ICommandService, IUniverInstanceService } from '@univerjs/presets'
import { afterEach, describe, expect, it } from 'vitest'
import { runIntegrity } from '../../src/finance/integrity/engine'
import { readIntegrityView } from '../../src/finance/integrity/view'
import { accuracyPoints, ape, growthPattern, mape, readSettings, trailingGrowth } from '../../src/finance/rolling/model'
import { RollingService } from '../../src/finance/rolling/service'
import { getTimeline, setTimelineService } from '../../src/finance/timeline/api'
import { setTimelines } from '../../src/finance/timeline/functions'
import { TimelineService } from '../../src/finance/timeline/service'
import { decodeFile, encodeFile, FileReport } from '../../src/io'
import { createHeadlessEngine, type HeadlessEngine } from '../parity/engine'

describe('rolling forecast: pure rules', () => {
  it('recognises growth formulas and their driver', () => {
    expect(growthPattern('=D10*(1+E9)', 'D10')).toEqual({ driver: 'E9', kind: 'ref' })
    expect(growthPattern('= (1 + $B$3) * D10', 'D10')).toEqual({ driver: '$B$3', kind: 'ref' })
    expect(growthPattern('=D10*(1+Growth)', 'D10')).toEqual({ driver: 'Growth', kind: 'name' })
    expect(growthPattern("=D10*(1+'My inputs'!E5)", 'D10')).toEqual({ driver: "'My inputs'!E5", kind: 'ref' })
    expect(growthPattern('=C10*(1+E9)', 'D10')).toBeNull()
    expect(growthPattern('=D10*(1+E9)+5', 'D10')).toBeNull()
    expect(growthPattern('=D10*1.02', 'D10')).toBeNull()
  })

  it('trailing growth: compound when both ends are positive, else mean of the changes', () => {
    expect(trailingGrowth([100, 110, 121], 2)).toBeCloseTo(0.1, 10)
    expect(trailingGrowth([100, 121], 2)).toBeNull()
    expect(trailingGrowth([-100, -50, -25], 2)).toBeCloseTo((-0.5 + -0.5) / 2, 10)
    expect(trailingGrowth([0, 10, 20], 2)).toBeCloseTo(1, 10)
  })

  it('APE, MAPE and the archive’s forecast points', () => {
    expect(ape(100, 90)).toBeCloseTo(0.1)
    expect(ape(0, 5)).toBeNull()
    expect(mape([{ actual: 100, forecast: 90 }, { actual: 200, forecast: 220 }, { actual: 0, forecast: 1 }])).toBeCloseTo(0.1)
    const base = { closed: '', sheet: 'M', line: 'Rev', end: '', formula: '' }
    const points = accuracyPoints([
      { ...base, sheetRow: 3, roll: 1, captured: 'r1', period: 5, lead: 2, forecast: 90 },
      { ...base, sheetRow: 4, roll: 2, captured: 'r2', period: 5, lead: 1, forecast: 95 },
      { ...base, sheetRow: 5, roll: 1, captured: 'r1', period: 4, lead: 1, forecast: 80 },
      { ...base, sheetRow: 6, roll: 2, captured: 'r2', period: 6, lead: 2, forecast: 99 },
    ])
    expect(points.map((p) => [p.period, p.forecast, p.forecastAsOf, p.first, p.firstAsOf])).toEqual([[5, 95, 'r2', 90, 'r1'], [4, 80, 'r1', 80, 'r1']])
    expect(readSettings({ keepForecast: 9, rolls: [{ n: 1, at: 5, period: 3, periodEnd: '2027-04-30' }, { n: 'x' }] }, 'timeline:abc')).toMatchObject({ keepForecast: 9, rolls: [{ n: 1 }] })
    expect(readSettings({}, 'nope')).toBeNull()
  })
})

const BOOK = { id: 'book', sheetOrder: ['s1', 's2'], sheets: { s1: { id: 's1', name: 'Model', rowCount: 60, columnCount: 20 }, s2: { id: 's2', name: 'Actuals', rowCount: 40, columnCount: 10 } } } as Partial<IWorkbookData>
const L = 'ABCDEFGHIJKLMNOPQRSTUVWXYZ'

interface Ctx { engine: HeadlessEngine; injector: Injector; timelines: TimelineService; rolling: RollingService }

async function setup(): Promise<Ctx> {
  const engine = createHeadlessEngine({ workbook: structuredClone(BOOK) })
  const injector = (engine.univerAPI as unknown as { _injector: Injector })._injector
  injector.get(IUniverInstanceService).focusUnit('book')
  const timelines = new TimelineService(injector)
  setTimelineService(timelines)
  timelines.store.subscribe(() => setTimelines(timelines.all()))
  let clock = Date.UTC(2027, 3, 2, 9)
  const rolling = new RollingService(injector, engine.univerAPI, { now: () => (clock += 30 * 86_400_000) })
  await timelines.insert('book', { name: 'Main', sheetId: 's1', anchor: { row: 0, column: 0 }, firstPeriodStart: '2027-01-01', periodicity: 'month', count: 12, fiscalYearEndMonth: 12, actualsThrough: '2027-03-31' })
  const cells: Record<string, string | number> = { A9: 'Revenue growth', A10: 'Revenue', A11: 'COGS', A12: 'Gross profit', A13: 'Opex' }
  const actual = { 10: [1000, 1020, 1050], 11: [400, 410, 420], 13: [300, 300, 305] } as Record<number, number[]>
  for (let c = 1; c <= 12; c++) {
    const col = L[c]
    const prev = L[c - 1]
    cells[`${col}9`] = 0.02
    if (c <= 3) {
      cells[`${col}10`] = actual[10][c - 1]
      cells[`${col}11`] = actual[11][c - 1]
      cells[`${col}13`] = actual[13][c - 1]
    } else {
      cells[`${col}10`] = `=${prev}10*(1+${col}9)`
      cells[`${col}11`] = `=${col}10*0.4`
      cells[`${col}13`] = `=${prev}13`
    }
    cells[`${col}12`] = `=${col}10-${col}11`
  }
  // Closing actuals for April on another sheet, as a bank/ledger query would leave them.
  Object.assign(cells, {})
  await engine.set(cells)
  engine.univerAPI.getActiveWorkbook()!.getSheetBySheetId('s2')!.getRange('A1:B4').setValues([['Line', 'Apr'], ['revenue', 1100], ['COGS', 450], ['Opex', 310]])
  await engine.univerAPI.getFormula().onCalculationResultApplied()
  return { engine, injector, timelines, rolling }
}

const fSheet = (engine: HeadlessEngine) => engine.univerAPI.getActiveWorkbook()!.getSheetBySheetId('s1')!
const formula = (engine: HeadlessEngine, a1: string) => fSheet(engine).getRange(a1).getFormula()
const value = (engine: HeadlessEngine, a1: string) => fSheet(engine).getRange(a1).getValue()
const settle = (engine: HeadlessEngine) => engine.univerAPI.getFormula().onCalculationResultApplied()

describe('rolling forecast (real engine): a 12-month model rolled 3 times', () => {
  let ctx: Ctx | null = null
  afterEach(() => {
    ctx?.rolling.dispose()
    ctx?.timelines.dispose()
    ctx?.engine.dispose()
    ctx = null
    setTimelineService(null)
    setTimelines({})
  })

  it('replaces forecasts with actuals, archives them, moves the split and keeps the horizon; integrity stays clean', async () => {
    ctx = await setup()
    const { engine, rolling, injector } = ctx
    const findingsBefore = runIntegrity(readIntegrityView(injector, 'book')!).findings.map((f) => f.rule)
    const range = { kind: 'range' as const, sheetId: 's2', labels: { startRow: 1, endRow: 3, startColumn: 0, endColumn: 0 }, values: { startRow: 1, endRow: 3, startColumn: 1, endColumn: 1 } }
    const preview = rolling.preview('book', { source: range })
    expect(preview).toMatchObject({ period: 3, periodEnd: '2027-04-30', forecastPeriods: 9, keepForecast: 9, extend: true, unusedSource: [] })
    expect(preview.lines.map((l) => [l.label, Math.round(l.forecast! * 1e6) / 1e6, l.actual, l.how])).toEqual([['Revenue', 1071, 1100, 'normalised'], ['COGS', 428.4, 450, 'exact'], ['Opex', 305, 310, 'exact']])
    expect(preview.lines[0].formula).toBe('=D10*(1+E9)')

    const first = await rolling.rollForward('book', { source: range })
    await settle(engine)
    expect(first.replaced).toBe(3)
    // E is now actual: typed values, blue; the derived line keeps its formula.
    expect(formula(engine, 'E10')).toBe('')
    expect(value(engine, 'E10')).toBe(1100)
    const book = injector.get(IUniverInstanceService).getUnit<Workbook>('book')!
    expect(book.getStyles().getStyleByCell(book.getSheetBySheetId('s1')!.getCellRaw(9, 4))?.cl?.rgb).toBe('#0000FF')
    expect(formula(engine, 'E12')).toBe('=E10-E11')
    expect(value(engine, 'E12')).toBe(650)
    expect(value(engine, 'F10')).toBeCloseTo(1122, 6)
    // The split moved and a 13th period was added, filled from the 12th.
    let t = getTimeline('book', 'Main')!
    expect(t.timeline.count).toBe(13)
    expect(t.timeline.actualsThrough).toBe('2027-04-30')
    expect(t.forecastColumns).toHaveLength(9)
    expect(formula(engine, 'N10')).toBe('=M10*(1+N9)')
    expect(formula(engine, 'N11')).toBe('=N10*0.4')
    expect(formula(engine, 'N12')).toBe('=N10-N11')
    expect(formula(engine, 'N13')).toBe('=M13')
    expect(value(engine, 'N9')).toBe(0.02)
    expect(value(engine, 'N7')).toBe('F')
    // The archive: hidden, 3 lines × 9 forecast periods, lead 1 with the formula and a live actual.
    const archiveId = first.archiveSheetId
    const archive = engine.univerAPI.getActiveWorkbook()!.getSheetBySheetId(archiveId)!
    expect(archive.isSheetHidden()).toBe(true)
    let rows = rolling.archiveRows('book', t.timeline.id)
    expect(rows).toHaveLength(27)
    const lead1 = rows.filter((r) => r.lead === 1)
    expect(lead1.map((r) => [r.line, r.period, Math.round(r.forecast! * 1e6) / 1e6, r.formula])).toEqual([['Revenue', 4, 1071, '=D10*(1+E9)'], ['COGS', 4, 428.4, '=E10*0.4'], ['Opex', 4, 305, '=D13']])
    expect(archive.getRange(lead1[0].sheetRow, 10).getFormula()).toBe('=Model!E10')
    expect(archive.getRange(lead1[0].sheetRow, 10).getValue()).toBe(1100)
    expect(runIntegrity(readIntegrityView(injector, 'book')!).findings.filter((f) => f.rule === 'forecast-hardcode')).toEqual([])

    // Two more months, from pasted pairs.
    await rolling.rollForward('book', { source: { kind: 'pairs', pairs: [{ label: 'Revenue', value: 1150 }, { label: 'COGS', value: 470 }, { label: 'Opex', value: 320 }] } })
    await rolling.rollForward('book', { source: { kind: 'pairs', pairs: [{ label: 'Revenue', value: 1210 }, { label: 'COGS', value: 480 }, { label: 'Opex', value: 320 }] } })
    await settle(engine)
    t = getTimeline('book', 'Main')!
    expect(t.timeline.count).toBe(15)
    expect(t.timeline.actualsThrough).toBe('2027-06-30')
    expect(t.actualColumns).toHaveLength(6)
    expect(t.forecastColumns).toHaveLength(9)
    expect(['E10', 'F10', 'G10'].map((a) => value(engine, a))).toEqual([1100, 1150, 1210])
    expect(['E10', 'F10', 'G10', 'G11', 'G13'].map((a) => formula(engine, a))).toEqual(['', '', '', '', ''])
    expect(formula(engine, 'H10')).toBe('=G10*(1+H9)')
    expect(value(engine, 'H10')).toBeCloseTo(1210 * 1.02, 6)
    expect(formula(engine, 'P10')).toBe('=O10*(1+P9)')
    expect(formula(engine, 'P13')).toBe('=O13')
    expect(value(engine, 'P7')).toBe('F')
    rows = rolling.archiveRows('book', t.timeline.id)
    expect(rows).toHaveLength(81)
    expect(rows.filter((r) => r.lead === 1).map((r) => `${r.line}@${r.period}=${Math.round(r.forecast! * 1e6) / 1e6}`)).toEqual([
      'Revenue@4=1071', 'COGS@4=428.4', 'Opex@4=305',
      'Revenue@5=1122', 'COGS@5=448.8', 'Opex@5=310',
      'Revenue@6=1173', 'COGS@6=469.2', 'Opex@6=320',
    ])
    expect(rolling.settings('book', t.timeline.id)!.rolls.map((r) => [r.n, r.periodEnd, r.extended])).toEqual([[1, '2027-04-30', true], [2, '2027-05-31', true], [3, '2027-06-30', true]])
    expect(runIntegrity(readIntegrityView(injector, 'book')!).findings.filter((f) => f.rule === 'forecast-hardcode')).toEqual([])

    // Forecast vs actual: per line and period, MAPE per line, favourable by line type.
    const report = await rolling.buildReport('book')
    await settle(engine)
    expect(report).toMatchObject({ lines: 3, points: 9 })
    const sheet = engine.univerAPI.getActiveWorkbook()!.getSheetBySheetId(report.sheetId)!
    const summary = sheet.getRange(4, 0, 3, 5).getValues()
    expect(summary.map((r) => r[0])).toEqual(['Revenue', 'COGS', 'Opex'])
    const revenueApe = [(1100 - 1071) / 1100, (1150 - 1122) / 1150, (1210 - 1173) / 1210]
    expect(summary[0][2]).toBe(3)
    expect(summary[0][3] as number).toBeCloseTo(revenueApe.reduce((a, b) => a + b) / 3, 10)
    expect(summary[0][4] as number).toBeCloseTo((29 + 28 + 37) / 3, 10)
    const detail = sheet.getRange(10, 0, 9, 11).getValues()
    expect(detail[0].slice(0, 2)).toEqual(['Revenue', 4])
    expect(detail[0][4]).toBe(1071)
    expect(detail[0][7]).toBe(1100)
    expect(detail[0][8]).toBe(29)
    expect(detail[0][10]).toBe('▲ Favourable')
    expect(detail[3][0]).toBe('COGS')
    expect(detail[3][10]).toBe('▼ Unfavourable')
    // What was forecast when: May's first forecast was captured at the first roll (two ahead).
    expect(detail[1][5]).toBe(1071 * 1.02)
    // The archive and the report add no integrity findings.
    expect(runIntegrity(readIntegrityView(injector, 'book')!).findings.map((f) => `${f.rule}: ${f.message}`)).toHaveLength(findingsBefore.length)

    // Driver hint: Revenue grows by H9; the trailing 3-month actual growth is proposed, not applied.
    const proposals = rolling.driverProposals('book', { periods: 3 })
    expect(proposals).toHaveLength(1)
    expect(proposals[0]).toMatchObject({ line: 'Revenue', driver: 'Model!H9', current: 0.02, suggested: Math.round((((1210 / 1050) ** (1 / 3)) - 1) * 10_000) / 10_000 })
    expect(value(engine, 'H9')).toBe(0.02)
    await rolling.applyProposals('book', proposals)
    await settle(engine)
    expect(value(engine, 'H9')).toBe(proposals[0].suggested)
    await injector.get(ICommandService).executeCommand('univer.command.undo')
    expect(value(engine, 'H9')).toBe(0.02)
  })

  it('a roll is one undo step; not extending keeps the count; the settings survive .xlsx', async () => {
    ctx = await setup()
    const { engine, rolling, injector } = ctx
    const pairs = { kind: 'pairs' as const, pairs: [{ label: 'Revenue', value: 1100 }] }
    const result = await rolling.rollForward('book', { source: pairs, keepForecast: null })
    await settle(engine)
    expect(result.extend).toBe(false)
    expect(getTimeline('book')!.timeline.count).toBe(12)
    expect(getTimeline('book')!.forecastColumns).toHaveLength(8)
    expect(value(engine, 'E10')).toBe(1100)
    // Undo puts back the formula, the split and removes the archive.
    await injector.get(ICommandService).executeCommand('univer.command.undo')
    await settle(engine)
    expect(formula(engine, 'E10')).toBe('=D10*(1+E9)')
    expect(getTimeline('book')!.timeline.actualsThrough).toBe('2027-03-31')
    expect(engine.univerAPI.getActiveWorkbook()!.getSheetBySheetId(result.archiveSheetId)).toBeNull()
    expect(rolling.settings('book', getTimeline('book')!.timeline.id)).toBeNull()
    await injector.get(ICommandService).executeCommand('univer.command.redo')
    await rolling.rollForward('book', { source: { kind: 'pairs', pairs: [{ label: 'Revenue', value: 1150 }] } })
    expect(getTimeline('book')!.timeline.count).toBe(12)

    const report = new FileReport()
    const bytes = await encodeFile('xlsx', engine.snapshot(), { report })
    const decoded = await decodeFile('model.xlsx', bytes)
    const resource = decoded.resources!.find((r) => r.name === 'SHEET_FIN_ROLLING_PLUGIN')!
    const items = JSON.parse(resource.data).items
    const [settings] = Object.values(items) as Array<{ archiveSheetId: string; rolls: unknown[]; keepForecast: unknown }>
    expect(settings.rolls).toHaveLength(2)
    expect(settings.keepForecast).toBeNull()
    expect(decoded.sheets![settings.archiveSheetId]?.name).toBe('Forecast archive')
  })

  it('refuses a source that matches nothing and a timeline with no forecast left', async () => {
    ctx = await setup()
    const { rolling } = ctx
    await expect(rolling.rollForward('book', { source: { kind: 'pairs', pairs: [{ label: 'Headcount', value: 5 }] } })).rejects.toThrow(/None of the actuals match/)
    const t = getTimeline('book')!
    await ctx.timelines.update('book', t.timeline.id, { actualsThrough: '2027-12-31' })
    expect(() => rolling.preview('book', { source: { kind: 'pairs', pairs: [] } })).toThrow(/already Actual/)
  })
})

describe('rolling forecast: pasted actuals', () => {
  it('reads label / number lines in the usual shapes', async () => {
    const { parsePastedActuals } = await import('../../src/finance/rolling/model')
    expect(parsePastedActuals('Revenue\t1,100\nCOGS; (450)\nOpex,310\nNotes\n"Other income"\t-12.5\nTotal   $2,000')).toEqual([
      { label: 'Revenue', value: 1100 }, { label: 'COGS', value: -450 }, { label: 'Opex', value: 310 }, { label: 'Other income', value: -12.5 }, { label: 'Total', value: 2000 },
    ])
  })
})
