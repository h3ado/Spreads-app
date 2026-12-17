import type { Injector, IWorkbookData } from '@univerjs/presets'
import { ICommandService, IUniverInstanceService } from '@univerjs/presets'
import { IDefinedNamesService } from '@univerjs/engine-formula'
import { afterEach, describe, expect, it } from 'vitest'
import { getTimeline, setTimelineService } from '../../src/finance/timeline/api'
import { setTimelines } from '../../src/finance/timeline/functions'
import { HEADER_HEIGHT, headerCells, headerNames } from '../../src/finance/timeline/header'
import { readTimeline, type Timeline, type TimelineInput, timelineForCell, TIMELINE_RESOURCE } from '../../src/finance/timeline/model'
import {
  addMonths, computePeriods, dayOf, equivalentCount, fiscalQuarterOf, fiscalYearOf, isoOf, type PeriodSpec, periodIndexAt, periodProblem, serialOf,
} from '../../src/finance/timeline/periods'
import { TimelineService } from '../../src/finance/timeline/service'
import { decodeFile, encodeFile, FileReport } from '../../src/io'
import { type LintCell, type LintContext, lintFormula } from '../../src/lint/engine'
import { lintContextFor } from '../../src/lint/context'
import { createHeadlessEngine, type HeadlessEngine } from '../parity/engine'

const iso = (spec: PeriodSpec) => computePeriods(spec).map((p) => `${isoOf(p.start)}..${isoOf(p.end)}`)

describe('period maths', () => {
  const quarters: PeriodSpec = { firstPeriodStart: '2024-07-01', periodicity: 'quarter', count: 8, fiscalYearEndMonth: 6 }

  it('quarters on a June fiscal year', () => {
    const periods = computePeriods(quarters)
    expect(iso(quarters).slice(0, 4)).toEqual(['2024-07-01..2024-09-30', '2024-10-01..2024-12-31', '2025-01-01..2025-03-31', '2025-04-01..2025-06-30'])
    expect(periods.map((p) => p.days)).toEqual([92, 92, 90, 91, 92, 92, 90, 91])
    expect(periods.map((p) => p.fiscalYear)).toEqual([2025, 2025, 2025, 2025, 2026, 2026, 2026, 2026])
    expect(periods.map((p) => p.fiscalQuarter)).toEqual([1, 2, 3, 4, 1, 2, 3, 4])
    expect(periods.map((p) => p.firstOfFiscalYear)).toEqual([true, false, false, false, true, false, false, false])
    expect(periods.map((p) => p.lastOfFiscalYear)).toEqual([false, false, false, true, false, false, false, true])
    expect(periods.map((p) => [p.calendarYear, p.calendarQuarter, p.calendarMonth])[2]).toEqual([2025, 1, 3])
    expect(periods.every((p) => !p.actual && !p.stub)).toBe(true)
    expect(periods.map((p) => p.index)).toEqual([1, 2, 3, 4, 5, 6, 7, 8])
  })

  it('months across leap years, on a December year', () => {
    const periods = computePeriods({ firstPeriodStart: '2023-12-01', periodicity: 'month', count: 15, fiscalYearEndMonth: 12 })
    expect(periods[2]).toMatchObject({ days: 29, fiscalYear: 2024, fiscalQuarter: 1, calendarMonth: 2 })
    expect(periods[14]).toMatchObject({ days: 28, fiscalYear: 2025, calendarMonth: 2 })
    expect(periods[0]).toMatchObject({ fiscalYear: 2023, lastOfFiscalYear: true, firstOfFiscalYear: false })
    expect(periods[1]).toMatchObject({ firstOfFiscalYear: true })
    expect(periods.reduce((sum, p) => sum + p.days, 0)).toBe(dayOf('2025-03-01')! - dayOf('2023-12-01')!)
  })

  it('half years on a September year and years on December', () => {
    const halves = computePeriods({ firstPeriodStart: '2023-10-01', periodicity: 'half', count: 2, fiscalYearEndMonth: 9 })
    expect(halves.map((p) => [isoOf(p.end), p.days, p.fiscalYear, p.fiscalQuarter])).toEqual([['2024-03-31', 183, 2024, 2], ['2024-09-30', 183, 2024, 4]])
    expect(halves.map((p) => [p.firstOfFiscalYear, p.lastOfFiscalYear])).toEqual([[true, false], [false, true]])
    const years = computePeriods({ firstPeriodStart: '2024-01-01', periodicity: 'year', count: 3, fiscalYearEndMonth: 12 })
    expect(years.map((p) => p.days)).toEqual([366, 365, 365])
    expect(years.every((p) => p.firstOfFiscalYear && p.lastOfFiscalYear && p.fiscalQuarter === 4)).toBe(true)
  })

  it('fiscal year and quarter of a day', () => {
    expect(fiscalYearOf(dayOf('2025-06-30')!, 6)).toBe(2025)
    expect(fiscalYearOf(dayOf('2025-07-01')!, 6)).toBe(2026)
    expect(fiscalYearOf(dayOf('2025-09-30')!, 9)).toBe(2025)
    expect(fiscalYearOf(dayOf('2025-10-01')!, 9)).toBe(2026)
    expect(fiscalYearOf(dayOf('2025-12-31')!, 12)).toBe(2025)
    expect(fiscalQuarterOf(dayOf('2025-07-15')!, 6)).toBe(1)
    expect(fiscalQuarterOf(dayOf('2025-06-15')!, 6)).toBe(4)
    expect(fiscalQuarterOf(dayOf('2025-10-15')!, 9)).toBe(1)
    expect(fiscalQuarterOf(dayOf('2025-02-15')!, 12)).toBe(1)
  })

  it('month ends clamp and do not drift', () => {
    const start = dayOf('2024-01-31')!
    expect([1, 2, 3, 13].map((n) => isoOf(addMonths(start, n)))).toEqual(['2024-02-29', '2024-03-31', '2024-04-30', '2025-02-28'])
    expect(iso({ firstPeriodStart: '2024-01-31', periodicity: 'month', count: 3, fiscalYearEndMonth: 12 })).toEqual(['2024-01-31..2024-02-28', '2024-02-29..2024-03-30', '2024-03-31..2024-04-29'])
  })

  it('stubs shorten the first and last periods', () => {
    const periods = computePeriods({ ...quarters, stubStart: '2024-08-15', stubEnd: '2026-05-15' })
    expect(periods[0]).toMatchObject({ days: 47, stub: true, firstOfFiscalYear: false, fiscalYear: 2025 })
    expect(isoOf(periods[0].start)).toBe('2024-08-15')
    expect(periods[7]).toMatchObject({ days: 45, stub: true, lastOfFiscalYear: false })
    expect(isoOf(periods[7].end)).toBe('2026-05-15')
    expect(periods.slice(1, 7).every((p) => !p.stub)).toBe(true)
  })

  it('actuals run through the cut-off; a period that ends later is forecast', () => {
    expect(computePeriods({ ...quarters, actualsThrough: '2024-12-31' }).map((p) => p.actual)).toEqual([true, true, false, false, false, false, false, false])
    expect(computePeriods({ ...quarters, actualsThrough: '2025-02-15' }).filter((p) => p.actual)).toHaveLength(2)
    expect(computePeriods({ ...quarters, actualsThrough: '2030-01-01' }).every((p) => p.actual)).toBe(true)
  })

  it('refuses stubs outside their period and bad dates', () => {
    expect(periodProblem({ ...quarters, stubStart: '2024-07-01' })).toMatch(/inside the first period/)
    expect(periodProblem({ ...quarters, stubStart: '2024-10-01' })).toMatch(/inside the first period/)
    expect(periodProblem({ ...quarters, stubEnd: '2026-06-30' })).toMatch(/inside the last period/)
    expect(periodProblem({ ...quarters, firstPeriodStart: '2024-02-30' })).toMatch(/not a date/)
    expect(periodProblem({ ...quarters, actualsThrough: 'soon' })).toMatch(/not a date/)
    expect(periodProblem(quarters)).toBeNull()
    expect(() => computePeriods({ ...quarters, count: 0 })).toThrow()
  })

  it('finds the period of a date, converts to Excel serials, rescales counts', () => {
    const periods = computePeriods(quarters)
    expect(periodIndexAt(periods, dayOf('2025-03-15')!)).toBe(2)
    expect(periodIndexAt(periods, dayOf('2024-06-30')!)).toBeNull()
    expect(periodIndexAt(periods, dayOf('2026-06-30')!)).toBe(7)
    expect(serialOf(dayOf('2024-07-01')!)).toBe(45474)
    expect(serialOf(dayOf('1970-01-01')!)).toBe(25569)
    expect(equivalentCount(8, 'quarter', 'month')).toBe(24)
    expect(equivalentCount(7, 'month', 'quarter')).toBe(3)
    expect(equivalentCount(3, 'year', 'half')).toBe(6)
  })

  it('does not depend on the time zone (whole days, no DST)', () => {
    const before = JSON.stringify(computePeriods({ firstPeriodStart: '2024-03-01', periodicity: 'month', count: 12, fiscalYearEndMonth: 3 }))
    const zone = process.env.TZ
    try {
      for (const tz of ['America/New_York', 'Europe/London', 'Australia/Sydney', 'Pacific/Kiritimati']) {
        process.env.TZ = tz
        expect(JSON.stringify(computePeriods({ firstPeriodStart: '2024-03-01', periodicity: 'month', count: 12, fiscalYearEndMonth: 3 }))).toBe(before)
      }
    } finally {
      if (zone === undefined) delete process.env.TZ
      else process.env.TZ = zone
    }
  })
})

const base: TimelineInput = { name: 'Main', sheetId: 's1', anchor: { row: 0, column: 0 }, firstPeriodStart: '2024-07-01', periodicity: 'quarter', count: 8, fiscalYearEndMonth: 6, actualsThrough: '2024-12-31' }

describe('stored timelines and the header block (pure)', () => {
  it('reads only valid timelines', () => {
    const good = { ...base, id: 'tl-1', columnsPerPeriod: 1 }
    expect(readTimeline(good)).toEqual(good)
    expect(readTimeline({ ...good, name: '1st' })).toBeNull()
    expect(readTimeline({ ...good, periodicity: 'week' })).toBeNull()
    expect(readTimeline({ ...good, count: 0 })).toBeNull()
    expect(readTimeline({ ...good, fiscalYearEndMonth: 13 })).toBeNull()
    expect(readTimeline({ ...good, anchor: { row: -1, column: 0 } })).toBeNull()
    const { actualsThrough: _dropped, ...withoutActuals } = good
    expect(readTimeline({ ...good, actualsThrough: 'x', stubStart: 7, extra: '<script>' })).toEqual(withoutActuals)
  })

  it('writes Period #, dates, days, FY, FQ and A/F as plain values with formats', () => {
    const timeline: Timeline = { ...base, id: 'tl', anchor: { row: 2, column: 1 }, columnsPerPeriod: 1 }
    const cells = headerCells(timeline)
    expect(Object.keys(cells).map(Number)).toEqual([2, 3, 4, 5, 6, 7, 8])
    expect(cells[2][1].v).toBe('Period #')
    expect(cells[8][1].v).toBe('A/F')
    expect([2, 3, 4, 5, 6, 7, 8].map((r) => cells[r][2].v)).toEqual([1, 45474, 45565, 92, 2025, 1, 'A'])
    expect(cells[8][4].v).toBe('F')
    expect(cells[9]).toBeUndefined()
    const style = (r: number, c: number) => cells[r][c].s as { n?: { pattern: string } }
    expect(style(3, 2).n?.pattern).toBe('yyyy-mm-dd')
    expect(style(6, 2).n?.pattern).toBe('"FY"0')
    expect(style(7, 2).n?.pattern).toBe('"Q"0')
    expect(Object.keys(cells[2]).map(Number)).toEqual([1, 2, 3, 4, 5, 6, 7, 8, 9])
    expect(HEADER_HEIGHT).toBe(7)
  })

  it('names one header row each over the period columns', () => {
    const timeline: Timeline = { ...base, id: 'tl', anchor: { row: 2, column: 1 }, columnsPerPeriod: 1 }
    expect(headerNames(timeline, 'Model').map((n) => `${n.name}=${n.ref}`)).toEqual([
      'TL_Main_Index=Model!$C$3:$J$3', 'TL_Main_Start=Model!$C$4:$J$4', 'TL_Main_End=Model!$C$5:$J$5', 'TL_Main_Days=Model!$C$6:$J$6',
      'TL_Main_FY=Model!$C$7:$J$7', 'TL_Main_FQ=Model!$C$8:$J$8', 'TL_Main_AF=Model!$C$9:$J$9',
    ])
    expect(headerNames(timeline, 'My model')[0].ref).toBe("'My model'!$C$3:$J$3")
  })

  it('picks the default timeline for a cell', () => {
    const a: Timeline = { ...base, id: 'a', name: 'A', columnsPerPeriod: 1 }
    const b: Timeline = { ...base, id: 'b', name: 'B', anchor: { row: 20, column: 0 }, columnsPerPeriod: 1 }
    const c: Timeline = { ...base, id: 'c', name: 'C', sheetId: 's2', columnsPerPeriod: 1 }
    expect(timelineForCell([a, b, c], 's1', 10, 3)?.name).toBe('A')
    expect(timelineForCell([a, b, c], 's1', 25, 3)?.name).toBe('B')
    expect(timelineForCell([a, b, c], 's1', 10, 20)).toBeUndefined()
    expect(timelineForCell([a, b, c], 's3', 10, 3)).toBeUndefined()
    expect(timelineForCell([c], 's3', 10, 3)?.name).toBe('C')
  })
})

// ------------------------------------------------------------------ engine

const BOOK = { id: 'book', sheetOrder: ['s1', 's2'], sheets: { s1: { id: 's1', name: 'Model', rowCount: 2100, columnCount: 60 }, s2: { id: 's2', name: 'Other', rowCount: 50, columnCount: 30 } } } as Partial<IWorkbookData>

function setup(): { engine: HeadlessEngine; injector: Injector; service: TimelineService; settle(): Promise<void> } {
  const engine = createHeadlessEngine({ workbook: BOOK })
  const injector = (engine.univerAPI as unknown as { _injector: Injector })._injector
  injector.get(IUniverInstanceService).focusUnit('book')
  const service = new TimelineService(injector)
  setTimelineService(service)
  // What installTimeline does on the UI thread: post the copy, recalculate.
  service.store.subscribe(() => setTimelines(service.all()))
  const settle = async () => {
    setTimelines(service.all())
    engine.univerAPI.getFormula().executeCalculation()
    await engine.univerAPI.getFormula().onCalculationResultApplied()
  }
  return { engine, injector, service, settle }
}

const letters = 'ABCDEFGHIJKLMNOPQRSTUVWXYZ'
const row = (engine: HeadlessEngine, line: number, from: number, to: number) => engine.getRange(`${letters[from]}${line}:${letters[to]}${line}`)[0]
const formulas = (cells: Record<string, string>) => cells

describe('timelines in the workbook (real engine)', () => {
  let ctx: ReturnType<typeof setup> | null = null
  afterEach(() => {
    ctx?.service.dispose()
    ctx?.engine.dispose()
    ctx = null
    setTimelineService(null)
    setTimelines({})
  })

  it('inserts the header block and names as one undo step', async () => {
    ctx = setup()
    const { engine, service, injector } = ctx
    const timeline = await service.insert('book', base)
    expect(timeline.columnsPerPeriod).toBe(1)
    expect(row(engine, 1, 0, 9)).toEqual(['Period #', 1, 2, 3, 4, 5, 6, 7, 8, null])
    expect(row(engine, 4, 1, 4)).toEqual([92, 92, 90, 91])
    expect(row(engine, 7, 1, 4)).toEqual(['A', 'A', 'F', 'F'])
    const names = Object.values(injector.get(IDefinedNamesService).getDefinedNameMap('book') ?? {}).map((n) => `${n.name}=${n.formulaOrRefString}`)
    expect(names).toContain('TL_Main_Days=Model!$B$4:$I$4')
    expect(names).toHaveLength(7)
    const labelWidth = () => engine.univerAPI.getActiveWorkbook()!.getSheetBySheetId(base.sheetId)!.getSheet().getColumnWidth(base.anchor.column)
    expect(labelWidth()).toBeGreaterThanOrEqual(100) // "Fiscal quarter" shows in full
    expect(service.problem('book', { ...base, anchor: { row: 3, column: 5 } })).toMatch(/already a timeline called Main/)
    expect(service.problem('book', { ...base, name: 'Second', anchor: { row: 3, column: 5 } })).toMatch(/overlap/)
    expect(service.problem('book', { ...base, name: 'Second', anchor: { row: 20, column: 0 } })).toBeNull()

    await injector.get(ICommandService).executeCommand('univer.command.undo')
    expect(service.list('book')).toEqual([])
    expect(row(engine, 1, 0, 2)).toEqual([null, null, null])
    expect(Object.keys(injector.get(IDefinedNamesService).getDefinedNameMap('book') ?? {})).toHaveLength(0)
    expect(labelWidth()).toBeLessThan(100)
    await injector.get(ICommandService).executeCommand('univer.command.redo')
    expect(service.list('book')).toHaveLength(1)
    expect(row(engine, 4, 1, 2)).toEqual([92, 92])
  })

  it('PERIOD.* , FY and FQ give each column its period; outside the columns #N/A', async () => {
    ctx = setup()
    const { engine, service, settle } = ctx
    await service.insert('book', base)
    await settle()
    const cells: Record<string, string> = {}
    // The same formula in every column, as filling right makes it (none of these read a cell).
    for (let c = 0; c <= 9; c++) {
      const col = letters[c]
      Object.assign(cells, formulas({
        [`${col}10`]: '=PERIOD.DAYS()',
        [`${col}11`]: '=PERIOD.FLAG("forecast")',
        [`${col}12`]: '=FY()',
        [`${col}13`]: '=FQ()',
        [`${col}14`]: '=PERIOD.START()',
        [`${col}15`]: '=PERIOD.END(,-1)',
        [`${col}16`]: '=PERIOD.INDEX("main", 1)',
        [`${col}17`]: '=PERIOD.FLAG("last_of_fy")',
        [`${col}18`]: '=INDEX(TL_Main_Days, COLUMN()-1)',
      }))
    }
    await engine.set(cells)
    expect(row(engine, 10, 0, 9)).toEqual(['#N/A', 92, 92, 90, 91, 92, 92, 90, 91, '#N/A'])
    expect(row(engine, 11, 1, 8)).toEqual([false, false, true, true, true, true, true, true])
    expect(row(engine, 12, 1, 8)).toEqual([2025, 2025, 2025, 2025, 2026, 2026, 2026, 2026])
    expect(row(engine, 13, 1, 8)).toEqual([1, 2, 3, 4, 1, 2, 3, 4])
    expect(row(engine, 14, 1, 2)).toEqual([45474, 45566])
    expect(row(engine, 15, 1, 3)).toEqual(['#N/A', 45565, 45657])
    expect(row(engine, 16, 1, 9)).toEqual([2, 3, 4, 5, 6, 7, 8, '#N/A', '#N/A'])
    expect(row(engine, 17, 1, 8)).toEqual([false, false, false, true, false, false, false, true])
    expect(row(engine, 18, 1, 8)).toEqual([92, 92, 90, 91, 92, 92, 90, 91])
    expect(await engine.evaluateAll(['=PERIOD.AT(DATE(2025,3,15))', '=PERIOD.AT(DATE(2020,1,1))', '=PERIOD.DAYS("Nope")', '=PERIOD.FLAG("weekly")', '=PERIOD.AT(DATE(2026,6,30),"Main")']))
      .toEqual([3, '#N/A', '#REF!', '#VALUE!', 8])
    // Another sheet on the same column grid reads the workbook's only timeline.
    const other = engine.univerAPI.getActiveWorkbook()!.getSheetBySheetId('s2')!
    other.getRange('C2').setValue('=PERIOD.DAYS()')
    await engine.univerAPI.getFormula().onCalculationResultApplied()
    expect(other.getSheet().getCellRaw(1, 2)?.v).toBe(92)
  })

  it('editing regenerates the block in place; the formulas follow; one undo restores everything', async () => {
    ctx = setup()
    const { engine, service, settle, injector } = ctx
    const { id } = await service.insert('book', base)
    await settle()
    const cells: Record<string, string> = {}
    for (let c = 1; c <= 8; c++) cells[`${letters[c]}10`] = '=PERIOD.DAYS()'
    await engine.set(cells)
    expect(row(engine, 10, 1, 4)).toEqual([92, 92, 90, 91])

    await service.update('book', id, { periodicity: 'month', count: 24 })
    await settle()
    expect(row(engine, 1, 1, 3)).toEqual([1, 2, 3])
    expect(engine.get('Y1')).toBe(24)
    expect(row(engine, 4, 1, 4)).toEqual([31, 31, 30, 31])
    expect(row(engine, 7, 1, 7)).toEqual(['A', 'A', 'A', 'A', 'A', 'A', 'F'])
    expect(row(engine, 10, 1, 4)).toEqual([31, 31, 30, 31])
    const days = () => Object.values(injector.get(IDefinedNamesService).getDefinedNameMap('book') ?? {}).find((n) => n.name === 'TL_Main_Days')?.formulaOrRefString
    expect(days()).toBe('Model!$B$4:$Y$4')

    await injector.get(ICommandService).executeCommand('univer.command.undo')
    await settle()
    expect(service.find('book', 'Main')).toMatchObject({ periodicity: 'quarter', count: 8 })
    expect(row(engine, 4, 1, 4)).toEqual([92, 92, 90, 91])
    expect(engine.get('J1')).toBeNull()
    expect(engine.get('Y1')).toBeNull()
    expect(days()).toBe('Model!$B$4:$I$4')
    expect(row(engine, 10, 1, 4)).toEqual([92, 92, 90, 91])
  })

  it('grows by inserting columns when asked, so formulas to the right keep their cells', async () => {
    ctx = setup()
    const { engine, service, settle, injector } = ctx
    const { id } = await service.insert('book', base)
    await engine.set({ K15: 5, L15: '=K15*2' })
    expect(engine.get('L15')).toBe(10)

    await service.update('book', id, { count: 10 }, { shiftColumns: true })
    await settle()
    expect(engine.get('K1')).toBe(10)
    expect(engine.get('M15')).toBe(5)
    expect(engine.univerAPI.getActiveWorkbook()!.getSheetBySheetId('s1')!.getRange('N15').getFormula()).toBe('=M15*2')
    expect(engine.get('N15')).toBe(10)

    // One undo: columns, header, names and definition together.
    await injector.get(ICommandService).executeCommand('univer.command.undo')
    await settle()
    expect(service.find('book', 'Main')?.count).toBe(8)
    expect(engine.get('K15')).toBe(5)
    expect(engine.univerAPI.getActiveWorkbook()!.getSheetBySheetId('s1')!.getRange('L15').getFormula()).toBe('=K15*2')
    expect(engine.get('J1')).toBeNull()

    // Shrinking without deleting columns only clears the header cells it no longer needs.
    await service.update('book', id, { count: 6 })
    expect(row(engine, 1, 6, 9)).toEqual([6, null, null, null])
    expect(engine.get('K15')).toBe(5)
    // Shrinking with deleting columns moves the cells to the right back.
    await service.update('book', id, { count: 4 }, { shiftColumns: true })
    await settle()
    expect(engine.get('I15')).toBe(5)
    expect(engine.get('J15')).toBe(10)
  })

  it('anchors follow inserted rows and columns; deleting the anchor deletes the timeline', async () => {
    ctx = setup()
    const { service, injector } = ctx
    await service.insert('book', { ...base, anchor: { row: 2, column: 1 } })
    const commands = injector.get(ICommandService)
    await commands.executeCommand('sheet.command.insert-row', { unitId: 'book', subUnitId: 's1', direction: 0, range: { startRow: 0, endRow: 1, startColumn: 0, endColumn: 59 } })
    expect(service.find('book', 'Main')?.anchor).toEqual({ row: 4, column: 1 })
    await commands.executeCommand('sheet.command.remove-col', { unitId: 'book', subUnitId: 's1', range: { startRow: 0, endRow: 2099, startColumn: 1, endColumn: 1 } })
    expect(service.list('book')).toEqual([])
    await commands.executeCommand('univer.command.undo')
    expect(service.find('book', 'Main')?.anchor).toEqual({ row: 4, column: 1 })
  })

  it('getTimeline gives builders periods, columns and names', async () => {
    ctx = setup()
    await ctx.service.insert('book', { ...base, anchor: { row: 2, column: 1 } })
    const resolved = getTimeline('book', 'main')!
    expect(resolved.columns).toEqual([2, 3, 4, 5, 6, 7, 8, 9])
    expect(resolved.forecastColumns).toEqual([4, 5, 6, 7, 8, 9])
    expect(resolved.actualColumns).toEqual([2, 3])
    expect(resolved.firstFreeRow).toBe(9)
    expect(resolved.letter(0)).toBe('C')
    expect(resolved.periodAt(9)).toBe(7)
    expect(resolved.name('Days')).toBe('TL_Main_Days')
    expect(resolved.dates(0)).toEqual({ start: '2024-07-01', end: '2024-09-30' })
    expect(getTimeline('book')?.timeline.name).toBe('Main')
    expect(getTimeline('book', 'nope')).toBeNull()
  })

  it('round-trips through a .sheet file', async () => {
    ctx = setup()
    const { engine, service } = ctx
    await service.insert('book', base)
    const snapshot = engine.snapshot()
    expect(snapshot.resources?.some((r) => r.name === TIMELINE_RESOURCE)).toBe(true)
    const decoded = await decodeFile('model.sheet', await encodeFile('sheet', snapshot))
    engine.univerAPI.createWorkbook({ ...decoded, id: 'copy' })
    expect(service.find('copy', 'Main')).toMatchObject({ periodicity: 'quarter', count: 8, fiscalYearEndMonth: 6, actualsThrough: '2024-12-31', sheetId: 's1' })
  })

  it('round-trips through .xlsx: the definition in an app part, the header as plain cells', async () => {
    ctx = setup()
    const { engine, service } = ctx
    await service.insert('book', { ...base, anchor: { row: 0, column: 0 } })
    const report = new FileReport()
    const bytes = await encodeFile('xlsx', engine.snapshot(), { report })
    expect(report.items.map((i) => i.message).join('\n')).toMatch(/1 timeline saved/)
    const back = await decodeFile('model.xlsx', bytes)
    const resource = back.resources?.find((r) => r.name === TIMELINE_RESOURCE)
    const items = Object.values((JSON.parse(resource!.data) as { items: Record<string, Timeline> }).items)
    const modelId = Object.values(back.sheets ?? {}).find((s) => s?.name === 'Model')!.id
    expect(items).toHaveLength(1)
    expect(items[0]).toMatchObject({ name: 'Main', sheetId: modelId, periodicity: 'quarter', count: 8 })
    const model = Object.values(back.sheets ?? {}).find((s) => s?.name === 'Model')!
    expect(model.cellData?.[0]?.[0]?.v).toBe('Period #')
    expect(model.cellData?.[3]?.[1]?.v).toBe(92)
    expect(model.cellData?.[1]?.[1]?.v).toBe(45474)
    const names = back.resources?.find((r) => r.name === 'SHEET_DEFINED_NAME_PLUGIN')
    expect(names?.data).toContain('TL_Main_Days')
  })
})

// ------------------------------------------------------------------ lint

function lintContext(text: Record<string, string | number>, cell: string, forecast?: LintContext['forecast']): LintContext {
  const map = new Map<string, LintCell>()
  for (const [ref, value] of Object.entries(text)) {
    const column = ref.charCodeAt(0) - 65
    const r = Number(ref.slice(1)) - 1
    map.set(`${r},${column}`, typeof value === 'string' && value.startsWith('=') ? { formula: value, value: 0 } : { formula: null, value })
  }
  return { row: Number(cell.slice(1)) - 1, column: cell.charCodeAt(0) - 65, sheet: 'Model', cell: (r, c) => map.get(`${r},${c}`) ?? null, forecast }
}

describe('forecast-break lint rule', () => {
  // Actuals in B:C (typed), forecast D:I grow 5% on the column before.
  const rowCells = { B10: 100, C10: 110, D10: '=C10*1.05', E10: '=D10*1.05', F10: '=E10*1.05', G10: '=F10*1.05', H10: '=G10*1.05', I10: '=H10*1.05' }
  const forecast = { timeline: 'Main', columns: [3, 4, 5, 6, 7, 8] }
  const lint = (text: string, at: string, cells: Record<string, string | number> = rowCells, f: LintContext['forecast'] = forecast) =>
    lintFormula(text, lintContext({ ...cells, [at]: text }, at, f)).filter((p) => p.rule === 'forecast-break')

  it('is quiet for a formula that follows the pattern, and outside forecast columns', () => {
    expect(lint('=E10*1.05', 'F10')).toEqual([])
    expect(lint('=B10*2', 'C10')).toEqual([])
    expect(lint('=E10*1.05', 'F10', rowCells, undefined)).toEqual([])
  })

  it('flags a different formula with a fix that follows the row', () => {
    const [problem] = lint('=E10*1.07', 'F10')
    expect(problem.severity).toBe('warning')
    expect(problem.message).toMatch(/breaks the forecast pattern of timeline Main/)
    expect(problem.fix?.text).toBe('=E10*1.05')
  })

  it('flags a typed number among the forecast formulas', () => {
    const [problem] = lint('=1200', 'G10')
    expect(problem.message).toMatch(/A typed number among the forecast formulas/)
    expect(problem.fix?.text).toBe('=F10*1.05')
  })

  it('needs a clear majority', () => {
    const mixed = { D10: '=C10*1.05', E10: '=D10+7', F10: 3, G10: 4, H10: '=G10*2', I10: 9 }
    expect(lint('=E10*1.5', 'F10', mixed)).toEqual([])
  })

  it('can be switched off', () => {
    const problems = lintFormula('=E10*1.07', lintContext({ ...rowCells, F10: '=E10*1.07' }, 'F10', forecast), { 'forecast-break': false })
    expect(problems.filter((p) => p.rule === 'forecast-break')).toEqual([])
  })

  it('gets the forecast columns from the workbook timeline (below its header only)', async () => {
    const ctx = setup()
    try {
      await ctx.service.insert('book', base)
      const at = (row: number, column: number) => lintContextFor(ctx.injector, { unitId: 'book', sheetId: 's1', row, column })
      expect(at(9, 4)?.forecast).toEqual({ timeline: 'Main', columns: [3, 4, 5, 6, 7, 8] })
      expect(at(3, 4)?.forecast).toBeUndefined()
      expect(at(9, 12)?.forecast).toBeUndefined()
    } finally {
      ctx.service.dispose()
      ctx.engine.dispose()
      setTimelineService(null)
      setTimelines({})
    }
  })
})
