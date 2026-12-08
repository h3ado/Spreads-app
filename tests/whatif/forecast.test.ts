import { afterEach, describe, expect, it } from 'vitest'
import {
  buildForecastTable, defaultForecastOptions, describeStep, detectTimeline, extendTimeline, forecastProblem, isoToSerial, periodsUntil, readSeries,
  serialToISO,
} from '../../src/whatif/forecast'
import type { CellValue } from '../../src/whatif/refs'
import { isDatePattern, WhatIfError } from '../../src/whatif/service'
import { readState, shiftRange, shiftState, type WhatIfState } from '../../src/whatif/state'
import { createRig, type Rig } from './helpers'

let rig: Rig

afterEach(() => rig?.dispose())

const day = (iso: string) => isoToSerial(iso)!

describe('dates', () => {
  it('converts between ISO dates and Excel serials', () => {
    expect(day('2024-01-01')).toBe(45292)
    expect(serialToISO(45292)).toBe('2024-01-01')
    expect(isoToSerial('2024-02-30')).toBeNull()
    expect(isoToSerial('tomorrow')).toBeNull()
  })
  it('recognises date number formats', () => {
    expect(isDatePattern('yyyy-mm-dd')).toBe(true)
    expect(isDatePattern('d-mmm-yy')).toBe(true)
    expect(isDatePattern('#,##0.00')).toBe(false)
    expect(isDatePattern('0.0 "days"')).toBe(false)
    expect(isDatePattern(null)).toBe(false)
  })
})

describe('timeline detection', () => {
  it('detects days and weeks', () => {
    const daily = detectTimeline([day('2024-03-01'), day('2024-03-02'), day('2024-03-03')], true)!
    expect(daily).toMatchObject({ kind: 'fixed', step: 1, unit: 'day', missing: 0 })
    const weekly = detectTimeline([day('2024-03-04'), day('2024-03-11'), day('2024-03-25')], true)!
    expect(weekly).toMatchObject({ kind: 'fixed', step: 7, unit: 'week', missing: 1 })
    expect(describeStep(weekly)).toBe('week')
  })
  it('detects months, quarters and years despite uneven day counts', () => {
    const months = ['2024-01-31', '2024-02-29', '2024-03-31', '2024-04-30'].map(day)
    expect(detectTimeline(months, true)).toMatchObject({ kind: 'calendar', step: 1, unit: 'month', monthEnd: true })
    const firsts = ['2024-01-01', '2024-02-01', '2024-03-01', '2024-05-01'].map(day)
    expect(detectTimeline(firsts, true)).toMatchObject({ kind: 'calendar', step: 1, unit: 'month', monthEnd: false, missing: 1 })
    expect(detectTimeline(['2023-01-01', '2023-04-01', '2023-07-01', '2023-10-01'].map(day), true)).toMatchObject({ unit: 'quarter', step: 3 })
    expect(detectTimeline(['2020-06-15', '2021-06-15', '2022-06-15'].map(day), true)).toMatchObject({ unit: 'year', step: 12 })
  })
  it('treats plain numbers as a numeric step and counts duplicates', () => {
    expect(detectTimeline([1, 2, 2, 3, 5], false)).toMatchObject({ kind: 'fixed', step: 1, unit: 'number', duplicates: 1, missing: 1 })
    expect(detectTimeline([0.5, 1, 1.5], false)).toMatchObject({ step: 0.5 })
  })
  it('rejects timelines with no constant step', () => {
    expect(detectTimeline([day('2024-01-01'), day('2024-01-04'), day('2024-01-09')], true)).toBeNull()
    expect(detectTimeline([1, 2.5, 3.2], false)).toBeNull()
    expect(detectTimeline([7], false)).toBeNull()
  })
  it('extends a timeline', () => {
    const weekly = detectTimeline([day('2024-03-04'), day('2024-03-11')], true)!
    expect(extendTimeline(day('2024-03-11'), weekly, 2).map(serialToISO)).toEqual(['2024-03-18', '2024-03-25'])
    const monthEnds = detectTimeline(['2024-10-31', '2024-11-30', '2024-12-31'].map(day), true)!
    expect(extendTimeline(day('2024-12-31'), monthEnds, 3).map(serialToISO)).toEqual(['2025-01-31', '2025-02-28', '2025-03-31'])
    const quarters = detectTimeline(['2023-01-15', '2023-04-15', '2023-07-15'].map(day), true)!
    expect(extendTimeline(day('2023-07-15'), quarters, 2).map(serialToISO)).toEqual(['2023-10-15', '2024-01-15'])
    expect(periodsUntil(day('2023-07-15'), day('2024-01-15'), quarters)).toBe(2)
    expect(periodsUntil(day('2024-03-11'), day('2024-04-01'), weekly)).toBe(3)
    expect(periodsUntil(day('2024-03-11'), day('2024-01-01'), weekly)).toBe(1)
  })
})

describe('reading the series', () => {
  it('reads two columns with headers and skips incomplete rows', () => {
    const series = readSeries([['Month', 'Sales'], [1, 10], [2, null], [3, 30], [4, 40], ['total', 80]])
    expect(series).toMatchObject({ timeline: [1, 3, 4], values: [10, 30, 40], timelineLabel: 'Month', valueLabel: 'Sales', skipped: 2 })
  })
  it('reads two rows, and picks the date line as the timeline', () => {
    const series = readSeries([[10, 20, 30], [45292, 45293, 45294]], [false, true])
    expect(series.timeline).toEqual([45292, 45293, 45294])
    expect(series.values).toEqual([10, 20, 30])
    expect(series.timelineLabel).toBe('Timeline')
  })
  it('explains what is wrong with other selections', () => {
    expect(() => readSeries([[1, 2, 3]])).toThrow('Select two columns')
    expect(() => readSeries([[1, 2], [3, 4]])).toThrow('at least three points')
  })
})

describe('forecast table', () => {
  const series = { timeline: [3, 1, 2, 4], values: [30, 10, 20, 40], timelineLabel: 'Period', valueLabel: 'Sales', skipped: 0 }
  const step = detectTimeline(series.timeline, false)!

  it('lays out history then forecast rows with ETS formulas and bounds', () => {
    const table = buildForecastTable(series, step, { ...defaultForecastOptions(4), periods: 2, seasonality: 4, completion: 'zeros', aggregation: 'sum' })
    expect(table.headers).toEqual(['Period', 'Sales', 'Forecast(Sales)', 'Lower Confidence Bound(Sales)', 'Upper Confidence Bound(Sales)'])
    expect(table.rows).toHaveLength(7)
    // History is sorted by time.
    expect(table.rows.slice(1, 5).map((row) => [row[0].v, row[1].v])).toEqual([[1, 10], [2, 20], [3, 30], [4, 40]])
    // The last actual point starts the forecast lines.
    expect(table.rows[4].slice(2)).toEqual([{ f: '=B5' }, { f: '=B5' }, { f: '=B5' }])
    expect(table.rows[5][0]).toEqual({ v: 5 })
    expect(table.rows[5][1]).toEqual({})
    expect(table.rows[5][2].f).toBe('=FORECAST.ETS(A6,$B$2:$B$5,$A$2:$A$5,4,0,7)')
    expect(table.rows[5][3].f).toBe('=C6-FORECAST.ETS.CONFINT(A6,$B$2:$B$5,$A$2:$A$5,0.95,4,0,7)')
    expect(table.rows[6][4].f).toBe('=C7+FORECAST.ETS.CONFINT(A7,$B$2:$B$5,$A$2:$A$5,0.95,4,0,7)')
    expect(table).toMatchObject({ historyRows: 4, futureRows: 2 })
  })

  it('offers a linear forecast and can leave the bounds out', () => {
    const table = buildForecastTable(series, step, { ...defaultForecastOptions(4), periods: 1, method: 'linear', bounds: false })
    expect(table.headers).toHaveLength(3)
    expect(table.rows[5][2].f).toBe('=FORECAST.LINEAR(A6,$B$2:$B$5,$A$2:$A$5)')
    expect(table.rows[5]).toHaveLength(3)
  })

  it('validates the options', () => {
    const options = defaultForecastOptions(4)
    expect(forecastProblem(series, step, options)).toBeNull()
    expect(forecastProblem(series, null, options)).toContain('no consistent step')
    expect(forecastProblem(series, step, { ...options, periods: 0 })).toContain('Forecast end')
    expect(forecastProblem(series, step, { ...options, confidence: 1 })).toContain('Confidence')
    expect(forecastProblem(series, step, { ...options, seasonality: 2.5 })).toContain('Seasonality')
  })
})

describe('forecast sheet on the formula engine', () => {
  async function monthly(points = 24): Promise<void> {
    rig = createRig()
    const cells: Record<string, CellValue> = { A1: 'Month', B1: 'Sales' }
    for (let i = 0; i < points; i++) {
      cells[`B${i + 2}`] = 100 + 5 * i + 20 * Math.sin((i * Math.PI) / 6)
    }
    await rig.set(cells)
    // Dates are numbers with a date format.
    const sheet = rig.engine.univerAPI.getActiveWorkbook()!.getActiveSheet()
    for (let i = 0; i < points; i++) {
      const serial = day(`${2023 + Math.floor(i / 12)}-${String((i % 12) + 1).padStart(2, '0')}-01`)
      sheet.getRange(`A${i + 2}`).setValue({ v: serial, t: 2, s: { n: { pattern: 'yyyy-mm-dd' } } })
    }
    await rig.engine.set({})
  }
  const source = (rows: number) => ({ sheetId: 's1', startRow: 0, endRow: rows, startColumn: 0, endColumn: 1 })

  it('describes the selected series', async () => {
    await monthly()
    const preview = rig.service.previewForecast(source(24))
    expect(preview.isDate).toBe(true)
    expect(preview.step).toMatchObject({ unit: 'month', step: 1, missing: 0, duplicates: 0 })
    expect(preview.series).toMatchObject({ timelineLabel: 'Month', valueLabel: 'Sales' })
    expect(preview.series.values).toHaveLength(24)
  })

  it('creates a sheet whose forecast formulas calculate and stay live', async () => {
    await monthly()
    const { sheetId, range } = rig.service.createForecast({ source: source(24), options: { ...defaultForecastOptions(24), periods: 6 } })
    await rig.engine.set({})
    const workbook = rig.engine.univerAPI.getActiveWorkbook()!
    const sheet = workbook.getSheetBySheetId(sheetId)!
    expect(sheet.getSheetName()).toBe('Forecast')
    expect(range).toEqual({ startRow: 0, endRow: 30, startColumn: 0, endColumn: 4 })
    const v = (address: string) => rig.get(address, sheetId)
    expect([v('A1'), v('B1'), v('C1'), v('D1'), v('E1')]).toEqual([
      'Month', 'Sales', 'Forecast(Sales)', 'Lower Confidence Bound(Sales)', 'Upper Confidence Bound(Sales)',
    ])
    expect(v('A2')).toBe(day('2023-01-01'))
    expect(v('B25')).toBeCloseTo(100 + 5 * 23 + 20 * Math.sin((23 * Math.PI) / 6), 9)
    expect(v('C25')).toBe(v('B25'))
    expect(v('A26')).toBe(day('2025-01-01'))
    expect(v('A31')).toBe(day('2025-06-01'))
    expect(v('B26')).toBeNull()
    // The timeline keeps its date format.
    const stored = sheet.getSheet().getCellRaw(25, 0)
    expect(workbook.getWorkbook().getStyles().getStyleByCell(stored)?.n?.pattern).toBe('yyyy-mm-dd')
    for (const row of [26, 28, 31]) {
      const [forecast, lower, upper] = [v(`C${row}`), v(`D${row}`), v(`E${row}`)] as number[]
      expect(typeof forecast).toBe('number')
      expect(lower).toBeLessThan(forecast)
      expect(upper).toBeGreaterThan(forecast)
      // The trend continues: roughly 5 a month above the last year's level.
      expect(forecast).toBeGreaterThan(150)
      expect(forecast).toBeLessThan(320)
    }
    // Editing the copied history moves the forecast.
    const before = v('C26') as number
    await rig.set({ B25: 500 }, sheetId)
    expect(v('C26')).not.toBe(before)
    // The source sheet is untouched, and the whole sheet is one undo step.
    expect(rig.get('B25')).toBeCloseTo(100 + 5 * 23 + 20 * Math.sin((23 * Math.PI) / 6), 9)
    await rig.engine.univerAPI.undo()
    await rig.engine.univerAPI.undo()
    expect(workbook.getSheetBySheetId(sheetId)).toBeFalsy()
  })

  it('creates a linear forecast with prediction bounds', async () => {
    await monthly(12)
    const { sheetId } = rig.service.createForecast({ source: source(12), options: { ...defaultForecastOptions(12), periods: 3, method: 'linear' } })
    await rig.engine.set({})
    const [forecast, lower, upper] = [rig.get('C14', sheetId), rig.get('D14', sheetId), rig.get('E14', sheetId)] as number[]
    expect(typeof forecast).toBe('number')
    expect(lower).toBeLessThan(forecast)
    expect(upper).toBeGreaterThan(forecast)
    expect(upper - forecast).toBeCloseTo(forecast - lower, 6)
  })

  it('refuses a timeline with no constant step', async () => {
    rig = createRig()
    await rig.set({ A1: 1, B1: 5, A2: 2, B2: 6, A3: 4.5, B3: 7, A4: 5, B4: 9 })
    expect(() => rig.service.createForecast({ source: source(3), options: defaultForecastOptions(4) })).toThrow(WhatIfError)
    expect(() => rig.service.createForecast({ source: source(3), options: defaultForecastOptions(4) })).toThrow('more than 30%')
    expect(() => rig.service.createForecast({ source: { ...source(3), endColumn: 3 }, options: defaultForecastOptions(4) })).toThrow('Select two columns')
  })
})

describe('saved state', () => {
  const state: WhatIfState = {
    version: 1,
    tables: { s1: [{ id: 't', range: { startRow: 2, endRow: 6, startColumn: 3, endColumn: 5 }, rowInput: { sheetId: 's2', row: 0, column: 0 }, columnInput: { sheetId: 's1', row: 0, column: 1 } }] },
    scenarios: { s1: [{ id: 'a', name: 'A', comment: '', createdAt: 1, modifiedAt: 1, cells: [{ row: 4, column: 1, value: 9 }] }] },
  }

  it('drops malformed entries when reading a file', () => {
    expect(readState(JSON.parse(JSON.stringify(state)))).toEqual(state)
    expect(readState(null)).toEqual({ version: 1, tables: {}, scenarios: {} })
    const broken = {
      tables: { s1: [{ id: 't', range: { startRow: 2, endRow: 2, startColumn: 3, endColumn: 5 }, rowInput: { sheetId: 's1', row: 0, column: 0 } }, { id: 'u' }, 'x'] },
      scenarios: { s1: [{ id: 'a', name: 'A', cells: [{ row: -1, column: 0, value: 1 }, { row: 1, column: 0, value: {} }, { row: 1, column: 1, value: 'ok' }] }], s2: 'nope' },
    }
    expect(readState(broken)).toEqual({
      version: 1,
      tables: {},
      scenarios: { s1: [{ id: 'a', name: 'A', comment: '', createdAt: 0, modifiedAt: 0, cells: [{ row: 1, column: 1, value: 'ok' }] }] },
    })
  })

  it('shifts ranges like formula references', () => {
    const range = { startRow: 2, endRow: 6, startColumn: 3, endColumn: 5 }
    const rows = (kind: 'insert' | 'remove', at: number, count: number) => shiftRange(range, 's1', { kind, axis: 'row', sheetId: 's1', at, count })
    expect(rows('insert', 0, 2)).toMatchObject({ startRow: 4, endRow: 8 })
    expect(rows('insert', 4, 1)).toMatchObject({ startRow: 2, endRow: 7 })
    expect(rows('insert', 7, 1)).toBe(range)
    expect(rows('remove', 0, 2)).toMatchObject({ startRow: 0, endRow: 4 })
    expect(rows('remove', 3, 2)).toMatchObject({ startRow: 2, endRow: 4 })
    expect(rows('remove', 1, 3)).toMatchObject({ startRow: 1, endRow: 3 })
    expect(rows('remove', 2, 5)).toBeNull()
    expect(shiftRange(range, 's1', { kind: 'insert', axis: 'row', sheetId: 's9', at: 0, count: 1 })).toBe(range)
    expect(shiftRange(range, 's1', { kind: 'move', axis: 'column', sheetId: 's1', at: 0, count: 1, to: 8 })).toMatchObject({ startColumn: 2, endColumn: 4 })
  })

  it('moves tables, their input cells and scenario cells together', () => {
    const moved = shiftState(state, { kind: 'insert', axis: 'row', sheetId: 's1', at: 0, count: 1 })
    expect(moved.tables.s1[0].range).toMatchObject({ startRow: 3, endRow: 7 })
    expect(moved.tables.s1[0].columnInput).toEqual({ sheetId: 's1', row: 1, column: 1 })
    expect(moved.tables.s1[0].rowInput).toEqual({ sheetId: 's2', row: 0, column: 0 })
    expect(moved.scenarios.s1[0].cells).toEqual([{ row: 5, column: 1, value: 9 }])
    // A change on a sheet nothing refers to leaves the state object as it is.
    expect(shiftState(state, { kind: 'insert', axis: 'row', sheetId: 's7', at: 0, count: 1 })).toBe(state)
  })

  it('drops a table that loses an input cell, and scenario cells that are deleted', () => {
    const lost = shiftState(state, { kind: 'remove', axis: 'row', sheetId: 's2', at: 0, count: 1 })
    expect(lost.tables).toEqual({})
    const gone = shiftState(state, { kind: 'remove', axis: 'row', sheetId: 's1', at: 4, count: 1 })
    expect(gone.scenarios.s1[0].cells).toEqual([])
    expect(gone.tables.s1[0].range).toMatchObject({ startRow: 2, endRow: 5 })
    const sheetGone = shiftState(state, { kind: 'remove-sheet', sheetId: 's1' })
    expect(sheetGone).toMatchObject({ tables: {}, scenarios: {} })
  })
})
