import { describe, expect, it } from 'vitest'
import { migrateSlicer, slicerFilter, slicerFilters, type SlicerSpec } from '../../src/data/pivot/slicers'
import {
  autoFilterColumn, cellKey, cellMatcher, clickItem, clickPeriod, type ColumnCell, columnItems, columnPeriods, dataFilter, isoWeek, keptRows,
  periodsWithData, searchItems, TABLE_EMPTY_TOKEN, tableColumnFilter,
} from '../../src/dashboard/keys'

const text = (value: string): ColumnCell => ({ value, date: false, text: value, label: value })
const num = (value: number, label = String(value)): ColumnCell => ({ value, date: false, text: String(value), label })
/** A date cell: serial number with a date format; Univer's filters compare the formatted text. */
const date = (iso: string): ColumnCell => {
  const serial = Date.UTC(Number(iso.slice(0, 4)), Number(iso.slice(5, 7)) - 1, Number(iso.slice(8, 10))) / 86_400_000 + 25569
  return { value: serial, date: true, text: iso, label: iso }
}
const blank: ColumnCell = { value: null, date: false, text: '', label: '' }

const list = (selected: SlicerSpec['selected'], extra: Partial<SlicerSpec> = {}): SlicerSpec => ({ id: 's', pivotIds: [], column: 'Region', kind: 'list', selected, ...extra })
const timeline = (from: string | null, to: string | null, unit: SlicerSpec['unit'] = 'month'): SlicerSpec => ({ id: 't', pivotIds: [], column: 'Date', kind: 'timeline', selected: null, unit, from, to })

describe('slicer keys', () => {
  it('keys cells like the data feature: numbers, text, ISO dates, grouped dates, bins, blanks', () => {
    expect(cellKey(text('East'))).toBe('East')
    expect(cellKey(num(12))).toBe(12)
    expect(cellKey(date('2026-03-15'))).toBe('2026-03-15')
    expect(cellKey(date('2026-03-15'), { kind: 'date', by: 'month' })).toBe('2026-03')
    expect(cellKey(date('2026-03-15'), { kind: 'date', by: 'quarter' })).toBe('2026-Q1')
    expect(cellKey(date('2026-03-15'), { kind: 'date', by: 'year' })).toBe(2026)
    expect(cellKey(num(37), { kind: 'bin', size: 10 })).toBe(30)
    expect(cellKey(blank)).toBeNull()
  })

  it('computes ISO weeks across a year boundary', () => {
    expect(isoWeek('2026-01-01')).toBe('2026-W01')
    expect(isoWeek('2027-01-01')).toBe('2026-W53')
    expect(isoWeek('2024-12-30')).toBe('2025-W01')
  })

  it('lists items sorted as Excel does, with counts, greying items the other slicers leave empty', () => {
    const cells = [text('West'), text('East'), num(3), text('East'), blank, num(1)]
    const items = columnItems(cells, undefined, [true, false, true, false, true, true])
    expect(items.map((i) => [i.label, i.count, i.hasData])).toEqual([['1', 1, true], ['3', 1, true], ['East', 2, false], ['West', 1, true], ['(blank)', 1, true]])
    expect(columnItems(cells, undefined, undefined, 'desc').map((i) => i.label)).toEqual(['West', 'East', '3', '1', '(blank)'])
  })

  it('sorts month and weekday names in calendar order, like Excel\'s custom lists', () => {
    expect(columnItems(['Mar', 'Jan', 'Feb', 'Dec'].map(text)).map((i) => i.label)).toEqual(['Jan', 'Feb', 'Mar', 'Dec'])
    expect(columnItems(['Friday', 'Monday'].map(text)).map((i) => i.label)).toEqual(['Monday', 'Friday'])
  })

  it('searches item labels', () => {
    const items = columnItems([text('North East'), text('West'), text('East')])
    expect(searchItems(items, 'east').map((i) => i.label)).toEqual(['East', 'North East'])
    expect(searchItems(items, '  ')).toHaveLength(3)
  })
})

describe('selection to filters', () => {
  const cells = [text('East'), text('West'), text('North'), text('East'), blank]

  it('keeps every row when nothing is selected, and only the picked items otherwise (multi-select)', () => {
    expect(cellMatcher(list(null))).toBeNull()
    expect(keptRows(cells, cellMatcher(list(['East', 'North'])))).toEqual([true, false, true, true, false])
    expect(keptRows(cells, cellMatcher(list([null])))).toEqual([false, false, false, false, true])
  })

  it('maps a selection to a Univer table manual filter, and clearing to no filter', () => {
    expect(tableColumnFilter(cells, cellMatcher(list(['East', null])))).toEqual({ filterType: 'manual', values: ['East', TABLE_EMPTY_TOKEN] })
    expect(tableColumnFilter(cells, cellMatcher(list(null)))).toBeUndefined()
  })

  it('maps a selection to AutoFilter criteria on the sheet column', () => {
    expect(autoFilterColumn(4, cells, cellMatcher(list(['West', 'North'])))).toEqual({ colId: 4, filters: { filters: ['West', 'North'] } })
    expect(autoFilterColumn(4, cells, cellMatcher(list(['East', null])))).toEqual({ colId: 4, filters: { blank: true, filters: ['East'] } })
    expect(autoFilterColumn(4, cells, null)).toBeNull()
  })

  it('filters a timeline span by date, inclusive of whole periods, ignoring non-dates', () => {
    const dates = [date('2026-01-31'), date('2026-02-01'), date('2026-03-31'), date('2026-04-01'), text('n/a'), blank]
    expect(keptRows(dates, cellMatcher(timeline('2026-02', '2026-03')))).toEqual([false, true, true, false, false, false])
    expect(keptRows(dates, cellMatcher(timeline('2026-Q1', '2026-Q1', 'quarter')))).toEqual([true, true, true, false, false, false])
    expect(cellMatcher(timeline(null, null))).toBeNull()
    // The table filter lists the dates' shown text, which is what sheets-table compares.
    expect(tableColumnFilter(dates, cellMatcher(timeline('2026-02', '2026-02')))).toEqual({ filterType: 'manual', values: ['2026-02-01'] })
  })

  it('lists timeline periods and those that have data', () => {
    const dates = [date('2026-01-15'), date('2026-04-02'), text('x')]
    expect(columnPeriods(dates, 'month')).toEqual(['2026-01', '2026-02', '2026-03', '2026-04'])
    expect([...periodsWithData(dates, 'month', [false, true, true])]).toEqual(['2026-04'])
  })

  it('gives data tables and pivots the data feature filter', () => {
    expect(dataFilter(list(['East']))).toEqual({ column: 'Region', op: 'in', values: ['East'], group: undefined })
    expect(dataFilter(timeline('2026-02', '2026-03'))).toEqual({ column: 'Date', op: 'dateRange', from: '2026-02-01', to: '2026-03-31' })
    expect(dataFilter(list(null))).toBeNull()
  })
})

describe('clicking a slicer', () => {
  const all = ['East', 'North', 'West']

  it('picks one item with a plain click, and selects everything again on a second click', () => {
    expect(clickItem(null, all, 'North', false)).toEqual(['North'])
    expect(clickItem(['North'], all, 'North', false)).toBeNull()
    expect(clickItem(['North'], all, 'West', false)).toEqual(['West'])
  })

  it('adds and removes items with Ctrl/Cmd (multi-select), back to everything when all are picked', () => {
    expect(clickItem(['North'], all, 'East', true)).toEqual(['East', 'North'])
    expect(clickItem(['East', 'North'], all, 'East', true)).toEqual(['North'])
    expect(clickItem(null, all, 'West', true)).toEqual(['East', 'North'])
    expect(clickItem(['East', 'North'], all, 'West', true)).toBeNull()
  })

  it('picks a period, extends a span with Shift, clears on a second click', () => {
    const periods = ['2026-01', '2026-02', '2026-03', '2026-04']
    expect(clickPeriod({ from: null, to: null }, periods, '2026-02', null, false)).toEqual({ from: '2026-02', to: '2026-02' })
    expect(clickPeriod({ from: '2026-02', to: '2026-02' }, periods, '2026-04', '2026-02', true)).toEqual({ from: '2026-02', to: '2026-04' })
    expect(clickPeriod({ from: '2026-02', to: '2026-02' }, periods, '2026-02', '2026-02', false)).toEqual({ from: null, to: null })
  })
})

describe('slicer specs', () => {
  it('loads old pivot slicer payloads exactly as before', () => {
    const old = { id: 'slicer_1', pivotIds: ['p1'], column: 'Region', kind: 'list', selected: ['East'], title: 'Where' }
    const migrated = migrateSlicer(old)
    expect(migrated).toEqual({ id: 'slicer_1', pivotIds: ['p1'], column: 'Region', kind: 'list', group: undefined, selected: ['East'], unit: 'month', from: null, to: null, title: 'Where' })
    expect(migrated).not.toHaveProperty('source')
    expect(migrated).not.toHaveProperty('targets')
    expect(slicerFilters([migrated!], 'p1')).toEqual([{ column: 'Region', op: 'in', values: ['East'], group: undefined }])
    const oldTimeline = migrateSlicer({ id: 't', pivotIds: ['p1'], column: 'Date', kind: 'timeline', selected: null, unit: 'quarter', from: '2024-Q1', to: '2024-Q2' })
    expect(slicerFilter(oldTimeline!)).toEqual({ column: 'Date', op: 'dateRange', from: '2024-01-01', to: '2024-06-30' })
  })

  it('keeps the dashboard fields and drops invalid ones', () => {
    const spec = migrateSlicer({
      id: 's', pivotIds: [], column: 'Region', kind: 'list', selected: null,
      source: { kind: 'table', tableId: 't1' },
      targets: [{ kind: 'table', tableId: 't1' }, { kind: 'chart', chartId: 'c1' }, { kind: 'range', sheetId: 'sh2' }, { kind: 'dataTable', tableId: 'd1' }, { kind: 'bogus' }, null],
      look: { style: 'green', columns: 3, itemHeight: 30, hideEmpty: true, sort: 'desc', showHeader: false, extra: 1 },
    })
    expect(spec?.source).toEqual({ kind: 'table', tableId: 't1' })
    expect(spec?.targets).toEqual([{ kind: 'table', tableId: 't1' }, { kind: 'chart', chartId: 'c1' }, { kind: 'range', sheetId: 'sh2' }, { kind: 'dataTable', tableId: 'd1' }])
    expect(spec?.look).toEqual({ style: 'green', columns: 3, itemHeight: 30, hideEmpty: true, sort: 'desc', showHeader: false })
    expect(migrateSlicer({ column: 'X', source: { kind: 'range', sheetId: 's', range: { startRow: 3, endRow: 1, startColumn: 0, endColumn: 0 } } })).not.toHaveProperty('source')
    expect(migrateSlicer({ column: 'X', look: { style: 'neon', columns: 99 } })?.look).toEqual({})
  })
})
