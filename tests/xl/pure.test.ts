import { describe, expect, it } from 'vitest'
import { BASE_PADDING, INDENT_PX, indentOf, indentPadding, MAX_INDENT } from '../../src/xl/indent'
import { readRecent, RECENT_DEFAULT, withRecent, writeRecent } from '../../src/xl/recent'
import { recommendPivots } from '../../src/xl/recommend-pivots'
import { seriesValues } from '../../src/xl/series'
import { countSheet, workbookStatistics } from '../../src/xl/stats'

describe('indent', () => {
  it('is padding on the aligned side, one step at a time, between none and fifteen', () => {
    expect(indentPadding(0)).toBeNull()
    expect(indentPadding(1)).toEqual({ ...BASE_PADDING, l: BASE_PADDING.l + INDENT_PX })
    expect(indentPadding(2, 3)).toEqual({ ...BASE_PADDING, r: BASE_PADDING.r + 2 * INDENT_PX })
    expect(indentOf({ pd: indentPadding(4)! })).toBe(4)
    expect(indentOf({ pd: indentPadding(4, 3)!, ht: 3 })).toBe(4)
    expect(indentOf(null)).toBe(0)
    expect(indentOf({ pd: BASE_PADDING })).toBe(0)
    expect(indentOf({ pd: indentPadding(99)! })).toBe(MAX_INDENT)
    expect(indentPadding(-3)).toBeNull()
  })
})

describe('fill series', () => {
  it('fills linear and growth series over the cells given', () => {
    expect(seriesValues({ start: 1, step: 2.5, count: 5, type: 'linear' })).toEqual([1, 3.5, 6, 8.5, 11])
    expect(seriesValues({ start: 0.1, step: 0.1, count: 4, type: 'linear' })).toEqual([0.1, 0.2, 0.3, 0.4])
    expect(seriesValues({ start: 2, step: 3, count: 4, type: 'growth' })).toEqual([2, 6, 18, 54])
    expect(seriesValues({ start: 10, step: -4, count: 4, type: 'linear' })).toEqual([10, 6, 2, -2])
  })

  it('stops at the stop value, in the direction of the step', () => {
    expect(seriesValues({ start: 2, step: 3, stop: 100, count: 1000, type: 'growth' })).toEqual([2, 6, 18, 54])
    expect(seriesValues({ start: 1, step: 1, stop: 3, count: 10, type: 'linear' })).toEqual([1, 2, 3])
    expect(seriesValues({ start: 10, step: -5, stop: 0, count: 10, type: 'linear' })).toEqual([10, 5, 0])
    expect(seriesValues({ start: 5, step: 1, stop: 1, count: 10, type: 'linear' })).toEqual([])
    expect(seriesValues({ start: 1, step: 1, count: 1e9, type: 'linear' }).length).toBe(10_000)
    expect(seriesValues({ start: Number.NaN, step: 1, count: 3, type: 'linear' })).toEqual([])
  })

  it('steps dates by day, weekday, month (keeping month ends) and year', () => {
    const jan31 = 46053 // 31 January 2026, a Saturday
    expect(seriesValues({ start: jan31, step: 1, count: 3, type: 'date', dateUnit: 'day' })).toEqual([46053, 46054, 46055])
    expect(seriesValues({ start: jan31, step: 1, count: 4, type: 'date', dateUnit: 'month' })).toEqual([46053, 46081, 46112, 46142])
    expect(seriesValues({ start: jan31, step: 1, count: 3, type: 'date', dateUnit: 'year' })).toEqual([46053, 46418, 46783])
    // Friday 30 January 2026, then Monday, Tuesday.
    expect(seriesValues({ start: 46052, step: 1, count: 3, type: 'date', dateUnit: 'weekday' })).toEqual([46052, 46055, 46056])
    expect(seriesValues({ start: jan31, step: 2, stop: 46120, count: 10, type: 'date', dateUnit: 'month' })).toEqual([46053, 46112])
  })
})

describe('recently used functions', () => {
  it('keeps the last ten, newest first, without repeats', () => {
    let list: string[] = []
    for (const name of ['sum', 'IF', 'Sum', 'XLOOKUP']) list = withRecent(list, name)
    expect(list).toEqual(['XLOOKUP', 'SUM', 'IF'])
    for (let i = 0; i < 20; i++) list = withRecent(list, `F${i}`)
    expect(list.length).toBe(10)
    expect(list[0]).toBe('F19')
    expect(withRecent(['SUM'], '=evil()')).toEqual(['SUM'])
  })

  it('reads what it wrote, and offers a starting list before anything was used or when the entry is damaged', () => {
    const store = new Map<string, string>()
    const storage = { getItem: (key: string) => store.get(key) ?? null, setItem: (key: string, value: string) => void store.set(key, value) }
    expect(readRecent(storage)).toEqual([...RECENT_DEFAULT])
    writeRecent(['PMT', 'SUM'], storage)
    expect(readRecent(storage)).toEqual(['PMT', 'SUM'])
    store.set('spreads.recentFunctions', '{not json')
    expect(readRecent(storage)).toEqual([...RECENT_DEFAULT])
    store.set('spreads.recentFunctions', JSON.stringify(['<img>', 7]))
    expect(readRecent(storage)).toEqual([...RECENT_DEFAULT])
  })
})

describe('recommended PivotTables', () => {
  const rows = [
    ['Region', 'Product', 'Sales', 'Units'],
    ['East', 'Apples', 120, 3], ['West', 'Pears', 80, 2], ['East', 'Pears', 95, 5], ['North', 'Apples', 60, 1], ['West', 'Apples', 150, 4],
  ]

  it('offers sums by the label columns and a count, with previews', () => {
    const ideas = recommendPivots(rows)
    expect(ideas.map((idea) => idea.title)).toEqual(['Sum of Sales by Product', 'Sum of Sales by Region and Product', 'Count of Product'])
    expect(ideas[0]).toMatchObject({ rows: ['Product'], columns: [], values: [{ column: 'Sales', aggregate: 'sum' }] })
    expect(ideas[0].preview).toEqual([['Product', 'Sum of Sales'], ['Apples', '330'], ['Pears', '175']])
    expect(ideas[1]).toMatchObject({ rows: ['Region'], columns: ['Product'] })
    expect(ideas[2].preview).toEqual([['Product', 'Count of Product'], ['Apples', '3'], ['Pears', '2']])
  })

  it('has nothing for data without a header and labels that repeat', () => {
    expect(recommendPivots([])).toEqual([])
    expect(recommendPivots([['Only a header']])).toEqual([])
    expect(recommendPivots([['Id', 'Amount'], [1, 10], [2, 20]])).toEqual([])
    // Every label different: nothing to group.
    expect(recommendPivots([['Name'], ['a']])).toEqual([])
  })

  it('counts when there is no number column, treats date columns as labels and cuts long previews', () => {
    expect(recommendPivots([['Kind'], ['a'], ['b'], ['a']]).map((idea) => idea.title)).toEqual(['Count of Kind'])
    const dated = recommendPivots([['When', 'Amount'], [46053, 5], [46053, 7], [46081, 1]], [true, false])
    expect(dated[0]).toMatchObject({ title: 'Sum of Amount by When', rows: ['When'] })
    const many = recommendPivots([['Key', 'N'], ...Array.from({ length: 12 }, (_, i) => [`k${i % 6}`, i])])
    expect(many[0].preview.length).toBe(6)
    expect(many[0].preview.at(-1)).toEqual(['…', '…'])
  })
})

describe('workbook statistics', () => {
  it('counts cells with data, formulas and the end of the sheet', () => {
    const sheet = { name: 'S', cellData: { 0: { 0: { v: 1 }, 1: { v: '' } }, 4: { 2: { f: '=A1' }, 3: { v: 'x' }, 5: null }, 9: { 0: { s: 'style-only' } as never } } }
    expect(countSheet(sheet)).toEqual({ name: 'S', endOfSheet: 'D5', cellsWithData: 3, formulas: 1 })
    expect(countSheet({ name: 'Empty' })).toEqual({ name: 'Empty', endOfSheet: 'A1', cellsWithData: 0, formulas: 0 })
    expect(countSheet({ name: 'Wide', cellData: { 0: { 27: { v: 1 } } } }).endOfSheet).toBe('AB1')
  })

  it('adds up the workbook and reports the sheet in view', () => {
    const stats = workbookStatistics(
      [{ name: 'One', cellData: { 0: { 0: { v: 1 } } } }, { name: 'Two', cellData: { 1: { 1: { f: '=1' }, 2: { si: 'x' } } } }],
      1,
      { tables: [1, 0], charts: [0, 2], comments: [3, 1] },
    )
    expect(stats.sheet).toEqual({ name: 'Two', endOfSheet: 'C2', cellsWithData: 2, formulas: 2, tables: 0, charts: 2, comments: 1 })
    expect(stats.workbook).toEqual({ sheets: 2, cellsWithData: 3, formulas: 2, tables: 1, charts: 2, comments: 4 })
  })
})
