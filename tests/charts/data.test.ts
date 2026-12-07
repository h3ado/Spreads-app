import { describe, expect, it } from 'vitest'
import { buildTable, pointCount } from '../../src/charts/data'
import { REGIONS, tableOf } from './helpers'

describe('buildTable: headers and categories', () => {
  it('reads a header row and a label column', () => {
    const table = tableOf(REGIONS)
    expect(table.orientation).toBe('columns')
    expect(table.hasHeaders).toBe(true)
    expect(table.hasCategories).toBe(true)
    expect(table.categoryKind).toBe('text')
    expect(table.categoryName).toBe('Region')
    expect(table.categories).toEqual(['North', 'South', 'East', 'West'])
    expect(table.series.map((s) => s.name)).toEqual(['Q1', 'Q2', 'Q3'])
    expect(table.series[0].values).toEqual([12000, 9000, 14000, 7000])
    expect(table.series[2].values).toEqual([17500, 10500, 16000, 12000])
    expect(table.rowCount).toBe(4)
  })

  it('treats numbers only as unnamed series without categories', () => {
    const table = tableOf([[1, 2], [3, 4], [5, 6]])
    expect(table.hasHeaders).toBe(false)
    expect(table.hasCategories).toBe(false)
    expect(table.categoryKind).toBe('index')
    expect(table.categories).toEqual(['1', '2', '3'])
    expect(table.series.map((s) => s.name)).toEqual(['Series 1', 'Series 2'])
    expect(table.series[1].values).toEqual([2, 4, 6])
  })

  it('accepts numeric headers when the corner cell is blank', () => {
    const table = tableOf([[null, 2021, 2022], ['A', 1, 2], ['B', 3, 4]])
    expect(table.hasHeaders).toBe(true)
    expect(table.series.map((s) => s.name)).toEqual(['2021', '2022'])
    expect(table.categories).toEqual(['A', 'B'])
  })

  it('does not take a first row of numbers for headers', () => {
    const table = tableOf([['a', 1], ['b', 2], ['c', 3]])
    expect(table.hasHeaders).toBe(false)
    expect(table.categories).toEqual(['a', 'b', 'c'])
    expect(table.series[0].values).toEqual([1, 2, 3])
  })

  it('uses a column of years as categories, written without separators', () => {
    const table = tableOf([['Year', 'Sales'], [2020, 5], [2021, 6], [2022, 7]])
    expect(table.hasCategories).toBe(true)
    expect(table.categoryKind).toBe('number')
    expect(table.categories).toEqual(['2020', '2021', '2022'])
    expect(table.categoryValues).toEqual([2020, 2021, 2022])
    expect(table.series).toHaveLength(1)
  })

  it('keeps an ordinary first number column as a series', () => {
    const table = tableOf([['x', 'y'], [3, 5], [1, 6], [2, 7]])
    expect(table.hasCategories).toBe(false)
    expect(table.series.map((s) => s.name)).toEqual(['x', 'y'])
  })

  it('honours explicit header and category settings', () => {
    const table = tableOf(REGIONS, { headers: false, categories: false })
    expect(table.hasHeaders).toBe(false)
    expect(table.hasCategories).toBe(false)
    // The label column has no numbers, so it is not a series; the header row becomes a gap.
    expect(table.series).toHaveLength(3)
    expect(table.series[0].values).toEqual([null, 12000, 9000, 14000, 7000])
    expect(table.series[0].name).toBe('Series 1')
  })

  it('joins several label columns and exposes them as hierarchy levels', () => {
    const table = tableOf([
      ['Region', 'Product', 'Sales'],
      ['East', 'Apples', 1],
      [null, 'Pears', 2],
      ['West', 'Apples', 3],
    ])
    expect(table.levels.map((level) => level.name)).toEqual(['Region', 'Product'])
    // An outer label written once per group is carried down.
    expect(table.levels[0].values).toEqual(['East', 'East', 'West'])
    expect(table.categories).toEqual(['East · Apples', 'East · Pears', 'West · Apples'])
    expect(table.series[0].values).toEqual([1, 2, 3])
  })
})

describe('buildTable: orientation', () => {
  it('reads series from rows when the range is wider than tall', () => {
    const table = tableOf([[null, 'Jan', 'Feb', 'Mar', 'Apr'], ['Sales', 1, 2, 3, 4], ['Costs', 5, 6, 7, 8]])
    expect(table.orientation).toBe('rows')
    expect(table.categories).toEqual(['Jan', 'Feb', 'Mar', 'Apr'])
    expect(table.series.map((s) => s.name)).toEqual(['Sales', 'Costs'])
    expect(table.series[1].values).toEqual([5, 6, 7, 8])
  })

  it('reads series from columns when the range is square or taller', () => {
    expect(tableOf([['a', 1, 2], ['b', 3, 4], ['c', 5, 6]]).orientation).toBe('columns')
  })

  it('can be forced either way', () => {
    const rows = tableOf(REGIONS, { orientation: 'rows' })
    expect(rows.orientation).toBe('rows')
    expect(rows.categories).toEqual(['Q1', 'Q2', 'Q3'])
    expect(rows.series.map((s) => s.name)).toEqual(['North', 'South', 'East', 'West'])
    expect(rows.series[0].values).toEqual([12000, 15000, 17500])
  })
})

describe('buildTable: cell kinds', () => {
  it('turns blanks, text, booleans and errors into gaps', () => {
    const table = tableOf([['k', 'v'], ['a', 1], ['b', null], ['c', '#N/A'], ['d', 'n/a'], ['e', '#DIV/0!'], ['f', true], ['g', 5]])
    expect(table.series[0].values).toEqual([1, null, null, null, null, null, 5])
    expect(table.categories).toHaveLength(7)
  })

  it('formats date serials on the category axis and keeps the raw values', () => {
    const table = tableOf([['Date', 'Price'], [45000, 10], [45001, 11], [45002, 12]], {}, { 0: 'yyyy-mm-dd', 1: '#,##0.00' })
    expect(table.categoryKind).toBe('date')
    expect(table.categoryFormat).toBe('yyyy-mm-dd')
    expect(table.categories).toEqual(['2023-03-15', '2023-03-16', '2023-03-17'])
    expect(table.categoryValues).toEqual([45000, 45001, 45002])
    expect(table.series).toHaveLength(1)
    expect(table.series[0].format).toBe('#,##0.00')
  })

  it('leaves hidden rows and columns out, as Excel does', () => {
    const table = buildTable({ values: REGIONS, hiddenRows: new Set([2]), hiddenColumns: new Set([2]) })
    expect(table.categories).toEqual(['North', 'East', 'West'])
    expect(table.series.map((s) => s.name)).toEqual(['Q1', 'Q3'])
    expect(table.series[0].values).toEqual([12000, 14000, 7000])
  })

  it('ignores empty rows and columns around the data', () => {
    const table = tableOf([['k', 'v', null], ['a', 1, null], ['b', 2, null], [null, null, null], [null, null, null]])
    expect(table.rowCount).toBe(2)
    expect(table.series).toHaveLength(1)
  })

  it('returns an empty table for an empty range', () => {
    const table = tableOf([[null, null], [null, null]])
    expect(table.series).toEqual([])
    expect(table.rowCount).toBe(0)
    expect(pointCount(table)).toBe(0)
  })

  it('counts points as rows times series', () => {
    expect(pointCount(tableOf(REGIONS))).toBe(12)
  })
})
