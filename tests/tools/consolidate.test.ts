import { describe, expect, it } from 'vitest'
import { aggregate, consolidate, CONSOLIDATE_FUNCTIONS, linkedLayout } from '../../src/tools/consolidate/logic'
import type { Grid } from '../../src/tools/shared/cells'

const Q1: Grid = [
  [null, 'Jan', 'Feb'],
  ['Apples', 10, 20],
  ['Pears', 5, 7],
]
const Q2: Grid = [
  [null, 'Feb', 'Mar'],
  ['pears', 1, 2],
  ['Plums', 4, 8],
  ['Apples', 100, 200],
]

describe('aggregate', () => {
  const values = [4, 8, 'text', null, 6, true]

  it('computes every function like its worksheet counterpart', () => {
    expect(aggregate('sum', values)).toBe(18)
    expect(aggregate('count', values)).toBe(5)
    expect(aggregate('countNumbers', values)).toBe(3)
    expect(aggregate('average', values)).toBe(6)
    expect(aggregate('max', values)).toBe(8)
    expect(aggregate('min', values)).toBe(4)
    expect(aggregate('product', values)).toBe(192)
    expect(aggregate('var', values)).toBe(4)
    expect(aggregate('stdDev', values)).toBe(2)
  })

  it('returns nothing when there is nothing to combine', () => {
    expect(aggregate('sum', ['a', null])).toBeNull()
    expect(aggregate('count', [null, ''])).toBeNull()
    expect(aggregate('stdDev', [5])).toBeNull()
    expect(aggregate('average', [])).toBeNull()
  })

  it('lists a formula name for every function', () => {
    expect(CONSOLIDATE_FUNCTIONS.map((f) => f.formula)).toEqual(['SUM', 'COUNTA', 'AVERAGE', 'MAX', 'MIN', 'PRODUCT', 'COUNT', 'STDEV', 'VAR'])
  })
})

describe('consolidate', () => {
  it('combines by position', () => {
    const result = consolidate([[[1, 2], [3, 4]], [[10, 20, 30], [null, 'x']], [[100]]], { function: 'sum' })
    expect(result.grid).toEqual([[111, 22, 30], [3, 4, null]])
    expect(result.labelRows).toBe(0)
    expect(result.labelColumns).toBe(0)
    expect(result.contributions[0][0]).toEqual([{ source: 0, row: 0, column: 0 }, { source: 1, row: 0, column: 0 }, { source: 2, row: 0, column: 0 }])
  })

  it('combines by both labels, matching without regard to case and in order of first appearance', () => {
    const result = consolidate([Q1, Q2], { function: 'sum', topRow: true, leftColumn: true })
    expect(result.grid).toEqual([
      [null, 'Jan', 'Feb', 'Mar'],
      ['Apples', 10, 120, 200],
      ['Pears', 5, 8, 2],
      ['Plums', null, 4, 8],
    ])
    expect(result.labelRows).toBe(1)
    expect(result.labelColumns).toBe(1)
  })

  it('combines by top row only: columns by label, rows by position', () => {
    const result = consolidate([Q1, Q2], { function: 'max', topRow: true })
    // The label column is ordinary data here; text is ignored by Max, so it comes out empty.
    expect(result.grid).toEqual([
      [null, 'Jan', 'Feb', 'Mar'],
      [null, 10, 20, 2],
      [null, 5, 7, 8],
      [null, null, 100, 200],
    ])
  })

  it('combines by left column only: rows by label, columns by position', () => {
    const result = consolidate([Q1.slice(1), Q2.slice(1)], { function: 'average', leftColumn: true })
    expect(result.grid).toEqual([['Apples', 55, 110], ['Pears', 3, 4.5], ['Plums', 4, 8]])
  })

  it('counts and handles duplicate labels inside one source', () => {
    const source: Grid = [['k', 'v'], ['a', 1], ['a', 2], ['b', 'text']]
    expect(consolidate([source], { function: 'sum', topRow: true, leftColumn: true }).grid).toEqual([[null, 'v'], ['a', 3], ['b', null]])
    expect(consolidate([source], { function: 'count', topRow: true, leftColumn: true }).grid).toEqual([[null, 'v'], ['a', 2], ['b', 1]])
  })

  it('handles numeric labels, single cells and empty sources', () => {
    expect(consolidate([[[2023, 5]], [['2023', 7]], [[2023, 1]]], { function: 'sum', leftColumn: true }).grid).toEqual([[2023, 6], ['2023', 7]])
    expect(consolidate([[[5]], [[6]]], { function: 'product' }).grid).toEqual([[30]])
    expect(consolidate([[], [[1]]], { function: 'sum' }).grid).toEqual([[1]])
    expect(consolidate([], { function: 'sum' }).grid).toEqual([])
  })

  it('keeps full precision', () => {
    expect(consolidate([[[0.1]], [[0.2]]], { function: 'sum' }).grid[0][0]).toBe(0.1 + 0.2)
  })
})

describe('linkedLayout', () => {
  it('puts one detail row per contributing source row above each summary row', () => {
    const rows = linkedLayout(consolidate([Q1, Q2], { function: 'sum', topRow: true, leftColumn: true }))
    expect(rows.map((row) => [row.kind, row.resultRow, row.source ?? null, row.sourceRow ?? null])).toEqual([
      ['label', 0, null, null],
      ['detail', 1, 0, 1], ['detail', 1, 1, 3], ['summary', 1, null, null],
      ['detail', 2, 0, 2], ['detail', 2, 1, 1], ['summary', 2, null, null],
      ['detail', 3, 1, 2], ['summary', 3, null, null],
    ])
    // The first Apples detail row references Q1's Jan and Feb cells and nothing for Mar.
    expect(rows[1].cells).toEqual([[], [{ source: 0, row: 1, column: 1 }], [{ source: 0, row: 1, column: 2 }], []])
    expect(rows[3].values).toEqual(['Apples', null, null, null])
    expect(rows[0].values).toEqual([null, 'Jan', 'Feb', 'Mar'])
  })
})
