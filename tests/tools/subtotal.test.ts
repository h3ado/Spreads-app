import { describe, expect, it } from 'vitest'
import type { Grid } from '../../src/tools/shared/cells'
import { isGrouped, planSubtotals, SUBTOTAL_FUNCTIONS, subtotalRows } from '../../src/tools/subtotal/logic'

const SALES: Grid = [
  ['Region', 'Rep', 'Sales'],
  ['East', 'Ann', 100],
  ['East', 'Bob', 150],
  ['West', 'Cy', 200],
  ['West', 'Di', 50],
  ['West', 'Ed', 25],
]

describe('planSubtotals', () => {
  it('adds a summary row after each group and a grand total', () => {
    const plan = planSubtotals(SALES, { groupBy: 0, function: 'sum', columns: [2] })
    expect(plan.groups).toBe(2)
    expect(plan.height).toBe(9)
    expect(plan.rows).toEqual([
      { at: 3, label: 'East Total', formulas: { 2: '=SUBTOTAL(9,C2:C3)' }, grand: false },
      { at: 7, label: 'West Total', formulas: { 2: '=SUBTOTAL(9,C5:C7)' }, grand: false },
      { at: 8, label: 'Grand Total', formulas: { 2: '=SUBTOTAL(9,C2:C8)' }, grand: true },
    ])
    // Detail rows are two levels deep, group summaries one, the grand total none: Excel's 1-2-3 outline.
    expect(plan.levels).toEqual([[1, 2, 2], [3, 3, 1], [4, 6, 2], [7, 7, 1]])
  })

  it('writes references relative to where the block sits on the sheet', () => {
    const plan = planSubtotals(SALES, { groupBy: 0, function: 'average', columns: [2] }, { row: 9, column: 3 })
    expect(plan.rows[0].formulas).toEqual({ 2: '=SUBTOTAL(1,F11:F12)' })
    expect(plan.rows[0].label).toBe('East Average')
    expect(plan.rows[2].label).toBe('Grand Average')
  })

  it('can place summaries above the data', () => {
    const plan = planSubtotals(SALES, { groupBy: 0, function: 'sum', columns: [2], summaryBelow: false })
    expect(plan.rows).toEqual([
      { at: 1, label: 'Grand Total', formulas: { 2: '=SUBTOTAL(9,C3:C9)' }, grand: true },
      { at: 2, label: 'East Total', formulas: { 2: '=SUBTOTAL(9,C4:C5)' }, grand: false },
      { at: 5, label: 'West Total', formulas: { 2: '=SUBTOTAL(9,C7:C9)' }, grand: false },
    ])
    expect(plan.levels).toEqual([[2, 2, 1], [3, 4, 2], [5, 5, 1], [6, 8, 2]])
  })

  it('subtotals several columns and uses every function number', () => {
    const plan = planSubtotals(SALES, { groupBy: 0, function: 'max', columns: [1, 2] })
    expect(plan.rows[0].formulas).toEqual({ 1: '=SUBTOTAL(4,B2:B3)', 2: '=SUBTOTAL(4,C2:C3)' })
    expect(SUBTOTAL_FUNCTIONS.map((f) => [f.id, f.number])).toEqual([
      ['sum', 9], ['count', 3], ['average', 1], ['max', 4], ['min', 5], ['product', 6], ['countNumbers', 2], ['stdDev', 7], ['var', 10],
    ])
  })

  it('compares keys without regard to case and keeps numbers apart from text', () => {
    const grid: Grid = [['K', 'V'], ['east', 1], ['EAST', 2], [1, 3], ['1', 4], [null, 5], ['', 6]]
    const plan = planSubtotals(grid, { groupBy: 0, function: 'sum', columns: [1] })
    expect(plan.rows.map((row) => row.label)).toEqual(['east Total', '1 Total', '1 Total', 'Total', 'Grand Total'])
  })

  it('gives unsorted data one subtotal per stretch', () => {
    const grid: Grid = [['K', 'V'], ['a', 1], ['b', 2], ['a', 3]]
    expect(planSubtotals(grid, { groupBy: 0, function: 'sum', columns: [1] }).groups).toBe(3)
    expect(isGrouped(grid, 0)).toBe(false)
    expect(isGrouped(SALES, 0)).toBe(true)
    expect(isGrouped([['K'], ['a'], ['A'], ['b']], 0)).toBe(true)
  })

  it('handles a single data row and a header-only block', () => {
    const one = planSubtotals([['K', 'V'], ['a', 1]], { groupBy: 0, function: 'count', columns: [1] })
    expect(one.rows.map((row) => [row.at, row.label, row.formulas[1]])).toEqual([[2, 'a Count', '=SUBTOTAL(3,B2:B2)'], [3, 'Grand Count', '=SUBTOTAL(3,B2:B3)']])
    expect(planSubtotals([['K', 'V']], { groupBy: 0, function: 'sum', columns: [1] })).toEqual({ rows: [], levels: [], height: 1, groups: 0 })
  })

  it('plans 100,000 rows quickly with compact levels', () => {
    const grid: Grid = [['K', 'V']]
    for (let i = 0; i < 100000; i++) grid.push([`g${Math.floor(i / 50)}`, i])
    const started = performance.now()
    const plan = planSubtotals(grid, { groupBy: 0, function: 'sum', columns: [1] })
    expect(performance.now() - started).toBeLessThan(500)
    expect(plan.groups).toBe(2000)
    expect(plan.rows.length).toBe(2001)
    expect(plan.levels.length).toBe(4000)
  })
})

describe('subtotalRows', () => {
  it('finds rows holding a SUBTOTAL formula', () => {
    const formulas = [[null, null], [null, '=SUBTOTAL(9,B2:B3)'], [null, '=SUM(B2:B3)'], ['= subtotal (1,A1:A2)', null], [null, '=B2+SUBTOTAL(9,B2:B3)']]
    expect(subtotalRows(formulas)).toEqual([1, 3])
  })
})
