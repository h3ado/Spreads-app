import { describe, expect, it } from 'vitest'
import { buildOption } from '../../src/charts/options'
import { THEME } from '../../src/charts/options/common'
import { guessTotals } from '../../src/charts/options/waterfall'
import { axis, emptyMessage, seriesOfType, specOf, tableOf } from './helpers'

const bridge = tableOf([
  ['Step', 'Amount'],
  ['Opening balance', 100],
  ['Sales', 40],
  ['Costs', -65],
  ['Tax', -90],
  ['Grant', 30],
  ['Closing balance', 15],
])

interface Bar { value: Array<number | null>; itemStyle?: { color: string }; kind?: string }

describe('waterfall charts', () => {
  it('floats rises and falls on the running total, in their own colours', () => {
    const option = buildOption(specOf('waterfall'), bridge)
    const bars = seriesOfType(option, 'custom')[0].data as Bar[]
    expect(bars.map((bar) => bar.value)).toEqual([
      [0, 0, 100, 100],
      [1, 100, 140, 40],
      [2, 140, 75, -65],
      // The running total goes below zero here.
      [3, 75, -15, -90],
      [4, -15, 15, 30],
      [5, 15, 30, 15],
    ])
    expect(bars.map((bar) => bar.kind)).toEqual(['increase', 'increase', 'decrease', 'decrease', 'increase', 'increase'])
    expect(bars[1].itemStyle?.color).toBe(THEME.increase)
    expect(bars[2].itemStyle?.color).toBe(THEME.decrease)
    expect(seriesOfType(option, 'custom')[0].encode).toEqual({ x: 0, y: [1, 2] })
    expect(axis(option, 'xAxis').data).toHaveLength(6)
  })

  it('draws marked totals from zero and restarts from them', () => {
    const option = buildOption(specOf('waterfall', 'default', { options: { totals: [0, 5] } as never }), bridge)
    const bars = seriesOfType(option, 'custom')[0].data as Bar[]
    expect(bars[0]).toMatchObject({ value: [0, 0, 100, 100], kind: 'total' })
    expect(bars[5]).toMatchObject({ value: [5, 0, 15, 15], kind: 'total' })
    expect(bars[0].itemStyle?.color).toBe(THEME.total)
    // The legend names only the kinds of bar that are present.
    expect((option.legend as { data: string[] }).data).toEqual(['Increase', 'Decrease', 'Total'])
  })

  it('lists only the kinds present in the legend', () => {
    const rising = tableOf([['k', 'v'], ['a', 1], ['b', 2], ['c', 3]])
    expect((buildOption(specOf('waterfall'), rising).legend as { data: string[] }).data).toEqual(['Increase'])
  })

  it('leaves a gap for a blank step', () => {
    const gappy = tableOf([['k', 'v'], ['a', 10], ['b', null], ['c', -4]])
    const bars = seriesOfType(buildOption(specOf('waterfall'), gappy), 'custom')[0].data as Bar[]
    expect(bars[1].value).toEqual([1, null, null, null])
    expect(bars[2].value).toEqual([2, 10, 6, -4])
  })

  it('guesses totals from their labels', () => {
    expect(guessTotals(['Opening balance', 'Sales', 'Costs', 'Subtotal', 'Tax', 'Net income', 'Total', 'Totally unrelated?'])).toEqual([0, 3, 5, 6])
    expect(guessTotals(['Jan', 'Feb', 'Mar'])).toEqual([])
  })

  it('shows a message without numbers', () => {
    expect(emptyMessage(buildOption(specOf('waterfall'), tableOf([['a'], ['b']])))).toMatch(/one column/)
  })
})
