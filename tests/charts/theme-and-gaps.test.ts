import { afterEach, describe, expect, it } from 'vitest'
import { buildOption, setChartTheme } from '../../src/charts/options'
import { paletteColor, THEME } from '../../src/charts/options/common'
import { totalIndexes } from '../../src/charts/options/waterfall'
import { buildTable, combineAreas } from '../../src/charts/data'
import { resolveTheme } from '../../src/charts/theme'
import { REGIONS, specOf, tableOf } from './helpers'

afterEach(() => setChartTheme('light'))

describe('chart theme', () => {
  it('defaults to light and switches every token for dark', () => {
    expect(THEME.surface).toBe('#ffffff')
    const light = buildOption(specOf('column'), tableOf(REGIONS))
    setChartTheme('dark')
    expect(THEME).toMatchObject({ mode: 'dark', surface: '#191919', ink: '#efefef', grid: '#303030' })
    const dark = buildOption(specOf('column'), tableOf(REGIONS))
    // Series hues step to their dark-surface variants; user colours stay.
    expect((dark.series[0].itemStyle as { color: string }).color).toBe('#338ced')
    expect((light.series[0].itemStyle as { color: string }).color).toBe('#257de0')
    expect(paletteColor('default', 1)).toBe('#e76624')
    const custom = buildOption(specOf('column', 'clustered', { series: { 0: { color: '#123456' } } }), tableOf(REGIONS))
    expect((custom.series[0].itemStyle as { color: string }).color).toBe('#123456')
    expect((dark.tooltip as { backgroundColor: string }).backgroundColor).toBe('#191919')
    setChartTheme('light')
    expect(THEME.surface).toBe('#ffffff')
  })
})

describe('chart and plot area', () => {
  it('fills and outlines the chart and the plot', () => {
    const option = buildOption(specOf('column', 'clustered', { chartArea: { fill: '#fafafa', border: '#cccccc' }, plotArea: { fill: '#f0f0f0', border: null } }), tableOf(REGIONS))
    expect(option.backgroundColor).toBe('#fafafa')
    expect((option.graphic as Array<{ style: { stroke: string } }>)[0].style.stroke).toBe('#cccccc')
    expect(option.grid).toMatchObject({ show: true, backgroundColor: '#f0f0f0' })
  })
  it('takes the title from a linked cell', () => {
    const option = buildOption(specOf('column', 'clustered', { title: 'Typed', titleRef: '=Sheet1!A1' }), tableOf(REGIONS), { width: 480, height: 300, linkedTitle: 'From the cell' })
    expect((option.title as { text: string }).text).toBe('From the cell')
  })
})

describe('waterfall totals by category', () => {
  it('finds totals by name, so inserted rows do not move them', () => {
    const spec = specOf('waterfall', 'default', { options: { totals: [2], totalLabels: ['Total'] } as never })
    expect(totalIndexes(spec, ['Start', 'Sales', 'Total'])).toEqual([2])
    expect(totalIndexes(spec, ['Start', 'New row', 'Sales', 'Total'])).toEqual([3])
    expect(totalIndexes(specOf('waterfall', 'default', { options: { totals: [1], totalLabels: [] } as never }), ['a', 'b'])).toEqual([1])
  })
})

describe('theme setting', () => {
  it('follows the OS only when set to system, light by default', () => {
    expect(resolveTheme('light', true)).toBe('light')
    expect(resolveTheme('system', true)).toBe('dark')
    expect(resolveTheme('system', false)).toBe('light')
    expect(resolveTheme('dark', false)).toBe('dark')
  })
})

describe('multi-area sources', () => {
  it('puts areas of the same height side by side, like Excel', () => {
    const names = { values: [['Region'], ['North'], ['South']] }
    const q2 = { values: [['Q2'], [5], [7]], formatAt: () => '0.0' }
    const { input, combined } = combineAreas([names, q2])
    expect(combined).toBe(true)
    expect(input.values).toEqual([['Region', 'Q2'], ['North', 5], ['South', 7]])
    expect(input.formatAt?.(1, 1)).toBe('0.0')
    const table = buildTable(input)
    expect(table.categories).toEqual(['North', 'South'])
    expect(table.series.map((s) => s.name)).toEqual(['Q2'])
  })
  it('stacks areas of the same width, and keeps only the first otherwise', () => {
    const top = { values: [['a', 1], ['b', 2]], hiddenRows: new Set([1]) }
    const bottom = { values: [['c', 3]], hiddenRows: new Set([0]) }
    const { input } = combineAreas([top, bottom])
    expect(input.values).toEqual([['a', 1], ['b', 2], ['c', 3]])
    expect([...(input.hiddenRows ?? [])]).toEqual([1, 2])
    expect(combineAreas([{ values: [[1, 2]] }, { values: [[1], [2], [3]] }]).combined).toBe(false)
  })
})

describe('one-row areas (a header row and one data row picked with Ctrl)', () => {
  const area = (row: number, column: number, ...values: Array<string | number>) => ({ values: [values], at: { row, column } })
  it('stacks areas in the same columns, so the headers label the data', () => {
    const { input, combined } = combineAreas([area(0, 0, 'Region', 'Q1', 'Q2', 'Q3'), area(6, 0, 'South', 5, 7, 9)])
    expect(combined).toBe(true)
    expect(input.values).toEqual([['Region', 'Q1', 'Q2', 'Q3'], ['South', 5, 7, 9]])
    const table = buildTable(input)
    expect(table.categories).toEqual(['Q1', 'Q2', 'Q3'])
    expect(table.series.map((s) => [s.name, s.values])).toEqual([['South', [5, 7, 9]]])
  })
  it('still puts areas in the same rows side by side', () => {
    expect(combineAreas([area(3, 0, 'South', 1), area(3, 5, 5, 7)]).input.values).toEqual([['South', 1, 5, 7]])
  })
})
