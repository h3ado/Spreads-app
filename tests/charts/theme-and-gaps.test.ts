import { afterEach, describe, expect, it } from 'vitest'
import { buildOption, setChartTheme } from '../../src/charts/options'
import { paletteColor, THEME } from '../../src/charts/options/common'
import { totalIndexes } from '../../src/charts/options/waterfall'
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
