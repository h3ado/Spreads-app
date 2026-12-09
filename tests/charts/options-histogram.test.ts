import { describe, expect, it } from 'vitest'
import { buildOption } from '../../src/charts/options'
import { histogramBins, paretoItems } from '../../src/charts/options/histogram'
import { axis, emptyMessage, specOf, tableOf } from './helpers'

const scores = tableOf([['Score'], ...Array.from({ length: 100 }, (_, i) => [i + 1])])

describe('histogram', () => {
  it('bins the first number column automatically on clean edges', () => {
    const bins = histogramBins(specOf('histogram'), scores)
    // Excel's (a, b] bins: 20 is in the first bin, 100 in the last.
    expect(bins.map((bin) => bin.label)).toEqual(['[0, 20]', '(20, 40]', '(40, 60]', '(60, 80]', '(80, 100]'])
    expect(bins.map((bin) => bin.count)).toEqual([20, 20, 20, 20, 20])
    const left = histogramBins(specOf('histogram', 'histogram', { options: { binClosed: 'left' } as never }), scores)
    expect(left.map((bin) => bin.label)).toEqual(['[0, 20)', '[20, 40)', '[40, 60)', '[60, 80)', '[80, 100]'])
    expect(left.map((bin) => bin.count)).toEqual([19, 20, 20, 20, 21])
  })

  it('draws touching bars of counts', () => {
    const option = buildOption(specOf('histogram'), scores)
    expect(option.series.map((s) => s.type)).toEqual(['bar'])
    expect(option.series[0].data).toEqual([20, 20, 20, 20, 20])
    expect(option.series[0].barCategoryGap).toBe('6%')
    expect(axis(option, 'xAxis').data).toHaveLength(5)
    expect(Array.isArray(option.yAxis)).toBe(false)
    expect((option.title as { text: string }).text).toBe('Score')
  })

  it('honours a set bin count and a set bin width', () => {
    const byCount = histogramBins(specOf('histogram', 'histogram', { options: { binRule: 'count', binCount: 4 } as never }), scores)
    expect(byCount).toHaveLength(4)
    expect(byCount.map((bin) => bin.count)).toEqual([25, 25, 25, 25])
    expect(byCount[0]).toMatchObject({ from: 1, to: 25.75 })
    const byWidth = histogramBins(specOf('histogram', 'histogram', { options: { binRule: 'width', binWidth: 50 } as never }), scores)
    expect(byWidth.map((bin) => [bin.from, bin.to, bin.count])).toEqual([[0, 50, 50], [50, 100, 50]])
  })

  it('ignores a category column and skips gaps', () => {
    const table = tableOf([['Name', 'Age'], ['a', 21], ['b', null], ['c', 35], ['d', '#N/A'], ['e', 29]])
    const total = histogramBins(specOf('histogram'), table).reduce((sum, bin) => sum + bin.count, 0)
    expect(total).toBe(3)
  })

  it('labels fractional edges with enough decimals', () => {
    const table = tableOf([['v'], [0.11], [0.12], [0.13], [0.19], [0.21], [0.27], [0.3], [0.34]])
    const bins = histogramBins(specOf('histogram', 'histogram', { options: { binRule: 'width', binWidth: 0.1 } as never }), table)
    expect(bins.map((bin) => bin.label)).toEqual(['[0.1, 0.2]', '(0.2, 0.3]', '(0.3, 0.4]'])
  })

  it('shows a message without numbers', () => {
    expect(emptyMessage(buildOption(specOf('histogram'), tableOf([['a'], ['b']])))).toMatch(/one column/)
  })
})

describe('pareto', () => {
  const defects = tableOf([['Cause', 'Count'], ['Scratch', 12], ['Dent', 30], ['Stain', 6], ['Crack', 48], ['Other', 4]])

  it('ranks categories and adds the cumulative percentage on a second axis', () => {
    const option = buildOption(specOf('histogram', 'pareto'), defects)
    expect(option.series.map((s) => s.type)).toEqual(['bar', 'line'])
    expect(axis(option, 'xAxis').data).toEqual(['Crack', 'Dent', 'Scratch', 'Stain', 'Other'])
    expect(option.series[0].data).toEqual([48, 30, 12, 6, 4])
    const cumulative = option.series[1].data as number[]
    expect(cumulative[0]).toBeCloseTo(48, 10)
    expect(cumulative[1]).toBeCloseTo(78, 10)
    expect(cumulative[4]).toBeCloseTo(100, 10)
    expect(option.series[1].yAxisIndex).toBe(1)
    expect(axis(option, 'yAxis', 1)).toMatchObject({ min: 0, max: 100, position: 'right' })
    expect((option.legend as { data: string[] }).data).toEqual(['Count', 'Cumulative %'])
  })

  it('ranks histogram bins when there are only numbers', () => {
    const items = paretoItems(specOf('histogram', 'pareto'), scores)
    expect(items.map((item) => item.value)).toEqual([20, 20, 20, 20, 20])
    expect(items[0].label).toBe('[0, 20]')
    expect(items[4].cumulative).toBeCloseTo(100, 10)
  })
})
