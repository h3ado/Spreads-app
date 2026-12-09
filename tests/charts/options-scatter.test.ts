import { describe, expect, it } from 'vitest'
import { buildOption } from '../../src/charts/options'
import { LARGE_THRESHOLD } from '../../src/charts/options/common'
import { defaultTrendline, migrateSpec } from '../../src/charts/model'
import { bubbleScale, xyData } from '../../src/charts/options/scatter'
import { trendEquation } from '../../src/charts/trend'
import { tableOptionsOf } from '../../src/charts/model'
import { axis, emptyMessage, seriesOfType, specOf, tableOf } from './helpers'

const xy = tableOf([['Height', 'Weight'], [1, 2], [2, 3], [3, 5], [4, 4], [5, 6]])

describe('scatter charts', () => {
  it('pairs the first column as X with each other column as Y on two value axes', () => {
    const table = tableOf([['x', 'a', 'b'], [3, 30, 300], [1, 10, 100], [2, 20, null]])
    const option = buildOption(specOf('scatter', 'markers'), table)
    expect(option.series.map((s) => s.type)).toEqual(['scatter', 'scatter'])
    expect(option.series.map((s) => s.name)).toEqual(['a', 'b'])
    expect(option.series[0].data).toEqual([[3, 30], [1, 10], [2, 20]])
    // A row without a Y value is left out rather than plotted at zero.
    expect(option.series[1].data).toEqual([[3, 300], [1, 100]])
    expect(axis(option, 'xAxis').type).toBe('value')
    expect(axis(option, 'yAxis').type).toBe('value')
  })

  it('names the axes from the headers when the first column is read as X', () => {
    const table = tableOf([['Height', 'Weight'], [1.6, 55], [1.7, 68], [1.82, 80]], tableOptionsOf(specOf('scatter')))
    const option = buildOption(specOf('scatter'), table)
    expect(option.series).toHaveLength(1)
    expect(option.series[0].data).toEqual([[1.6, 55], [1.7, 68], [1.82, 80]])
    expect(axis(option, 'xAxis').name).toBe('Height')
    expect(axis(option, 'yAxis').name).toBe('Weight')
    // The axes name the one cloud of points, so there is no automatic title or legend.
    expect(option.title).toBeUndefined()
    expect(option.legend).toBeUndefined()
    const spec = specOf('scatter')
    spec.axes.x = { ...spec.axes.x, title: 'Metres' }
    expect(axis(buildOption(spec, table), 'xAxis').name).toBe('Metres')
  })

  it('writes years on X without thousands separators', () => {
    const table = tableOf([['Year', 'Sales'], [2019, 5], [2020, 6], [2021, 4]], tableOptionsOf(specOf('scatter')))
    expect(axis(buildOption(specOf('scatter'), table), 'xAxis').axisLabel.formatter?.(2020)).toBe('2020')
  })

  it('plots a single column against its position', () => {
    const data = xyData(specOf('scatter'), tableOf([[5], [7], [6]]))
    expect(data.series[0].points).toEqual([[1, 5], [2, 7], [3, 6]])
  })

  it('uses date categories as X and formats the axis as dates', () => {
    const table = tableOf([['Date', 'Price'], [45000, 10], [45010, 12]], {}, { 0: 'yyyy-mm-dd' })
    const option = buildOption(specOf('scatter'), table)
    expect(option.series[0].data).toEqual([[45000, 10], [45010, 12]])
    expect(axis(option, 'xAxis').axisLabel.formatter?.(45000)).toBe('2023-03-15')
  })

  it('connects points with straight lines in the lines variant', () => {
    const option = buildOption(specOf('scatter', 'lines'), xy)
    expect(option.series[0]).toMatchObject({ type: 'line', showSymbol: true })
    expect(option.series[0].smooth).toBeUndefined()
  })

  it('adds a regression line with its equation and R²', () => {
    const option = buildOption(specOf('scatter', 'markers', { series: { 1: { trendline: { ...defaultTrendline('linear'), showEquation: true, showR2: true } } } }), xy)
    expect(option.series.map((s) => s.type)).toEqual(['scatter', 'line'])
    const trend = option.series[1] as unknown as { name: string; data: unknown[]; trend: { coefficients: number[]; r2: number; label: string } }
    expect(trend.name).toBe('Linear (Weight)')
    expect(trend.trend.coefficients[1]).toBeCloseTo(0.9, 12)
    expect(trend.trend.coefficients[0]).toBeCloseTo(1.3, 12)
    expect(trend.trend.r2).toBeCloseTo(0.81, 12)
    expect(trend.trend.label).toBe('y = 0.9x + 1.3\nR² = 0.8100')
    // The line runs from the smallest to the largest X.
    const [x0, y0] = trend.data[0] as number[]
    const [x1, y1] = (trend.data[1] as { value: number[] }).value
    expect([x0, x1]).toEqual([1, 5])
    expect(y0).toBeCloseTo(2.2, 12)
    expect(y1).toBeCloseTo(5.8, 12)
  })

  it('reads the old chart-wide trendline as a per-series one', () => {
    const old = migrateSpec({ version: 1, type: 'scatter', source: { sheetId: 's', range: { startRow: 0, endRow: 3, startColumn: 0, endColumn: 1 } }, options: { trendline: true } })!
    expect(old.series[0].trendline).toMatchObject({ type: 'linear', showEquation: true, showR2: true })
    expect(trendEquation({ type: 'linear', coefficients: [-3.5, 2], r2: 1, n: 3, at: () => 0 })).toBe('y = 2x − 3.5')
  })


  it('draws large clouds in one pass', () => {
    const rows = Array.from({ length: LARGE_THRESHOLD + 10 }, (_, i) => [i * 1.5, (i * 7) % 13])
    const option = buildOption(specOf('scatter'), tableOf(rows))
    expect(option.series[0]).toMatchObject({ type: 'scatter', large: true })
    expect(option.animation).toBe(false)
  })

  it('shows a message without numbers', () => {
    expect(emptyMessage(buildOption(specOf('scatter'), tableOf([['a'], ['b']])))).toMatch(/two columns/)
  })
})

describe('bubble charts', () => {
  const table = tableOf([['x', 'y', 'size'], [1, 10, 4], [2, 20, 16], [3, 15, 0], [4, 5, null]])

  it('takes X, Y and size from three columns and drops rows without a size', () => {
    const option = buildOption(specOf('bubble'), table)
    expect(seriesOfType(option, 'scatter')).toHaveLength(1)
    expect(option.series[0].name).toBe('y')
    expect(option.series[0].data).toEqual([[1, 10, 4], [2, 20, 16]])
  })

  it('scales bubble area, not diameter, with the value', () => {
    const scale = bubbleScale(16)
    expect(scale(16)).toBe(44)
    expect(scale(4)).toBe(22)
    expect(scale(0.0001)).toBe(6)
    const size = buildOption(specOf('bubble'), table).series[0].symbolSize as (value: number[]) => number
    expect(size([2, 20, 16])).toBe(44)
    expect(size([1, 10, 4])).toBe(22)
  })

  it('pairs further columns as Y and size of more series', () => {
    const wide = tableOf([['x', 'y1', 's1', 'y2', 's2'], [1, 2, 3, 4, 5], [2, 3, 4, 5, 6], [3, 4, 5, 6, 7], [4, 5, 6, 7, 8], [5, 6, 7, 8, 9]])
    const data = xyData(specOf('bubble'), wide)
    expect(data.series.map((s) => s.source.name)).toEqual(['y1', 'y2'])
    expect(data.series[1].points[0]).toEqual([1, 4, 5])
  })

  it('ignores trendlines', () => {
    const option = buildOption(specOf('bubble', 'default', { series: { 0: { trendline: defaultTrendline() } } }), table)
    expect(option.series).toHaveLength(1)
  })
})
