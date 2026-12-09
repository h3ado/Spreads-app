import { describe, expect, it } from 'vitest'
import { defaultErrorBars, defaultLabel, defaultTrendline } from '../../src/charts/model'
import { buildOption } from '../../src/charts/options'
import { barSpacing, serialToTime, usesDateAxis } from '../../src/charts/options/cartesian'
import { labelText, pointData, trendName } from '../../src/charts/options/extras'
import { axis, REGIONS, specOf, tableOf } from './helpers'

const table = tableOf(REGIONS)
type Custom = { type: string; data: number[][]; renderItem: (p: unknown, api: unknown) => { children: Array<{ shape: Record<string, number> }> }; errorBars?: unknown }

describe('trendlines on category charts', () => {
  it('fits against 1, 2, 3… on an overlay value axis', () => {
    const spec = specOf('column', 'clustered', { series: { 0: { trendline: { ...defaultTrendline('linear'), showEquation: true } } } })
    const option = buildOption(spec, table)
    const trend = option.series.find((s) => s.name === 'Linear (Q1)') as unknown as { xAxisIndex: number; trend: { coefficients: number[] }; data: unknown[] }
    expect(trend.xAxisIndex).toBe(1)
    // Q1: 12000, 9000, 14000, 7000 against 1..4.
    expect(trend.trend.coefficients[1]).toBeCloseTo(-1000, 8)
    expect(trend.trend.coefficients[0]).toBeCloseTo(13000, 8)
    expect(axis(option, 'xAxis', 1)).toMatchObject({ type: 'value', show: false, min: 0.5, max: 4.5 })
    expect((option.legend as { data: string[] }).data).toContain('Linear (Q1)')
  })

  it('pads categories for forecasts', () => {
    const spec = specOf('line', 'plain', { series: { 0: { trendline: { ...defaultTrendline('linear'), forward: 2, backward: 1 } } } })
    const option = buildOption(spec, table)
    expect(axis(option, 'xAxis').data).toEqual(['', 'North', 'South', 'East', 'West', '', ''])
    expect(option.series[0].data).toEqual([null, 12000, 9000, 14000, 7000, null, null])
    expect(axis(option, 'xAxis', 1)).toMatchObject({ min: 0, max: 6 })
    const data = (option.series.find((s) => s.name === 'Linear (Q1)')!.data as unknown[])
    expect((data[0] as number[])[0]).toBe(0)
    expect((data[data.length - 1] as number[])[0]).toBe(6)
  })

  it('draws curves and moving averages, never on stacked charts', () => {
    const poly = buildOption(specOf('line', 'plain', { series: { 0: { trendline: { ...defaultTrendline('polynomial'), order: 3 } } } }), table)
    expect((poly.series.find((s) => s.name === 'Poly. (Q1)')!.data as unknown[]).length).toBe(65)
    const avg = buildOption(specOf('line', 'plain', { series: { 1: { trendline: { ...defaultTrendline('movingAverage'), period: 2 } } } }), table)
    expect(avg.series.find((s) => s.name === '2 per. Mov. Avg. (Q2)')!.data).toEqual([[2, 13000], [3, 12250], [4, 11500]])
    const stacked = buildOption(specOf('column', 'stacked', { series: { 0: { trendline: defaultTrendline() } } }), table)
    expect(stacked.series).toHaveLength(3)
  })

  it('names trendlines like Excel', () => {
    expect(trendName(defaultTrendline('exponential'), 'Sales')).toBe('Expon. (Sales)')
    expect(trendName({ ...defaultTrendline('movingAverage'), period: 3 }, 'Sales')).toBe('3 per. Mov. Avg. (Sales)')
    expect(trendName({ ...defaultTrendline(), name: 'Mine' }, 'Sales')).toBe('Mine')
  })
})

describe('error bars', () => {
  it('adds a custom series spanning each value, shifted onto its column', () => {
    const spec = specOf('column', 'clustered', { series: { 0: { errorBars: { y: { ...defaultErrorBars('percent'), value: 10 } } } } })
    const option = buildOption(spec, table)
    const bars = option.series.find((s) => s.type === 'custom') as unknown as Custom
    expect(bars.data[0]).toEqual([0, 12000, 10800, 13200])
    // Three series per category: the first column sits left of centre.
    const api = { value: (i: number) => bars.data[0][i], coord: ([x, y]: number[]) => [x * 100, y / 100], size: () => [100, 0] }
    const drawn = bars.renderItem(null, api)
    expect(drawn.children).toHaveLength(3)
    expect(drawn.children[0].shape.x1).toBeLessThan(0)
    expect(drawn.children[0].shape.y1).toBe(108)
    expect(drawn.children[0].shape.y2).toBe(132)
  })

  it('reads custom amounts and draws X and Y bars on scatter charts', () => {
    const xy = tableOf([['x', 'y'], [1, 2], [2, 4], [3, 5]], { categories: true })
    const spec = specOf('scatter', 'markers', { series: { 0: { errorBars: { x: defaultErrorBars('fixed'), y: { ...defaultErrorBars('custom'), plus: 'S!C1:C3', minus: 'S!D1:D3', cap: false } } } } })
    const option = buildOption(spec, xy, { width: 480, height: 300, refs: { 'S!C1:C3': [1, 2, 3], 'S!D1:D3': [0.5, 0.5, 0.5] } })
    const [y, x] = option.series.filter((s) => s.type === 'custom') as unknown as Custom[]
    expect(y.data).toEqual([[1, 2, 1.5, 3], [2, 4, 3.5, 6], [3, 5, 4.5, 8]])
    expect(x.data[0]).toEqual([1, 2, 0, 2])
    const api = { value: (i: number) => y.data[0][i], coord: ([a, b]: number[]) => [a, b] }
    expect(y.renderItem(null, api).children).toHaveLength(1)
  })
})

describe('per-series and per-point settings', () => {
  it('joins label parts like Excel', () => {
    expect(labelText({ ...defaultLabel(), series: true, category: true }, { value: 1500, category: 'North', series: 'Q1' }, '#,##0')).toBe('Q1, North, 1,500')
    expect(labelText({ ...defaultLabel(), value: false, percent: true }, { value: 3, category: '', series: '', percent: 25 }, null)).toBe('25%')
  })

  it('colours single points and inverts negative columns', () => {
    expect(pointData([1, -2, 3], { points: { 2: { color: '#ff0000' } } }, '#257de0')).toEqual([1, -2, { value: 3, itemStyle: { color: '#ff0000' } }])
    const inverted = pointData([1, -2], { invertIfNegative: true }, '#257de0') as Array<{ itemStyle?: { borderColor: string } }>
    expect(inverted[1].itemStyle?.borderColor).toBe('#257de0')
  })

  it('applies markers, line width and dash per series', () => {
    const option = buildOption(specOf('line', 'plain', { series: { 0: { marker: { symbol: 'diamond', size: 12 }, lineWidth: 3, dash: 'dash' } } }), table)
    expect(option.series[0]).toMatchObject({ symbol: 'diamond', symbolSize: 12, showSymbol: true, lineStyle: { width: 3, type: [12, 9] } })
  })

  it('turns Excel gap width and overlap into ECharts spacing', () => {
    expect(barSpacing(150, 0, 1)).toMatchObject({ barGap: '0%', barCategoryGap: '60%' })
    expect(barSpacing(100, 50, 3)).toMatchObject({ barGap: '-50%', barCategoryGap: '33.33%' })
    const option = buildOption(specOf('column', 'clustered', { options: { gapWidth: 50, overlap: 100 } as never }), table)
    expect(option.series[0]).toMatchObject({ barGap: '-100%', barMaxWidth: undefined })
  })

  it('leaves a series out of the legend', () => {
    const option = buildOption(specOf('column', 'clustered', { series: { 1: { legendHidden: true } } }), table)
    expect((option.legend as { data: string[] }).data).toEqual(['Q1', 'Q3'])
  })

  it('stacks series in their own groups', () => {
    const option = buildOption(specOf('column', 'clustered', { series: { 0: { stack: 'a' }, 1: { stack: 'a' } } }), table)
    expect(option.series.map((s) => s.stack)).toEqual(['a', 'a', undefined])
  })
})

describe('date axis', () => {
  const rows = [[45292, 1], [45293, 2], [45323, 3], [45658, 4]]
  const dated = tableOf([['Day', 'Value'], ...rows], {}, { 0: 'd mmm yyyy' })
  it('spaces irregular dates by time', () => {
    const spec = specOf('line')
    expect(usesDateAxis(spec, dated)).toBe(true)
    const option = buildOption(spec, dated)
    expect(axis(option, 'xAxis').type).toBe('time')
    const points = option.series[0].data as number[][]
    expect(points.map((p) => p[0])).toEqual(rows.map((r) => serialToTime(r[0])))
    expect((points[2][0] - points[1][0]) / 86_400_000).toBe(30)
    expect(axis(option, 'xAxis').axisLabel.formatter?.(serialToTime(45292))).toBe('1 Jan 2024')
  })
  it('is evenly spaced when set to text', () => {
    const spec = specOf('line')
    spec.axes.x = { ...spec.axes.x, kind: 'text' }
    expect(axis(buildOption(spec, dated), 'xAxis').type).toBe('category')
  })
  it('fits trendlines against the serial dates', () => {
    const option = buildOption(specOf('line', 'plain', { series: { 0: { trendline: defaultTrendline() } } }), dated)
    const trend = option.series.find((s) => s.name?.startsWith('Linear')) as unknown as { trend: { coefficients: number[] }; data: number[][] }
    expect(trend.data[0][0]).toBe(serialToTime(45292))
    expect(trend.trend.coefficients[1]).toBeGreaterThan(0)
  })
})

describe('axis extras', () => {
  it('shows display units, reverse order, ticks, minor gridlines, log base and rotation', () => {
    const spec = specOf('column')
    spec.axes.y = { ...spec.axes.y, displayUnits: 'thousands', reverse: true, majorTicks: 'out', minorGridlines: true, log: true, logBase: 2 }
    spec.axes.x = { ...spec.axes.x, labelRotation: -45, reverse: true }
    const option = buildOption(spec, table)
    const y = axis(option, 'yAxis') as unknown as Record<string, unknown> & { axisLabel: { formatter(v: number): string } }
    expect(y.name).toBe('Thousands')
    expect(y.axisLabel.formatter(15000)).toBe('15')
    expect(y).toMatchObject({ inverse: true, logBase: 2, axisTick: { show: true, inside: false }, minorSplitLine: { show: true } })
    expect(axis(option, 'xAxis')).toMatchObject({ inverse: true, axisLabel: { rotate: -45 } })
  })
  it('draws the crossing at a set value', () => {
    const spec = specOf('column')
    spec.axes.y = { ...spec.axes.y, crossesAt: 10000 }
    const option = buildOption(spec, table)
    expect((option.series[0].markLine as { data: unknown[] }).data).toEqual([{ yAxis: 10000 }])
  })
})
