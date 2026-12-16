import { afterEach, describe, expect, it } from 'vitest'
import { changeType, CHART_SUBTYPES, migrateSpec } from '../../src/charts/model'
import { buildOption, setChartTheme } from '../../src/charts/options'
import { guessStockSubtype, stockAltText, stockLayout, stockOrderMessage } from '../../src/charts/options/stock'
import { recommendChart } from '../../src/charts/recommend'
import { axis, emptyMessage, specOf, tableOf } from './helpers'

/** Excel's layouts: dates, then (volume,) (open,) high, low, close. 2023-03-17 is a Friday; 18-19 is the weekend. */
const dates = [45000, 45001, 45002, 45005]
const ohlc = tableOf([
  ['Date', 'Open', 'High', 'Low', 'Close'],
  [dates[0], 100, 110, 95, 108],
  [dates[1], 108, 112, 101, 103],
  [dates[2], 103, 109, null, 107],
  [dates[3], 107, 115, 106, 114],
], {}, { 0: 'yyyy-mm-dd' })
const vohlc = tableOf([
  ['Date', 'Volume', 'Open', 'High', 'Low', 'Close'],
  [dates[0], 12000, 100, 110, 95, 108],
  [dates[1], 15000, 108, 112, 101, 103],
  [dates[2], 9000, 103, 109, null, 107],
  [dates[3], 20000, 107, 115, 106, 114],
], {}, { 0: 'yyyy-mm-dd' })
const hlc = tableOf([['Date', 'High', 'Low', 'Close'], ...ohlc.series[0].values.map((_, r) => [dates[r], [110, 112, 109, 115][r], [95, 101, 102, 106][r], [108, 103, 107, 114][r]])], {}, { 0: 'yyyy-mm-dd' })
const vhlc = tableOf([['Date', 'Volume', 'High', 'Low', 'Close'], ...dates.map((d, r) => [d, [12000, 15000, 9000, 20000][r], [110, 112, 109, 115][r], [95, 101, 102, 106][r], [108, 103, 107, 114][r]])], {}, { 0: 'yyyy-mm-dd' })

afterEach(() => setChartTheme('light'))

describe('stock chart subtypes', () => {
  it('has Excel\'s four, open-high-low-close first', () => {
    expect(CHART_SUBTYPES.stock).toEqual(['ohlc', 'hlc', 'vhlc', 'vohlc'])
  })

  it('open-high-low-close: candlesticks as [open, close, low, high], a gap for a missing price, prices fitted', () => {
    const option = buildOption(specOf('stock', 'ohlc'), ohlc)
    expect(option.series.map((s) => s.type)).toEqual(['candlestick'])
    expect(option.series[0].data).toEqual([[100, 108, 95, 110], [108, 103, 101, 112], '-', [107, 114, 106, 115]])
    expect(axis(option, 'xAxis').data).toEqual(['2023-03-15', '2023-03-16', '2023-03-17', '2023-03-20'])
    expect(axis(option, 'yAxis').scale).toBe(true)
    expect(option.grid).toHaveLength(1)
  })

  it('high-low-close: a high-low line with a close tick to the right', () => {
    const option = buildOption(specOf('stock', 'hlc'), hlc)
    expect(option.series[0].type).toBe('custom')
    const bars = option.series[0].data as number[][]
    expect(bars[0]).toEqual([0, 95, 110, 108])
    const render = (option.series[0] as unknown as { renderItem(p: unknown, api: unknown): { children: Array<{ shape: Record<string, number>; style: { stroke: string } }> } }).renderItem
    const api = { value: (i: number) => bars[0][i], coord: ([x, y]: number[]) => [x * 50, 200 - y], size: () => [50, 0] }
    const [line, tick] = render(null, api).children
    expect(line.shape).toEqual({ x1: 0, y1: 90, x2: 0, y2: 105 })
    expect(tick.shape).toMatchObject({ x1: 0, y1: 92, y2: 92 })
    expect(tick.shape.x2).toBeGreaterThan(0)
    expect(line.style.stroke).toBe('#191919')
  })

  it('volume subtypes: volume columns on a secondary axis behind the prices, the axis three times the top volume', () => {
    const option = buildOption(specOf('stock', 'vohlc'), vohlc)
    expect(option.series.map((s) => s.type)).toEqual(['candlestick', 'bar'])
    expect(option.series[1]).toMatchObject({ name: 'Volume', xAxisIndex: 0, yAxisIndex: 1, data: [12000, 15000, 9000, 20000] })
    expect((option.series[1] as unknown as { z: number }).z).toBeLessThan((option.series[0] as unknown as { z: number }).z)
    expect(option.grid).toHaveLength(1)
    expect(axis(option, 'yAxis', 1)).toMatchObject({ position: 'right', min: 0, max: 60000, gridIndex: 0 })
    const hlcVolume = buildOption(specOf('stock', 'vhlc'), vhlc)
    expect(hlcVolume.series.map((s) => s.type)).toEqual(['custom', 'bar'])
  })

  it('or in a panel under the prices', () => {
    const option = buildOption(specOf('stock', 'vohlc', { options: { stock: { volumeAxis: 'panel' } } as never }), vohlc)
    expect(option.grid).toHaveLength(2)
    expect(option.series[1]).toMatchObject({ xAxisIndex: 1, yAxisIndex: 1 })
    expect((axis(option, 'yAxis', 1) as unknown as { gridIndex: number }).gridIndex).toBe(1)
  })

  it('a date axis spaces the days by time, leaving the weekend as a gap', () => {
    const spec = specOf('stock', 'vohlc')
    spec.axes.x.kind = 'date'
    const option = buildOption(spec, vohlc)
    expect(axis(option, 'xAxis').type).toBe('time')
    const candles = option.series[0].data as number[][]
    // The day without a low price is left out on a time axis; the others carry their time.
    expect(candles).toHaveLength(3)
    expect(candles[2][0] - candles[1][0]).toBe(4 * 86_400_000)
    expect((option.series[1].data as number[][])[3][1]).toBe(20000)
    // The tooltip finds the row from either series.
    const tooltip = (option.tooltip as { formatter(p: unknown): string }).formatter
    expect(tooltip([{ seriesIndex: 0, dataIndex: 2 }])).toContain('115')
    expect(tooltip([{ seriesIndex: 1, dataIndex: 2 }])).toContain('9,000')
  })

  it('shows open, high, low, close and volume in the tooltip', () => {
    const option = buildOption(specOf('stock', 'vohlc'), vohlc)
    const text = (option.tooltip as { formatter(p: unknown): string }).formatter([{ seriesIndex: 0, dataIndex: 1 }])
    for (const part of ['2023-03-16', 'Open', '108', 'High', '112', 'Low', '101', 'Close', '103', 'Volume', '15,000']) expect(text).toContain(part)
  })
})

describe('colours', () => {
  it('default to Excel\'s hollow up / filled down candles in the theme\'s ink, light and dark', () => {
    const light = buildOption(specOf('stock', 'ohlc'), ohlc).series[0].itemStyle
    expect(light).toMatchObject({ color: '#ffffff', color0: '#191919', borderColor: '#191919', borderColor0: '#191919' })
    setChartTheme('dark')
    const dark = buildOption(specOf('stock', 'ohlc'), ohlc).series[0].itemStyle
    expect(dark).toMatchObject({ color: '#191919', color0: '#efefef', borderColor: '#efefef' })
  })

  it('take the chart\'s up and down colours', () => {
    const style = buildOption(specOf('stock', 'ohlc', { options: { stock: { up: '#22aa55', down: '#dd3333' } } as never }), ohlc).series[0].itemStyle
    expect(style).toMatchObject({ color: '#22aa55', borderColor: '#22aa55', color0: '#dd3333', borderColor0: '#dd3333' })
  })

  it('are read back safely from a file', () => {
    const spec = migrateSpec({ ...specOf('stock', 'vohlc'), options: { stock: { up: '#00ff00', down: 'url(javascript:x)', volumeAxis: 'panel', other: 1 } } })!
    expect(spec.subtype).toBe('vohlc')
    expect(spec.options.stock).toEqual({ up: '#00ff00', volumeAxis: 'panel' })
  })
})

describe('Excel\'s order', () => {
  it('explains the order each subtype needs, in Excel\'s words', () => {
    expect(stockOrderMessage('hlc')).toBe('To create this stock chart, arrange the data on your sheet in this order: high price, low price, closing price. Use dates or stock names as labels.')
    expect(stockOrderMessage('vohlc')).toMatch(/volume traded, opening price, high price, low price, closing price\./)
  })

  it('refuses too few or too many series, and named prices out of order', () => {
    expect(emptyMessage(buildOption(specOf('stock', 'ohlc'), hlc))).toBe(stockOrderMessage('ohlc'))
    expect(emptyMessage(buildOption(specOf('stock', 'hlc'), ohlc))).toBe(stockOrderMessage('hlc'))
    expect(emptyMessage(buildOption(specOf('stock', 'vohlc'), ohlc))).toBe(stockOrderMessage('vohlc'))
    const days = ['Mon', 'Tue', 'Wed', 'Thu', 'Fri', 'Sat', 'Sun']
    const shuffled = tableOf([['Day', 'Close', 'Low', 'Open', 'High'], ...days.map((d) => [d, 4, 1, 2, 5])])
    expect(shuffled.series).toHaveLength(4)
    expect(emptyMessage(buildOption(specOf('stock', 'ohlc'), shuffled))).toBe(stockOrderMessage('ohlc'))
    // Volume after the prices is not Excel's volume layout.
    const volumeLast = tableOf([['Day', 'Open', 'High', 'Low', 'Close', 'Volume'], ...days.map((d) => [d, 2, 5, 1, 4, 100])])
    expect(volumeLast.series).toHaveLength(5)
    expect(emptyMessage(buildOption(specOf('stock', 'vohlc'), volumeLast))).toBe(stockOrderMessage('vohlc'))
  })

  it('takes unnamed series by position; hidden series do not count', () => {
    const unnamed = tableOf([['Day', 'a', 'b', 'c', 'd'], ['Mon', 2, 5, 1, 4], ['Tue', 4, 6, 2, 3], ['Wed', 3, 7, 3, 5], ['Thu', 5, 8, 4, 6]])
    expect((buildOption(specOf('stock', 'ohlc'), unnamed).series[0].data as number[][])[0]).toEqual([2, 4, 1, 5])
    const layout = stockLayout(specOf('stock', 'hlc', { series: { 0: { hidden: true } } }), unnamed)
    expect('columns' in layout && [layout.columns.high.name, layout.columns.low.name, layout.columns.close.name]).toEqual(['b', 'c', 'd'])
  })

  it('keeps the volume panel of charts saved before the volume subtypes (a trailing Volume column)', () => {
    const old = tableOf([['Date', 'Open', 'High', 'Low', 'Close', 'Volume'], ...['Mon', 'Tue', 'Wed', 'Thu', 'Fri', 'Sat', 'Sun'].map((d, i) => [d, 100 + i, 110 + i, 95 + i, 108 + i, 12000 + i])])
    const saved = specOf('stock', 'ohlc', { options: { volume: true } as never })
    const option = buildOption(saved, old)
    expect(option.series.map((s) => s.type)).toEqual(['candlestick', 'bar'])
    expect(option.grid).toHaveLength(2)
    // New charts, and a changed type, have that switch off: the trailing volume is ignored.
    expect(buildOption(specOf('stock', 'ohlc'), old).series.map((s) => s.type)).toEqual(['candlestick'])
    expect(changeType(saved, 'stock', 'hlc').options.volume).toBe(false)
  })

  it('picks the subtype from the headers when inserting', () => {
    expect(guessStockSubtype(vohlc)).toBe('vohlc')
    expect(guessStockSubtype(vhlc)).toBe('vhlc')
    expect(guessStockSubtype(ohlc)).toBe('ohlc')
    expect(guessStockSubtype(hlc)).toBe('hlc')
    expect(guessStockSubtype(tableOf([['D', 'a', 'b', 'c', 'd', 'e'], ...['p', 'q', 'r', 's', 't', 'u', 'v'].map((d) => [d, 1, 2, 3, 4, 5])]))).toBe('vohlc')
    expect(recommendChart(vohlc)).toEqual({ type: 'stock', subtype: 'vohlc' })
  })
})

describe('alt text', () => {
  it('describes the period, the close, the price range and the volume', () => {
    expect(stockAltText(specOf('stock', 'vohlc'), vohlc, 'ACME')).toBe(
      'Stock chart "ACME": volume-open-high-low-close (candlestick) prices for 4 periods from 2023-03-15 to 2023-03-20; the close went from 108 to 114 (+5.56%); prices ranged from 95 to 115; volume from 9,000 to 20,000.',
    )
    expect(stockAltText(specOf('stock', 'vohlc'), ohlc)).toBe('Stock chart: volume-open-high-low-close (candlestick) prices.')
  })
})
