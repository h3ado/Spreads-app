import { describe, expect, it } from 'vitest'
import { buildOption } from '../../src/charts/options'
import { stockColumns } from '../../src/charts/options/stock'
import { axis, emptyMessage, specOf, tableOf } from './helpers'

const prices = tableOf([
  ['Date', 'Open', 'High', 'Low', 'Close', 'Volume'],
  [45000, 100, 110, 95, 108, 12000],
  [45001, 108, 112, 101, 103, 15000],
  [45002, 103, 109, null, 107, 9000],
  [45003, 107, 115, 106, 114, 20000],
], {}, { 0: 'yyyy-mm-dd' })

describe('stock charts', () => {
  it('builds candlesticks as [open, close, low, high] with volume on a second grid', () => {
    const option = buildOption(specOf('stock', 'ohlc'), prices)
    expect(option.series.map((s) => s.type)).toEqual(['candlestick', 'bar'])
    const candles = option.series[0].data as unknown[]
    expect(candles[0]).toEqual([100, 108, 95, 110])
    expect(candles[1]).toEqual([108, 103, 101, 112])
    // A day with a missing price is a gap, not a zero.
    expect(candles[2]).toBe('-')
    expect(option.series[1]).toMatchObject({ name: 'Volume', xAxisIndex: 1, yAxisIndex: 1 })
    expect(option.series[1].data).toEqual([12000, 15000, 9000, 20000])
    expect(option.grid).toHaveLength(2)
    expect(option.xAxis).toHaveLength(2)
    expect(axis(option, 'xAxis').data).toEqual(['2023-03-15', '2023-03-16', '2023-03-17', '2023-03-18'])
    // Prices are fitted, not forced to start at zero.
    expect(axis(option, 'yAxis').scale).toBe(true)
  })

  it('leaves volume out when asked or when there is none', () => {
    const hidden = buildOption(specOf('stock', 'ohlc', { options: { volume: false } as never }), prices)
    expect(hidden.series.map((s) => s.type)).toEqual(['candlestick'])
    expect(hidden.grid).toHaveLength(1)
    const noVolume = tableOf([['Date', 'Open', 'High', 'Low', 'Close'], ['Mon', 1, 3, 0, 2], ['Tue', 2, 4, 1, 3], ['Wed', 3, 5, 2, 4], ['Thu', 4, 6, 3, 5], ['Fri', 5, 7, 4, 6]])
    expect(buildOption(specOf('stock', 'ohlc'), noVolume).series).toHaveLength(1)
  })

  it('draws high-low-close as high-low lines with a close tick', () => {
    const option = buildOption(specOf('stock', 'hlc'), prices)
    expect(option.series[0].type).toBe('custom')
    const bars = option.series[0].data as number[][]
    // [period, low, high, close]
    expect(bars[0]).toEqual([0, 95, 110, 108])
    const render = (option.series[0] as unknown as { renderItem(p: unknown, api: unknown): { children: Array<{ shape: Record<string, number> }> } }).renderItem
    const api = { value: (i: number) => bars[0][i], coord: ([x, y]: number[]) => [x * 50, 200 - y], size: () => [50, 0] }
    const [line, tick] = render(null, api).children
    expect(line.shape).toEqual({ x1: 0, y1: 90, x2: 0, y2: 105 })
    expect(tick.shape).toMatchObject({ x1: 0, y1: 92, y2: 92 })
    expect(tick.shape.x2).toBeGreaterThan(0)
  })

  it('finds columns by header name in any order', () => {
    const shuffled = tableOf([['Day', 'Close', 'Volume', 'Low', 'Open', 'High'], ['Mon', 4, 900, 1, 2, 5], ['Tue', 3, 800, 2, 4, 6], ['Wed', 5, 700, 3, 3, 7], ['Thu', 6, 600, 4, 5, 8], ['Fri', 7, 500, 5, 6, 9], ['Sat', 8, 400, 6, 7, 10]])
    const columns = stockColumns(specOf('stock', 'ohlc'), shuffled)
    expect([columns?.open?.name, columns?.high.name, columns?.low.name, columns?.close.name, columns?.volume?.name]).toEqual(['Open', 'High', 'Low', 'Close', 'Volume'])
    expect((buildOption(specOf('stock', 'ohlc'), shuffled).series[0].data as number[][])[0]).toEqual([2, 4, 1, 5])
  })

  it('falls back to column order when headers are not price names', () => {
    const unnamed = tableOf([['Day', 'a', 'b', 'c', 'd'], ['Mon', 2, 5, 1, 4], ['Tue', 4, 6, 2, 3], ['Wed', 3, 7, 3, 5], ['Thu', 5, 8, 4, 6], ['Fri', 6, 9, 5, 7]])
    expect((buildOption(specOf('stock', 'ohlc'), unnamed).series[0].data as number[][])[0]).toEqual([2, 4, 1, 5])
    // Without an open column the order is high, low, close.
    const columns = stockColumns(specOf('stock', 'hlc'), unnamed)
    expect([columns?.high.name, columns?.low.name, columns?.close.name, columns?.volume?.name]).toEqual(['a', 'b', 'c', 'd'])
  })

  it('explains what is missing', () => {
    const two = tableOf([['Day', 'High', 'Low'], ['Mon', 5, 1], ['Tue', 6, 2], ['Wed', 7, 3]])
    expect(emptyMessage(buildOption(specOf('stock', 'ohlc'), two))).toMatch(/four columns/)
    expect(emptyMessage(buildOption(specOf('stock', 'hlc'), two))).toMatch(/three columns/)
  })
})
