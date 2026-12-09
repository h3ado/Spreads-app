/** Stock charts: open-high-low-close candlesticks and high-low-close bars, with optional volume. */
import type { ChartTable, TableSeries } from '../data'
import { formatCompact, formatValue } from '../format'
import type { ChartSpec } from '../model'
import {
  baseOption, categoryAxis, type ChartOption, DEFAULT_ENV, type Dict, emptyOption, type Env, frame, maxAbsOf,
  type SeriesOption, THEME, tooltipBase, tooltipRow, tooltipTitle, valueAxis, valueFormat, visibleSeries,
} from './common'

export interface StockColumns {
  open: TableSeries | null
  high: TableSeries
  low: TableSeries
  close: TableSeries
  volume: TableSeries | null
}

const NAMES: Array<[keyof StockColumns, RegExp]> = [
  ['open', /^open/i],
  ['high', /^high/i],
  ['low', /^low/i],
  ['close', /^(adj\.?\s*)?clos/i],
  ['volume', /^vol/i],
]

/**
 * Finds the price columns. Headers named Open / High / Low / Close / Volume win;
 * otherwise the columns are taken in that order (without Open for HLC charts).
 * `null` when there are not enough columns.
 */
export function stockColumns(spec: ChartSpec, table: ChartTable): StockColumns | null {
  const shown = visibleSeries(spec, table)
  const wantOpen = spec.subtype !== 'hlc'
  const named: Partial<Record<keyof StockColumns, TableSeries>> = {}
  for (const series of shown) {
    const match = NAMES.find(([key, pattern]) => !named[key] && pattern.test(series.name.trim()))
    if (match) named[match[0]] = series
  }
  if (named.high && named.low && named.close && (named.open || !wantOpen)) {
    return { open: wantOpen ? named.open ?? null : null, high: named.high, low: named.low, close: named.close, volume: named.volume ?? null }
  }
  const needed = wantOpen ? 4 : 3
  if (shown.length < needed) return null
  const [first, second, third, fourth, fifth] = shown
  return wantOpen
    ? { open: first, high: second, low: third, close: fourth, volume: fifth ?? null }
    : { open: null, high: first, low: second, close: third, volume: fourth ?? null }
}

/** `[index, low, high, close]` per period with all three prices, for the high-low-close series. */
export function hlcData(high: TableSeries, low: TableSeries, close: TableSeries, rows: number): number[][] {
  const out: number[][] = []
  for (let r = 0; r < rows; r++) {
    const h = high.values[r]
    const l = low.values[r]
    const c = close.values[r]
    if (h === null || l === null || c === null) continue
    out.push([r, l, h, c])
  }
  return out
}

export function buildStock(spec: ChartSpec, table: ChartTable, env: Env = DEFAULT_ENV): ChartOption {
  const columns = stockColumns(spec, table)
  if (!columns || table.rowCount === 0) {
    return emptyOption(spec.subtype === 'hlc'
      ? 'A high-low-close chart needs three columns: high, low and close.'
      : 'A candlestick chart needs four columns: open, high, low and close.')
  }
  const { open, high, low, close, volume } = columns
  const showVolume = volume !== null && spec.options.volume
  const priceFormat = valueFormat(spec, close)

  // ECharts wants [open, close, low, high]. Without an open price the body collapses to a tick at the close.
  const candles = Array.from({ length: table.rowCount }, (_, r) => {
    const c = close.values[r]
    const h = high.values[r]
    const l = low.values[r]
    const o = open ? open.values[r] : c
    return c === null || h === null || l === null || o === null ? '-' : [o, c, l, h]
  })

  const { title, box } = frame(spec, table, [], false, env)
  const plotHeight = env.height - box.top - box.bottom
  const volumeHeight = showVolume ? Math.max(28, Math.round(plotHeight * 0.22)) : 0
  const gap = showVolume ? 14 : 0
  const outer = { outerBoundsMode: 'same', outerBoundsContain: 'all' }
  const grids: Dict[] = [{ left: box.left, right: box.right, top: box.top, bottom: box.bottom + volumeHeight + gap, ...outer }]
  const category = categoryAxis({ labels: table.categories, axis: spec.axes.x })
  const xAxes: Dict[] = [{ ...category, gridIndex: 0, axisLabel: { ...(category.axisLabel as Dict), show: !showVolume } }]
  const priceAxis = valueAxis({ axis: spec.axes.y, format: close.format, maxAbs: maxAbsOf([high]), fit: true })
  const yAxes: Dict[] = [{ ...priceAxis, gridIndex: 0 }]

  const hlcColor = THEME.increase
  const series: SeriesOption[] = open ? [{
    type: 'candlestick',
    name: 'Price',
    data: candles,
    xAxisIndex: 0,
    yAxisIndex: 0,
    barMaxWidth: 14,
    itemStyle: {
      color: THEME.increase,
      color0: THEME.decrease,
      borderColor: THEME.increase,
      borderColor0: THEME.decrease,
      borderWidth: 1,
    },
  }] : [{
    // High-low-close as Excel draws it: a high-low line per period with a tick to the right at the close.
    type: 'custom',
    name: 'High-low-close',
    data: hlcData(high, low, close, table.rowCount),
    xAxisIndex: 0,
    yAxisIndex: 0,
    encode: { x: 0, y: [1, 2, 3] },
    renderItem: (_params: unknown, api: { value(i: number): number; coord(p: number[]): number[]; size(p: number[]): number[] }) => {
      const x = api.value(0)
      const top = api.coord([x, api.value(2)])
      const bottom = api.coord([x, api.value(1)])
      const closeAt = api.coord([x, api.value(3)])
      const tick = Math.max(3, Math.min(7, api.size([1, 0])[0] * 0.3))
      const style = { stroke: hlcColor, lineWidth: 1.5 }
      return {
        type: 'group',
        children: [
          { type: 'line', shape: { x1: top[0], y1: top[1], x2: bottom[0], y2: bottom[1] }, style },
          { type: 'line', shape: { x1: closeAt[0], y1: closeAt[1], x2: closeAt[0] + tick, y2: closeAt[1] }, style },
        ],
      }
    },
  }]

  if (showVolume && volume) {
    grids.push({ left: box.left, right: box.right, height: volumeHeight, bottom: box.bottom, ...outer })
    xAxes.push({ ...category, gridIndex: 1, name: undefined })
    const volumeAxis = valueAxis({ axis: { ...spec.axes.y2, title: '', gridlines: false }, format: null, maxAbs: maxAbsOf([volume]) })
    yAxes.push({
      ...volumeAxis,
      gridIndex: 1,
      splitNumber: 2,
      axisLabel: { ...(volumeAxis.axisLabel as Dict), formatter: (value: number) => formatCompact(value) },
    })
    series.push({
      type: 'bar',
      name: volume.name,
      data: volume.values,
      xAxisIndex: 1,
      yAxisIndex: 1,
      barMaxWidth: 14,
      itemStyle: { color: THEME.total, opacity: 0.55 },
    })
  }

  return {
    ...baseOption(table),
    title,
    grid: grids,
    // One crosshair runs through the price and volume panels.
    axisPointer: { link: [{ xAxisIndex: 'all' }] },
    tooltip: {
      ...tooltipBase('axis'),
      axisPointer: { type: 'line', lineStyle: { color: THEME.axis, type: 'solid' } },
      formatter: (input: Array<{ dataIndex: number }> | { dataIndex: number }) => {
        const r = (Array.isArray(input) ? input[0] : input)?.dataIndex
        if (r === undefined) return ''
        const price = (series: TableSeries | null) => (series && series.values[r] !== null ? formatValue(series.values[r], priceFormat) : null)
        const rows: string[] = []
        const push = (label: string, text: string | null) => { if (text !== null) rows.push(tooltipRow(null, label, text)) }
        push('Open', price(open))
        push('High', price(high))
        push('Low', price(low))
        push('Close', price(close))
        if (volume && volume.values[r] !== null) push(volume.name, formatValue(volume.values[r], volume.format))
        return tooltipTitle(table.categories[r] ?? '') + rows.join('')
      },
    },
    xAxis: xAxes,
    yAxis: yAxes,
    series,
  }
}
