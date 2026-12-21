/**
 * Stock charts, Excel's four: High-Low-Close, Open-High-Low-Close (candlesticks), and both with
 * volume. The data is a date (or name) column followed by the series in Excel's order, the
 * volume first: Volume, Open, High, Low, Close. Anything else gets Excel's message.
 *
 * Candles default to Excel's black and white (an up day hollow, a down day filled, in the
 * theme's ink, so dark mode keeps the contrast); both colours are options. Volume is drawn as
 * columns on a secondary axis behind the prices, or in a panel under them. The date axis is a
 * category axis (trading days side by side) unless the x axis is set to a date axis, which
 * spaces days by time and leaves gaps for non-trading days.
 */
import { chartAltText, altNumber } from '../alt-text'
import type { ChartTable, TableSeries } from '../data'
import { formatCompact, formatValue } from '../format'
import type { ChartSpec } from '../model'
import { serialToTime } from './cartesian'
import {
  baseOption, categoryAxis, type ChartOption, DEFAULT_ENV, type Dict, emptyOption, type Env, frame, maxAbsOf,
  type SeriesOption, STYLE, THEME, tooltipBase, tooltipRow, tooltipTitle, valueAxis, valueFormat, visibleSeries,
} from './common'

export type StockSubtype = 'hlc' | 'ohlc' | 'vhlc' | 'vohlc'
export type StockRole = 'volume' | 'open' | 'high' | 'low' | 'close'

/** The series each subtype needs, in Excel's order. */
export const STOCK_ORDER: Record<StockSubtype, readonly StockRole[]> = {
  hlc: ['high', 'low', 'close'],
  ohlc: ['open', 'high', 'low', 'close'],
  vhlc: ['volume', 'high', 'low', 'close'],
  vohlc: ['volume', 'open', 'high', 'low', 'close'],
}

const ROLE_WORDS: Record<StockRole, string> = { volume: 'volume traded', open: 'opening price', high: 'high price', low: 'low price', close: 'closing price' }

const NAMES: Array<[StockRole, RegExp]> = [
  ['open', /^open/i],
  ['high', /^high/i],
  ['low', /^low/i],
  ['close', /^(adj\.?\s*)?clos/i],
  ['volume', /^vol/i],
]

export interface StockColumns {
  open: TableSeries | null
  high: TableSeries
  low: TableSeries
  close: TableSeries
  volume: TableSeries | null
}

export function stockSubtypeOf(subtype: string): StockSubtype {
  return subtype === 'hlc' || subtype === 'vhlc' || subtype === 'vohlc' ? subtype : 'ohlc'
}

/** The price a column header names (Open, High, Low, Close, Adj Close, Volume…), or null. */
export function roleOfName(name: string): StockRole | null {
  return NAMES.find(([, pattern]) => pattern.test(name.trim()))?.[0] ?? null
}

/** Excel's message when the data does not fit the subtype. */
export function stockOrderMessage(subtype: string): string {
  const words = STOCK_ORDER[stockSubtypeOf(subtype)].map((role) => ROLE_WORDS[role])
  return `To create this stock chart, arrange the data on your sheet in this order: ${words.join(', ')}. Use dates or stock names as labels.`
}

/**
 * The columns of a stock chart, checked against Excel's order: exactly the series the subtype
 * needs, and none named as another price in the wrong place (unnamed series go by position).
 * Charts saved before the volume subtypes existed (`options.volume`) may carry one more series
 * named Volume after the prices, drawn as before.
 */
export function stockLayout(spec: ChartSpec, table: ChartTable): { columns: StockColumns; legacyVolume: boolean } | { error: string } {
  const subtype = stockSubtypeOf(spec.subtype)
  const order = STOCK_ORDER[subtype]
  let shown = visibleSeries(spec, table)
  let extra: TableSeries | null = null
  if (!subtype.startsWith('v') && shown.length === order.length + 1 && roleOfName(shown[shown.length - 1].name) === 'volume') {
    extra = shown[shown.length - 1]
    shown = shown.slice(0, -1)
  }
  if (shown.length !== order.length) return { error: stockOrderMessage(subtype) }
  const at: Partial<Record<StockRole, TableSeries>> = {}
  for (let i = 0; i < order.length; i++) {
    const named = roleOfName(shown[i].name)
    if (named && named !== order[i]) return { error: stockOrderMessage(subtype) }
    at[order[i]] = shown[i]
  }
  const legacyVolume = extra !== null && spec.options.volume
  return {
    columns: { open: at.open ?? null, high: at.high!, low: at.low!, close: at.close!, volume: at.volume ?? (legacyVolume ? extra : null) },
    legacyVolume,
  }
}

/** The subtype that fits the data: volume first makes a volume chart, an Open column a candlestick. */
export function guessStockSubtype(table: ChartTable): StockSubtype {
  const roles = table.series.map((s) => roleOfName(s.name))
  if (roles.some(Boolean)) {
    const open = roles.includes('open')
    return roles[0] === 'volume' ? (open ? 'vohlc' : 'vhlc') : open ? 'ohlc' : 'hlc'
  }
  // Unnamed columns: by count.
  return table.series.length >= 5 ? 'vohlc' : table.series.length === 4 ? 'ohlc' : 'hlc'
}

/** Up and down candle colours: the chart's own, or Excel's hollow/filled in the theme's ink. */
export function stockColors(spec: ChartSpec): { up: { fill: string; border: string }; down: { fill: string; border: string }; line: string } {
  // A chart style with its own up/down colours (Terminal: green and red) colours the candles.
  const up = spec.options.stock?.up ?? (STYLE.candles ? THEME.increase : undefined)
  const down = spec.options.stock?.down ?? (STYLE.candles ? THEME.decrease : undefined)
  return {
    up: up ? { fill: up, border: up } : { fill: THEME.surface, border: THEME.ink },
    down: down ? { fill: down, border: down } : { fill: THEME.ink, border: THEME.ink },
    line: THEME.ink,
  }
}

/** Whether the category axis spaces days by time (gaps for non-trading days). */
function usesTimeAxis(spec: ChartSpec, table: ChartTable): boolean {
  return spec.axes.x.kind === 'date' && table.categoryKind === 'date' && !!table.categoryValues && table.categoryValues.every((v) => v !== null)
}

/** `[x, low, high, close]` per period with all three prices (x is the row, or the time on a date axis). */
export function hlcData(high: TableSeries, low: TableSeries, close: TableSeries, rows: number, xOf: (r: number) => number = (r) => r): number[][] {
  const out: number[][] = []
  for (let r = 0; r < rows; r++) {
    const h = high.values[r]
    const l = low.values[r]
    const c = close.values[r]
    if (h === null || l === null || c === null) continue
    out.push([xOf(r), l, h, c])
  }
  return out
}

export function buildStock(spec: ChartSpec, table: ChartTable, env: Env = DEFAULT_ENV): ChartOption {
  const layout = stockLayout(spec, table)
  if ('error' in layout) return emptyOption(layout.error)
  if (table.rowCount === 0) return emptyOption('There are no prices to draw.')
  const { open, high, low, close, volume } = layout.columns
  const volumeMode = !volume ? null : layout.legacyVolume ? 'panel' : spec.options.stock?.volumeAxis ?? 'secondary'
  const priceFormat = valueFormat(spec, close)
  const colors = stockColors(spec)
  const time = usesTimeAxis(spec, table)
  const times = time ? (table.categoryValues as number[]).map(serialToTime) : null
  const xOf = (r: number) => (times ? times[r] : r)

  // ECharts wants [open, close, low, high] (after the time on a date axis). A missing price is a gap.
  const candleRows: number[] = []
  const candles: Array<number[] | string> = []
  for (let r = 0; r < table.rowCount; r++) {
    const c = close.values[r]
    const h = high.values[r]
    const l = low.values[r]
    const o = open ? open.values[r] : c
    const ok = c !== null && h !== null && l !== null && o !== null
    if (times && !ok) continue
    candleRows.push(r)
    candles.push(!ok ? '-' : times ? [times[r], o!, c!, l!, h!] : [o!, c!, l!, h!])
  }
  const hlc = hlcData(high, low, close, table.rowCount, xOf)
  const hlcRows = hlc.map((point) => (times ? times.indexOf(point[0]) : point[0]))

  const { title, box } = frame(spec, table, [], false, env)
  const plotHeight = env.height - box.top - box.bottom
  const panel = volumeMode === 'panel'
  const volumeHeight = panel ? Math.max(28, Math.round(plotHeight * 0.22)) : 0
  const gap = panel ? 14 : 0
  const outer = { outerBoundsMode: 'same', outerBoundsContain: 'all' }
  const grids: Dict[] = [{ left: box.left, right: box.right, top: box.top, bottom: box.bottom + volumeHeight + gap, ...outer }]
  const pattern = spec.axes.x.format ?? table.categoryFormat
  const xAxisFor = (gridIndex: number, labels: boolean): Dict => {
    if (!times) {
      const category = categoryAxis({ labels: table.categories, axis: spec.axes.x })
      return { ...category, gridIndex, ...(gridIndex ? { name: undefined } : {}), axisLabel: { ...(category.axisLabel as Dict), show: labels } }
    }
    return {
      type: 'time',
      gridIndex,
      inverse: spec.axes.x.reverse || undefined,
      name: gridIndex ? undefined : spec.axes.x.title || undefined,
      nameLocation: 'middle',
      nameGap: 30,
      axisLine: { lineStyle: { color: THEME.axis } },
      axisLabel: { show: labels, color: THEME.inkSecondary, fontSize: 11, fontFamily: THEME.font, hideOverlap: true, formatter: (ms: number) => formatValue(ms / 86_400_000 + 25569, pattern) },
      splitLine: { show: spec.axes.x.gridlines, lineStyle: { color: THEME.grid } },
    }
  }
  const xAxes: Dict[] = [xAxisFor(0, !panel)]
  const priceAxis = valueAxis({ axis: spec.axes.y, format: close.format, maxAbs: maxAbsOf([high]), fit: true })
  const yAxes: Dict[] = [{ ...priceAxis, gridIndex: 0 }]

  const series: SeriesOption[] = open ? [{
    type: 'candlestick',
    name: 'Price',
    data: candles,
    xAxisIndex: 0,
    yAxisIndex: 0,
    z: 3,
    barMaxWidth: 14,
    itemStyle: {
      color: colors.up.fill,
      color0: colors.down.fill,
      borderColor: colors.up.border,
      borderColor0: colors.down.border,
      borderWidth: 1,
    },
  }] : [{
    // High-low-close as Excel draws it: a high-low line per period with a tick to the right at the close.
    type: 'custom',
    name: 'High-low-close',
    data: hlc,
    xAxisIndex: 0,
    yAxisIndex: 0,
    z: 3,
    encode: { x: 0, y: [1, 2, 3] },
    renderItem: (_params: unknown, api: { value(i: number): number; coord(p: number[]): number[]; size(p: number[]): number[] }) => {
      const x = api.value(0)
      const top = api.coord([x, api.value(2)])
      const bottom = api.coord([x, api.value(1)])
      const closeAt = api.coord([x, api.value(3)])
      const unit = times ? 86_400_000 : 1
      const tick = Math.max(3, Math.min(7, api.size([unit, 0])[0] * 0.3))
      const style = { stroke: spec.options.stock?.up ?? colors.line, lineWidth: 1.5 }
      return {
        type: 'group',
        children: [
          { type: 'line', shape: { x1: top[0], y1: top[1], x2: bottom[0], y2: bottom[1] }, style },
          { type: 'line', shape: { x1: closeAt[0], y1: closeAt[1], x2: closeAt[0] + tick, y2: closeAt[1] }, style },
        ],
      }
    },
  }]

  let volumeRows: number[] = []
  if (volume && volumeMode) {
    const maxVolume = maxAbsOf([volume])
    const compact = (value: number) => formatCompact(value)
    volumeRows = Array.from({ length: table.rowCount }, (_, r) => r).filter((r) => !times || volume.values[r] !== null)
    const data = volumeRows.map((r) => (times ? [times[r], volume.values[r]] : volume.values[r]))
    if (panel) {
      grids.push({ left: box.left, right: box.right, height: volumeHeight, bottom: box.bottom, ...outer })
      xAxes.push(xAxisFor(1, true))
      const volumeAxis = valueAxis({ axis: { ...spec.axes.y2, title: '', gridlines: false }, format: null, maxAbs: maxVolume })
      yAxes.push({ ...volumeAxis, gridIndex: 1, splitNumber: 2, axisLabel: { ...(volumeAxis.axisLabel as Dict), formatter: compact } })
    } else {
      // Excel's volume charts: volume columns on their own axis, behind the prices. The axis runs to
      // three times the largest volume so the columns stay in the lower third, under the candles.
      const volumeAxis = valueAxis({ axis: { ...spec.axes.y2, gridlines: false }, format: null, maxAbs: maxVolume, secondary: true })
      yAxes.push({
        ...volumeAxis,
        gridIndex: 0,
        position: 'right',
        min: spec.axes.y2.min ?? 0,
        max: spec.axes.y2.max ?? (maxVolume > 0 ? maxVolume * 3 : undefined),
        splitLine: { show: false },
        axisLabel: { ...(volumeAxis.axisLabel as Dict), formatter: compact },
      })
    }
    series.push({
      type: 'bar',
      name: volume.name,
      data,
      xAxisIndex: panel ? 1 : 0,
      yAxisIndex: 1,
      z: 1,
      barMaxWidth: 14,
      itemStyle: { color: THEME.total, opacity: panel ? 0.55 : 0.35 },
    })
  }

  const rowsBySeries = [open ? candleRows : hlcRows, volumeRows]
  return {
    ...baseOption(table),
    title,
    grid: grids,
    // One crosshair runs through the price and volume panels.
    axisPointer: { link: [{ xAxisIndex: 'all' }] },
    tooltip: {
      ...tooltipBase('axis'),
      axisPointer: { type: 'line', lineStyle: { color: THEME.axis, type: 'solid' } },
      formatter: (input: Array<{ dataIndex: number; seriesIndex?: number }> | { dataIndex: number; seriesIndex?: number }) => {
        const first = Array.isArray(input) ? input[0] : input
        if (!first) return ''
        const r = rowsBySeries[first.seriesIndex ?? 0]?.[first.dataIndex] ?? first.dataIndex
        const price = (s: TableSeries | null) => (s && s.values[r] !== null ? formatValue(s.values[r], priceFormat) : null)
        const rows: string[] = []
        const push = (label: string, text: string | null) => { if (text !== null) rows.push(tooltipRow(null, label, text)) }
        push('Open', price(open))
        push('High', price(high))
        push('Low', price(low))
        push('Close', price(close))
        if (volume && volume.values[r] !== null) push(volume.name || 'Volume', formatValue(volume.values[r], volume.format))
        return tooltipTitle(table.categories[r] ?? '') + rows.join('')
      },
    },
    xAxis: xAxes,
    yAxis: yAxes,
    series,
  }
}

const SUBTYPE_WORDS: Record<StockSubtype, string> = {
  hlc: 'high-low-close', ohlc: 'open-high-low-close (candlestick)', vhlc: 'volume-high-low-close', vohlc: 'volume-open-high-low-close (candlestick)',
}

/**
 * Alt text for a stock chart (src/charts/alt-text.ts carries it onto the drawing): the kind,
 * the period, the first and last close with the change, the range of prices and of volume.
 */
export function stockAltText(spec: ChartSpec, table: ChartTable, title = ''): string {
  const layout = stockLayout(spec, table)
  const kind = SUBTYPE_WORDS[stockSubtypeOf(spec.subtype)]
  if ('error' in layout || !table.rowCount) return chartAltText('stock', title, `${kind} prices.`)
  const { high, low, close, volume } = layout.columns
  const closes = close.values.map((v, r) => ({ v, r })).filter((p): p is { v: number; r: number } => p.v !== null)
  const parts = [`${kind} prices for ${table.rowCount} period${table.rowCount === 1 ? '' : 's'}`]
  if (table.categories.length) parts[0] += ` from ${table.categories[0]} to ${table.categories[table.categories.length - 1]}`
  if (closes.length >= 2) {
    const a = closes[0]
    const b = closes[closes.length - 1]
    const change = a.v !== 0 ? ` (${b.v >= a.v ? '+' : ''}${altNumber(((b.v - a.v) / Math.abs(a.v)) * 100)}%)` : ''
    parts.push(`the close went from ${altNumber(a.v)} to ${altNumber(b.v)}${change}`)
  }
  const finite = (values: Array<number | null>) => values.filter((v): v is number => v !== null)
  const highs = finite(high.values)
  const lows = finite(low.values)
  if (highs.length && lows.length) parts.push(`prices ranged from ${altNumber(Math.min(...lows))} to ${altNumber(Math.max(...highs))}`)
  const volumes = volume ? finite(volume.values) : []
  if (volumes.length) parts.push(`volume from ${altNumber(Math.min(...volumes))} to ${altNumber(Math.max(...volumes))}`)
  return chartAltText('stock', title, `${parts.join('; ')}.`)
}
