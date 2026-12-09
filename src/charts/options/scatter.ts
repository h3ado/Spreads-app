/** Scatter (XY) and bubble charts, with an optional least-squares trendline. */
import { type ChartTable, looksLikeYears, type TableSeries } from '../data'
import { formatGeneral, formatValue } from '../format'
import type { ChartSpec } from '../model'
import {
  baseOption, type ChartOption, DEFAULT_ENV, type Dict, emptyOption, type Env, frame, gridOf, LARGE_THRESHOLD,
  seriesColor, seriesName, seriesOverride, type SeriesOption, THEME, tooltipBase, tooltipRow, valueAxis, valueFormat,
  visibleSeries,
} from './common'
import { dashArray, errorBarData, errorBarSeries, labelPosition, labelText, markerSymbol, seriesLabelSpec, trendLayer } from './extras'

export interface XYSeries {
  source: TableSeries
  /** `[x, y]` or, for bubbles, `[x, y, size]`. Rows missing X or Y are left out. */
  points: number[][]
  /** Source row of each point, for per-point settings (which Excel keys by point index). */
  rows: number[]
}

export interface XYData {
  xName: string
  xFormat: string | null
  series: XYSeries[]
}

/**
 * Pairs the columns up as X and Y. X is the category column when it holds
 * numbers or dates, otherwise the first series. For bubbles the columns after
 * X come in (Y, size) pairs.
 */
export function xyData(spec: ChartSpec, table: ChartTable): XYData {
  const shown = visibleSeries(spec, table)
  const bubble = spec.type === 'bubble'
  let x: Array<number | null>
  let xName = table.categoryName
  let xFormat = table.categoryFormat
  let rest = shown
  if (table.categoryValues) x = table.categoryValues
  else if (shown.length >= (bubble ? 3 : 2) || (bubble && shown.length === 2 && !table.hasCategories)) {
    x = shown[0].values
    xName = seriesName(spec, shown[0])
    xFormat = shown[0].format
    rest = shown.slice(1)
  } else {
    // A single column of numbers is plotted against its position.
    x = Array.from({ length: table.rowCount }, (_, i) => i + 1)
    xName = ''
    xFormat = null
  }

  const series: XYSeries[] = []
  const step = bubble ? 2 : 1
  for (let i = 0; i < rest.length; i += step) {
    const y = rest[i]
    const size = bubble ? rest[i + 1] : undefined
    const points: number[][] = []
    const rows: number[] = []
    for (let r = 0; r < table.rowCount; r++) {
      const px = x[r]
      const py = y.values[r]
      if (px === null || px === undefined || py === null) continue
      if (size) {
        const ps = size.values[r]
        if (ps === null || ps <= 0) continue
        points.push([px, py, ps])
      } else points.push([px, py])
      rows.push(r)
    }
    series.push({ source: y, points, rows })
  }
  return { xName, xFormat, series }
}

/** Bubble diameters in pixels: area, not diameter, is proportional to the value. */
export function bubbleScale(maxSize: number): (size: number) => number {
  const largest = 44
  const smallest = 6
  return (size) => (maxSize > 0 ? Math.max(smallest, Math.sqrt(size / maxSize) * largest) : smallest)
}

export function buildScatter(spec: ChartSpec, table: ChartTable, env: Env = DEFAULT_ENV): ChartOption {
  const data = xyData(spec, table)
  const total = data.series.reduce((sum, s) => sum + s.points.length, 0)
  if (!total) {
    return emptyOption(spec.type === 'bubble'
      ? 'A bubble chart needs three columns of numbers: X, Y and size.'
      : 'A scatter chart needs two columns of numbers.')
  }

  const bubble = spec.type === 'bubble'
  const lines = spec.type === 'scatter' && spec.subtype === 'lines'
  const large = total > LARGE_THRESHOLD
  const maxSize = bubble ? Math.max(...data.series.flatMap((s) => s.points.map((p) => p[2]))) : 0
  const scale = bubbleScale(maxSize)
  const xIsDate = table.categoryKind === 'date' && table.categoryValues !== null
  const xFormat = spec.axes.x.format ?? data.xFormat
  const yFormat = valueFormat(spec, data.series[0].source)

  const series: SeriesOption[] = []
  const overlays: SeriesOption[] = []
  const legendNames: string[] = []
  data.series.forEach(({ source, points, rows }) => {
    const override = seriesOverride(spec, source.index)
    const color = seriesColor(spec, source.index)
    const name = seriesName(spec, source)
    if (!override.legendHidden) legendNames.push(name)
    const label = seriesLabelSpec(spec, override)
    const pointColors = override.points ?? {}
    const pointsData = Object.keys(pointColors).length
      ? points.map((p, i) => {
        const c = pointColors[String(rows[i])]?.color
        return c ? { value: p, itemStyle: { color: c } } : p
      })
      : points
    const width = override.lineWidth ?? 2
    const marks: Dict = {
      name,
      data: pointsData,
      symbol: markerSymbol(override.marker?.symbol),
      itemStyle: bubble
        // Overlapping bubbles stay readable: translucent fill, ring of surface.
        ? { color, opacity: 0.6, borderColor: THEME.surface, borderWidth: 1.5 }
        : { color, borderColor: THEME.surface, borderWidth: large ? 0 : 1 },
      emphasis: { focus: 'series', scale: 1.15 },
      label: {
        show: !!label && !large,
        position: labelPosition(label?.position ?? 'auto', 'point', false),
        color: THEME.inkSecondary,
        fontSize: 11,
        fontFamily: THEME.font,
        formatter: (item: { value: number[]; dataIndex: number }) => (label
          ? labelText(label, { value: item.value[1], category: formatValue(item.value[0], xFormat), series: name }, yFormat)
          : ''),
      },
    }
    if (lines) {
      series.push({
        ...marks,
        type: 'line',
        symbolSize: override.marker?.size ?? 7,
        showSymbol: !large && override.marker?.symbol !== 'none',
        smooth: override.smooth ? 0.35 : undefined,
        lineStyle: { width, color, type: dashArray(override.dash, width) },
        sampling: large ? 'lttb' : undefined,
      })
    } else {
      series.push({
        ...marks,
        type: 'scatter',
        symbolSize: bubble ? (value: number[]) => scale(value[2]) : override.marker?.size ?? 9,
        // Tens of thousands of dots are drawn in one pass instead of one element each.
        large: large && !bubble,
        largeThreshold: LARGE_THRESHOLD,
      })
    }

    if (override.trendline && !bubble) {
      const layer = trendLayer(points.map((p) => [p[0], p[1]] as const), override.trendline, color, name)
      if (layer) {
        if (!override.legendHidden) legendNames.push(layer.name)
        overlays.push(layer.series as SeriesOption)
      }
    }
    const reader = env.refs ? (ref: string) => env.refs?.[ref] ?? null : undefined
    for (const axisKey of ['y', 'x'] as const) {
      const bars = override.errorBars?.[axisKey]
      if (!bars) continue
      // Custom amounts are listed per source row; keep the ones of the plotted points.
      const pick = (ref: string) => {
        const all = reader?.(ref)
        return all ? rows.map((r) => all[r] ?? null) : null
      }
      const triples = errorBarData({ x: points.map((p) => p[0]), y: points.map((p) => p[1]) }, bars, axisKey, pick)
      overlays.push(errorBarSeries(`${name} ${axisKey.toUpperCase()} error bars`, triples, bars, axisKey, { color: THEME.ink }) as SeriesOption)
    }
  })
  series.push(...overlays)

  let xMax = 0
  let yMax = 0
  for (const { points } of data.series) {
    for (const [px, py] of points) {
      if (Math.abs(px) > xMax) xMax = Math.abs(px)
      if (Math.abs(py) > yMax) yMax = Math.abs(py)
    }
  }
  // One cloud of points is named by its axes, so it needs neither a legend nor an automatic title.
  const single = data.series.length === 1
  const { title, legend, box } = frame(single ? { ...spec, title: spec.title ?? '' } : spec, table, legendNames, !single, env)
  const xName = spec.axes.x.title || data.xName
  const yName = spec.axes.y.title || (single ? seriesName(spec, data.series[0].source) : '')
  // Years on X read as written, not as "2,024".
  const plainX = !xFormat && table.categoryValues !== null && looksLikeYears(table.categoryValues)
  const xAxis = valueAxis({ axis: { ...spec.axes.x, title: xName }, format: xFormat, maxAbs: xMax, horizontal: true, fit: true })
  if (plainX) (xAxis.axisLabel as Dict).formatter = (value: number) => String(value)
  if (xIsDate) (xAxis.axisLabel as Dict).formatter = (value: number) => formatValue(value, xFormat)
  const formatX = (value: number) => (plainX ? String(value) : formatValue(value, xFormat))

  return {
    ...baseOption(table),
    animation: !large,
    title,
    legend,
    grid: gridOf(box),
    tooltip: {
      ...tooltipBase('item'),
      formatter: (item: { seriesName: string; color: string; value: number[] }) => {
        if (!Array.isArray(item.value)) return ''
        const rows = [
          tooltipRow(null, data.xName || 'X', formatX(item.value[0])),
          tooltipRow(null, 'Y', formatValue(item.value[1], yFormat)),
        ]
        if (bubble) rows.push(tooltipRow(null, 'Size', formatValue(item.value[2], null)))
        return `<div style="margin-bottom:4px;">${tooltipRow(item.color, item.seriesName, '')}</div>${rows.join('')}`
      },
    },
    xAxis: { ...xAxis, splitLine: { show: spec.axes.x.gridlines, lineStyle: { color: THEME.grid } } },
    yAxis: valueAxis({ axis: { ...spec.axes.y, title: yName }, format: data.series[0].source.format, maxAbs: yMax, fit: true }),
    series,
  }
}
