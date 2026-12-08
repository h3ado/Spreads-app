/** Scatter (XY) and bubble charts, with an optional least-squares trendline. */
import { type ChartTable, looksLikeYears, type TableSeries } from '../data'
import { formatGeneral, formatValue } from '../format'
import type { ChartSpec } from '../model'
import { linearRegression, type Regression } from '../stats'
import {
  baseOption, type ChartOption, DEFAULT_ENV, type Dict, emptyOption, type Env, frame, gridOf, LARGE_THRESHOLD,
  seriesColor, seriesName, type SeriesOption, THEME, tooltipBase, tooltipRow, valueAxis, valueFormat,
  visibleSeries,
} from './common'

export interface XYSeries {
  source: TableSeries
  /** `[x, y]` or, for bubbles, `[x, y, size]`. Rows missing X or Y are left out. */
  points: number[][]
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
    for (let r = 0; r < table.rowCount; r++) {
      const px = x[r]
      const py = y.values[r]
      if (px === null || px === undefined || py === null) continue
      if (size) {
        const ps = size.values[r]
        if (ps === null || ps <= 0) continue
        points.push([px, py, ps])
      } else points.push([px, py])
    }
    series.push({ source: y, points })
  }
  return { xName, xFormat, series }
}

/** `y = 2.5x + 10`, with the coefficients rounded for reading. */
export function trendEquation(fit: Regression): string {
  const number = (value: number) => formatGeneral(Number(value.toPrecision(4)))
  const sign = fit.intercept < 0 ? '−' : '+'
  return `y = ${number(fit.slope)}x ${sign} ${number(Math.abs(fit.intercept))}`
}

export function trendLabel(fit: Regression): string {
  return `${trendEquation(fit)}   R² = ${formatValue(fit.r2, '0.000')}`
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
  const legendNames: string[] = []
  data.series.forEach(({ source, points }) => {
    const color = seriesColor(spec, source.index)
    const name = seriesName(spec, source)
    legendNames.push(name)
    const marks: Dict = {
      name,
      data: points,
      symbol: 'circle',
      itemStyle: bubble
        // Overlapping bubbles stay readable: translucent fill, ring of surface.
        ? { color, opacity: 0.6, borderColor: THEME.surface, borderWidth: 1.5 }
        : { color, borderColor: THEME.surface, borderWidth: large ? 0 : 1 },
      emphasis: { focus: 'series', scale: 1.15 },
      label: {
        show: spec.dataLabels && !large,
        position: 'top',
        color: THEME.inkSecondary,
        fontSize: 11,
        formatter: (item: { value: number[] }) => formatValue(item.value[1], yFormat),
      },
    }
    if (lines) {
      series.push({ ...marks, type: 'line', symbolSize: 7, showSymbol: !large, lineStyle: { width: 2, color }, sampling: large ? 'lttb' : undefined })
    } else {
      series.push({
        ...marks,
        type: 'scatter',
        symbolSize: bubble ? (value: number[]) => scale(value[2]) : 9,
        // Tens of thousands of dots are drawn in one pass instead of one element each.
        large: large && !bubble,
        largeThreshold: LARGE_THRESHOLD,
      })
    }

    if (spec.options.trendline && !bubble) {
      const fit = linearRegression(points.map((p) => [p[0], p[1]] as const))
      if (fit) {
        let minX = Infinity
        let maxX = -Infinity
        for (const [px] of points) {
          if (px < minX) minX = px
          if (px > maxX) maxX = px
        }
        const at = (px: number) => [px, fit.slope * px + fit.intercept]
        const label = trendLabel(fit)
        legendNames.push(`${name} trend`)
        series.push({
          type: 'line',
          name: `${name} trend`,
          data: [at(minX), { value: at((minX + maxX) / 2), label: { show: true, formatter: label } }, at(maxX)],
          // A fitted line is a model, not data: dashed, and it never takes the pointer.
          lineStyle: { width: 1.5, type: [6, 4], color },
          itemStyle: { color },
          symbol: 'circle',
          symbolSize: 0.01,
          silent: true,
          tooltip: { show: false },
          label: { show: false, position: fit.slope >= 0 ? 'insideTopLeft' : 'insideTopRight', distance: 6, color: THEME.ink, fontSize: 11, fontFamily: THEME.font, backgroundColor: 'rgba(255,255,255,0.85)', padding: [2, 4], borderRadius: 3 },
          // Kept on the series so tests and the editor can read the fit without redoing it.
          trend: { slope: fit.slope, intercept: fit.intercept, r2: fit.r2, label },
        })
      }
    }
  })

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
