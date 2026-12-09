/**
 * Per-series and per-point details shared by the category (cartesian) and XY
 * (scatter) builders: data labels, markers, line style, per-point colours,
 * trendlines and error bars. Pure: spec and numbers in, ECharts pieces out.
 */
import { formatValue } from '../format'
import type { ChartSpec, ErrorBarSpec, LabelSpec, LineDash, MarkerSymbol, SeriesOverride, TrendlineSpec } from '../model'
import { errorBars, fitTrend, movingAverage, sampleCurve, TREND_LABELS, type TrendFit, trendEquation } from '../trend'
import { type Dict, mix, THEME } from './common'

// ------------------------------------------------------------------ labels

export interface LabelContext {
  /** Value shown, already in display units. */
  value: number | null
  category: string
  series: string
  /** 0–100, pie only. */
  percent?: number
}

/** The text of one data label: the parts the series asks for, joined like Excel (", "). */
export function labelText(spec: LabelSpec, ctx: LabelContext, format: string | null): string {
  const parts: string[] = []
  if (spec.series && ctx.series) parts.push(ctx.series)
  if (spec.category && ctx.category) parts.push(ctx.category)
  if (spec.value && ctx.value !== null) parts.push(formatValue(ctx.value, spec.format ?? format))
  if (spec.percent && ctx.percent !== undefined) parts.push(`${formatValue(ctx.percent, '0.#')}%`)
  return parts.join(', ')
}

/** ECharts label position for an Excel one, for bars (`vertical` columns or horizontal bars) and for points. */
export function labelPosition(position: LabelSpec['position'], mark: 'column' | 'bar' | 'point', stacked: boolean): string {
  switch (position) {
    case 'center': return 'inside'
    case 'insideEnd': return mark === 'bar' ? 'insideRight' : 'insideTop'
    case 'insideBase': return mark === 'bar' ? 'insideLeft' : 'insideBottom'
    case 'outsideEnd': return mark === 'bar' ? 'right' : 'top'
    case 'above': return 'top'
    case 'below': return 'bottom'
    case 'left': return 'left'
    case 'right': return 'right'
    default: return stacked ? 'inside' : mark === 'bar' ? 'right' : 'top'
  }
}

/** Whether a series shows labels, and with what settings. */
export function seriesLabelSpec(spec: ChartSpec, override: SeriesOverride): LabelSpec | null {
  const on = override.labels ?? spec.dataLabels
  if (!on) return null
  return override.label ?? { value: true, category: false, series: false, percent: false, position: 'auto', format: null }
}

// ----------------------------------------------------------------- markers

const SYMBOLS: Record<Exclude<MarkerSymbol, 'auto'>, string> = {
  none: 'none',
  circle: 'circle',
  square: 'rect',
  diamond: 'diamond',
  triangle: 'triangle',
  // ECharts has no x, plus or dash; SVG paths stand in.
  x: 'path://M0,0L10,10M10,0L0,10',
  plus: 'path://M5,0L5,10M0,5L10,5',
  dash: 'path://M0,4L10,4L10,6L0,6Z',
}

export function markerSymbol(symbol: MarkerSymbol | undefined, fallback = 'circle'): string {
  return !symbol || symbol === 'auto' ? fallback : SYMBOLS[symbol]
}

export function dashArray(dash: LineDash | undefined, width: number): number[] | 'solid' {
  switch (dash) {
    case 'dash': return [4 * width, 3 * width]
    case 'dot': return [width, 2 * width]
    case 'dashDot': return [4 * width, 2 * width, width, 2 * width]
    case 'longDash': return [8 * width, 3 * width]
    default: return 'solid'
  }
}

// ---------------------------------------------------------------- per-point

/**
 * Series data with per-point overrides: a colour set on a point, and for
 * negative values of an "invert if negative" column, a pale tint of the series
 * colour with an outline of the colour itself (Excel's inverted fill).
 */
export function pointData(values: ReadonlyArray<number | null>, override: SeriesOverride, color: string): unknown[] {
  const points = override.points ?? {}
  const invert = override.invertIfNegative === true
  if (!Object.keys(points).length && !invert) return values as unknown[]
  return values.map((value, i) => {
    const point = points[String(i)]
    const negative = invert && value !== null && value < 0
    if (!point?.color && !negative) return value
    const fill = point?.color ?? color
    return {
      value,
      itemStyle: negative ? { color: mix(fill, 255, 0.75), borderColor: fill, borderWidth: 1 } : { color: fill },
    }
  })
}

// --------------------------------------------------------------- trendlines

export interface TrendLayer {
  series: Dict
  fit: TrendFit | null
  /** Legend text, e.g. "Linear (Sales)". */
  name: string
  label: string
}

export function trendName(trend: TrendlineSpec, seriesName: string): string {
  if (trend.name) return trend.name
  if (trend.type === 'movingAverage') return `${trend.period} per. Mov. Avg. (${seriesName})`
  if (trend.type === 'polynomial') return `Poly. (${seriesName})`
  return `${TREND_LABELS[trend.type].replace('Logarithmic', 'Log.').replace('Exponential', 'Expon.')} (${seriesName})`
}

/** The equation and R² line shown on the chart, as the trendline asks. */
export function trendLabel(trend: TrendlineSpec, fit: TrendFit | null): string {
  if (!fit) return ''
  const parts: string[] = []
  if (trend.showEquation && fit.type !== 'movingAverage') parts.push(trendEquation(fit))
  if (trend.showR2 && Number.isFinite(fit.r2)) parts.push(`R² = ${formatValue(fit.r2, '0.0000')}`)
  return parts.join('\n')
}

/**
 * A trendline as a line series of `[x, y]` points, in the X units the points use
 * (1, 2, 3… for categories as in Excel; serial numbers for dates). Forecasts
 * extend the curve before the first and after the last point.
 */
export function trendLayer(points: ReadonlyArray<readonly [number, number]>, trend: TrendlineSpec, color: string, seriesName: string, toX: (x: number) => number = (x) => x): TrendLayer | null {
  if (points.length < 2) return null
  const name = trendName(trend, seriesName)
  let data: Array<[number, number]>
  let fit: TrendFit | null = null
  if (trend.type === 'movingAverage') {
    data = movingAverage(points, trend.period)
    if (!data.length) return null
  } else {
    fit = fitTrend(points, { type: trend.type, order: trend.order, intercept: trend.intercept })
    if (!fit) return null
    let x0 = Infinity
    let x1 = -Infinity
    for (const [x] of points) {
      x0 = Math.min(x0, x)
      x1 = Math.max(x1, x)
    }
    x0 -= trend.backward
    x1 += trend.forward
    // Logarithmic and power curves do not exist at or below zero.
    if ((trend.type === 'logarithmic' || trend.type === 'power') && x0 <= 0) x0 = Math.min(...points.map((p) => p[0]).filter((x) => x > 0))
    data = sampleCurve(fit, x0, x1)
  }
  const label = trendLabel(trend, fit)
  const last = data.length - 1
  return {
    name,
    fit,
    label,
    series: {
      type: 'line',
      name,
      data: data.map(([x, y], i) => (i === last && label
        ? { value: [toX(x), y], label: { show: true, formatter: label } }
        : [toX(x), y])),
      // A fitted line is a model, not data: dashed, thinner, and it never takes the pointer.
      lineStyle: { width: 1.5, type: [6, 4], color },
      itemStyle: { color },
      // A near-invisible symbol: ECharts only draws point labels (the equation) where a symbol is shown.
      symbol: 'circle',
      symbolSize: 0.01,
      showSymbol: true,
      smooth: false,
      silent: true,
      z: 3,
      tooltip: { show: false },
      label: {
        show: false,
        // Left of the last point and above it, so the text stays inside the plot.
        position: 'left',
        verticalAlign: 'bottom',
        align: 'right',
        distance: 6,
        color: THEME.ink,
        fontSize: 11,
        fontFamily: THEME.font,
        backgroundColor: THEME.surface === '#ffffff' ? 'rgba(255,255,255,0.85)' : 'rgba(25,25,25,0.85)',
        padding: [2, 4],
        borderRadius: 3,
        lineHeight: 15,
      },
      // Kept on the series so tests and the editor can read the fit without redoing it.
      trend: fit ? { type: fit.type, coefficients: fit.coefficients, r2: fit.r2, label } : { type: 'movingAverage', label },
    },
  }
}

// --------------------------------------------------------------- error bars

/**
 * Resolves the amounts of custom error bars. `read` turns a `Sheet!A1:A9`
 * reference into numbers (the controller reads cells; tests pass arrays).
 */
export type RangeReader = (ref: string) => Array<number | null> | null

export interface ErrorBarInput {
  /** X of each point (category index from 0, a serial date, or an XY x value). */
  x: ReadonlyArray<number>
  /** Y of each point. */
  y: ReadonlyArray<number | null>
}

/** `[x, low, high]` triples for an error bar series on the value axis (`axis` 'y') or across X (`axis` 'x'). */
export function errorBarData(input: ErrorBarInput, spec: ErrorBarSpec, axis: 'x' | 'y', read?: RangeReader): Array<[number, number, number, number]> {
  const along = axis === 'y' ? input.y : input.x
  const plus = spec.type === 'custom' && spec.plus ? read?.(spec.plus) ?? [] : undefined
  const minus = spec.type === 'custom' && spec.minus ? read?.(spec.minus) ?? [] : undefined
  const bars = errorBars(along, { type: spec.type, value: spec.value, direction: spec.direction, plus, minus })
  const out: Array<[number, number, number, number]> = []
  bars.forEach((bar, i) => {
    const y = input.y[i]
    if (!bar || y === null || y === undefined) return
    // [x, y, low, high]: the bar runs from low to high along its axis, through the point.
    out.push([input.x[i], y, bar.low, bar.high])
  })
  return out
}

/**
 * An error-bar layer as an ECharts custom series. `offset(api)` returns the
 * pixel shift of this series' bar inside its category (clustered columns), so
 * the whisker sits on its own column.
 */
export function errorBarSeries(name: string, data: Array<[number, number, number, number]>, spec: ErrorBarSpec, axis: 'x' | 'y', options: {
  horizontal?: boolean
  color?: string
  xAxisIndex?: number
  yAxisIndex?: number
  /** Fraction of a category's width to move the whisker by (clustered columns). */
  shift?: number
}): Dict {
  const color = options.color ?? THEME.ink
  const cap = spec.cap
  const horizontalBars = options.horizontal === true
  const shift = options.shift ?? 0
  return {
    type: 'custom',
    name,
    data,
    xAxisIndex: options.xAxisIndex,
    yAxisIndex: options.yAxisIndex,
    silent: true,
    z: 4,
    tooltip: { show: false },
    // Kept for tests: what each whisker spans.
    errorBars: { axis, spec },
    encode: horizontalBars ? { x: [1, 2, 3], y: 0 } : { x: 0, y: [1, 2, 3] },
    renderItem: (_params: unknown, api: {
      value(i: number): number
      coord(point: number[]): number[]
      size?(value: number[]): number[]
    }) => {
      const x = api.value(0)
      const y = api.value(1)
      const low = api.value(2)
      const high = api.value(3)
      // Points in data space: [category or x, value]; horizontal bar charts swap them on screen.
      const at = (cx: number, cy: number) => (horizontalBars ? api.coord([cy, cx]) : api.coord([cx, cy]))
      let a: number[]
      let b: number[]
      if (axis === 'y') {
        a = at(x, low)
        b = at(x, high)
      } else {
        a = at(low, y)
        b = at(high, y)
      }
      if (shift && api.size) {
        const slot = api.size(horizontalBars ? [0, 1] : [1, 0])
        const px = (horizontalBars ? slot[1] : slot[0]) * shift
        if (horizontalBars) {
          a = [a[0], a[1] + px]
          b = [b[0], b[1] + px]
        } else {
          a = [a[0] + px, a[1]]
          b = [b[0] + px, b[1]]
        }
      }
      const vertical = (axis === 'y') !== horizontalBars
      const half = 4
      const style = { stroke: color, lineWidth: 1.25 }
      const children: Dict[] = [{ type: 'line', shape: { x1: a[0], y1: a[1], x2: b[0], y2: b[1] }, style }]
      if (cap) {
        for (const p of [a, b]) {
          children.push(vertical
            ? { type: 'line', shape: { x1: p[0] - half, y1: p[1], x2: p[0] + half, y2: p[1] }, style }
            : { type: 'line', shape: { x1: p[0], y1: p[1] - half, x2: p[0], y2: p[1] + half }, style })
        }
      }
      return { type: 'group', children }
    },
  }
}
