/** Pie and doughnut charts: one series, each category a slice. */
import type { ChartTable } from '../data'
import { formatValue } from '../format'
import type { ChartSpec } from '../model'
import {
  baseOption, type ChartOption, DEFAULT_ENV, emptyOption, type Env, frame, paletteColor, seriesName, THEME,
  tooltipBase, tooltipRow, tooltipTitle, valueFormat, visibleSeries,
} from './common'
import { labelText } from './extras'

/** More slices than this are unreadable and run out of distinct colours: the smallest are folded together. */
export const MAX_SLICES = 8
export const OTHER_COLOR = '#b4b9c1'

export interface Slice {
  name: string
  value: number
  color: string
  /** Row of the source data; `-1` for the folded "Other" slice. */
  index: number
  /** Pulled out, % of the radius. */
  explode?: number
}

/**
 * Slices of a pie, in data order. Only positive values can be a share of a
 * whole. Beyond eight slices the smallest are merged into "Other" so every
 * remaining slice keeps its own hue.
 */
export function pieSlices(spec: ChartSpec, table: ChartTable): Slice[] {
  const series = visibleSeries(spec, table)[0]
  if (!series) return []
  const points = spec.series[String(series.index)]?.points ?? {}
  const items = series.values
    .map((value, i) => ({ name: table.categories[i] || `Item ${i + 1}`, value: value ?? 0, index: i }))
    .filter((item) => item.value > 0)
  // A colour set on a slice (Excel's data point fill) wins over the palette slot.
  const dress = (item: { name: string; value: number; index: number }, slot: number): Slice => ({
    ...item,
    color: points[String(item.index)]?.color ?? paletteColor(spec.palette, slot),
    explode: points[String(item.index)]?.explode,
  })
  if (items.length <= MAX_SLICES) return items.map(dress)

  const keep = new Set([...items].sort((a, b) => b.value - a.value).slice(0, MAX_SLICES - 1))
  const kept = items.filter((item) => keep.has(item))
  const other = items.filter((item) => !keep.has(item)).reduce((sum, item) => sum + item.value, 0)
  return [
    ...kept.map(dress),
    { name: 'Other', value: other, color: OTHER_COLOR, index: -1 },
  ]
}

export function buildPie(spec: ChartSpec, table: ChartTable, env: Env = DEFAULT_ENV): ChartOption {
  const source = visibleSeries(spec, table)[0]
  const slices = pieSlices(spec, table)
  if (!source || !slices.length) return emptyOption('A pie chart needs one column of positive numbers.')

  const format = valueFormat(spec, source)
  const total = slices.reduce((sum, slice) => sum + slice.value, 0)
  const share = (value: number) => `${formatValue((value / total) * 100, '0.#')}%`
  const { title, legend, box } = frame(spec, table, slices.map((slice) => slice.name), true, env)
  const doughnut = spec.subtype === 'doughnut'
  const override = spec.series[String(source.index)] ?? {}
  const label = override.label ?? null
  const showValues = override.labels ?? spec.dataLabels
  const name = seriesName(spec, source)
  // ECharts pulls all selected slices out by one distance: the largest explosion asked for, as pixels of the radius.
  const explode = Math.max(0, ...slices.map((slice) => slice.explode ?? 0))
  const radiusPx = (Math.min(env.width - box.left - box.right, env.height - box.top - box.bottom) / 2) * 0.76
  const outer = 76
  const inner = doughnut ? Math.round((outer * spec.options.holeSize) / 100) : 0

  return {
    ...baseOption(table),
    title,
    legend,
    tooltip: {
      ...tooltipBase('item'),
      formatter: (item: { name: string; value: number; color: string }) =>
        tooltipTitle(seriesName(spec, source)) + tooltipRow(item.color, item.name, `${formatValue(item.value, format)} (${share(item.value)})`),
    },
    series: [{
      type: 'pie',
      name: seriesName(spec, source),
      ...box,
      radius: [`${inner}%`, `${outer}%`],
      // Start at twelve o'clock and run clockwise, the way people read a pie.
      startAngle: 90,
      clockwise: true,
      avoidLabelOverlap: true,
      // Slices are parted by a gap of surface, not by an outline.
      itemStyle: { borderColor: THEME.surface, borderWidth: 2 },
      label: {
        show: true,
        position: label?.position === 'center' ? 'inside' : label?.position === 'insideEnd' ? 'inside' : 'outside',
        color: THEME.inkSecondary,
        fontSize: 11,
        fontFamily: THEME.font,
        formatter: (item: { name: string; value: number }) => {
          if (label && showValues !== false) {
            return labelText(label, { value: item.value, category: item.name, series: name, percent: (item.value / total) * 100 }, format)
          }
          return showValues ? `${formatValue(item.value, format)} (${share(item.value)})` : share(item.value)
        },
      },
      labelLine: { length: 8, length2: 8, lineStyle: { color: THEME.axis } },
      emphasis: { scale: true, scaleSize: 4 },
      selectedMode: explode ? 'multiple' : false,
      selectedOffset: Math.round((radiusPx * explode) / 100),
      data: slices.map((slice) => ({ name: slice.name, value: slice.value, itemStyle: { color: slice.color }, selected: (slice.explode ?? 0) > 0 || undefined })),
    }],
  }
}
