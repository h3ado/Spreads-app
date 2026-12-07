/** Pie and doughnut charts: one series, each category a slice. */
import type { ChartTable } from '../data'
import { formatValue } from '../format'
import type { ChartSpec } from '../model'
import {
  baseOption, type ChartOption, DEFAULT_ENV, emptyOption, type Env, frame, paletteColor, seriesName, THEME,
  tooltipBase, tooltipRow, tooltipTitle, valueFormat, visibleSeries,
} from './common'

/** More slices than this are unreadable and run out of distinct colours: the smallest are folded together. */
export const MAX_SLICES = 8
export const OTHER_COLOR = '#b4b9c1'

export interface Slice {
  name: string
  value: number
  color: string
}

/**
 * Slices of a pie, in data order. Only positive values can be a share of a
 * whole. Beyond eight slices the smallest are merged into "Other" so every
 * remaining slice keeps its own hue.
 */
export function pieSlices(spec: ChartSpec, table: ChartTable): Slice[] {
  const series = visibleSeries(spec, table)[0]
  if (!series) return []
  const items = series.values
    .map((value, i) => ({ name: table.categories[i] || `Item ${i + 1}`, value: value ?? 0 }))
    .filter((item) => item.value > 0)
  if (items.length <= MAX_SLICES) return items.map((item, i) => ({ ...item, color: paletteColor(spec.palette, i) }))

  const keep = new Set([...items].sort((a, b) => b.value - a.value).slice(0, MAX_SLICES - 1))
  const kept = items.filter((item) => keep.has(item))
  const other = items.filter((item) => !keep.has(item)).reduce((sum, item) => sum + item.value, 0)
  return [
    ...kept.map((item, i) => ({ ...item, color: paletteColor(spec.palette, i) })),
    { name: 'Other', value: other, color: OTHER_COLOR },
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
  const outer = 70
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
        position: 'outside',
        color: THEME.inkSecondary,
        fontSize: 11,
        fontFamily: THEME.font,
        formatter: (item: { name: string; value: number }) =>
          (spec.dataLabels ? `${formatValue(item.value, format)} (${share(item.value)})` : share(item.value)),
      },
      labelLine: { length: 8, length2: 8, lineStyle: { color: THEME.axis } },
      emphasis: { scale: true, scaleSize: 4 },
      data: slices.map((slice) => ({ name: slice.name, value: slice.value, itemStyle: { color: slice.color } })),
    }],
  }
}
