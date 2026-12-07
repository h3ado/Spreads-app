/** Gauge: one value against a minimum and a maximum. */
import type { ChartTable } from '../data'
import { formatValue } from '../format'
import type { ChartSpec } from '../model'
import { niceCeil } from '../stats'
import {
  baseOption, type ChartOption, DEFAULT_ENV, emptyOption, type Env, frame, paletteColor, seriesName, SEQUENTIAL,
  THEME, valueFormat, visibleSeries,
} from './common'

export interface GaugeReading {
  name: string
  value: number
  min: number
  max: number
}

/** The first number in the data, and the scale it is read against. */
export function gaugeReading(spec: ChartSpec, table: ChartTable): GaugeReading | null {
  for (const series of visibleSeries(spec, table)) {
    const row = series.values.findIndex((value) => value !== null)
    if (row < 0) continue
    const value = series.values[row] as number
    const min = spec.options.gaugeMin
    // Shares (0–1 with a percent format) read against 100%; everything else against a round number above it.
    const percent = /%/.test(series.format ?? '')
    const auto = percent && value <= 1 ? 1 : value <= 100 && value > 1 ? 100 : niceCeil(Math.max(value, min + 1))
    const max = spec.options.gaugeMax !== null && spec.options.gaugeMax > min ? spec.options.gaugeMax : auto
    const label = table.hasCategories && table.categories[row] ? table.categories[row] : seriesName(spec, series)
    return { name: /^Series \d+$/.test(label) ? '' : label, value, min, max }
  }
  return null
}

export function buildGauge(spec: ChartSpec, table: ChartTable, env: Env = DEFAULT_ENV): ChartOption {
  const reading = gaugeReading(spec, table)
  if (!reading) return emptyOption('A gauge needs a cell with a number.')
  const source = visibleSeries(spec, table)[0]
  const format = valueFormat(spec, source)
  const color = spec.series['0']?.color || paletteColor(spec.palette, 0)
  // A single reading is named by the title; it is not repeated under the dial.
  const { title, box } = frame({ ...spec, title: spec.title ?? reading.name }, table, [], false, env)
  const plotWidth = env.width - box.left - box.right
  const plotHeight = env.height - box.top - box.bottom
  // The dial is a 230° arc: it reaches one radius above its centre and 0.42 below,
  // with the two end labels under the ends of the arc.
  const labelBand = 18
  const radius = Math.max(30, Math.min(plotWidth / 2 - 8, (plotHeight - labelBand) / 1.42))
  const thickness = Math.max(8, Math.min(18, Math.round(radius / 7)))
  const centerY = box.top + (plotHeight - labelBand - radius * 1.42) / 2 + radius

  return {
    ...baseOption(table),
    title,
    series: [{
      type: 'gauge',
      name: reading.name,
      min: reading.min,
      max: reading.max,
      startAngle: 205,
      endAngle: -25,
      center: ['50%', Math.round(centerY)],
      radius: Math.round(radius),
      progress: { show: true, width: thickness, roundCap: true, itemStyle: { color } },
      // The unfilled track is a light step of the same hue, so the dial reads as one bar.
      axisLine: { roundCap: true, lineStyle: { width: thickness, color: [[1, SEQUENTIAL[0]]] } },
      pointer: { show: false },
      axisTick: { show: false },
      splitLine: { show: false },
      // Only the two ends of the scale are labelled.
      splitNumber: 1,
      axisLabel: {
        distance: -thickness - 14,
        color: THEME.inkSecondary,
        fontSize: 11,
        fontFamily: THEME.font,
        formatter: (value: number) => formatValue(value, format),
      },
      title: { show: false },
      detail: {
        valueAnimation: false,
        offsetCenter: [0, '-6%'],
        color: THEME.ink,
        fontSize: Math.max(18, Math.min(36, Math.round(radius / 3.2))),
        fontWeight: 600,
        fontFamily: THEME.font,
        formatter: (value: number) => formatValue(value, format),
      },
      data: [{ value: reading.value, name: reading.name }],
    }],
  }
}
