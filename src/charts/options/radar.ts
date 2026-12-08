/** Radar charts: each category is a spoke, each series a ring around them. */
import type { ChartTable } from '../data'
import { formatValue } from '../format'
import type { ChartSpec } from '../model'
import { niceCeil } from '../stats'
import {
  baseOption, type ChartOption, DEFAULT_ENV, emptyOption, type Env, frame, maxAbsOf, seriesColor, seriesName, THEME,
  tooltipBase, tooltipRow, tooltipTitle, valueFormat, visibleSeries,
} from './common'

export function buildRadar(spec: ChartSpec, table: ChartTable, env: Env = DEFAULT_ENV): ChartOption {
  const shown = visibleSeries(spec, table)
  if (!shown.length) return emptyOption('Select a range that contains numbers.')
  if (table.rowCount < 3) return emptyOption('A radar chart needs at least three categories.')

  const filled = spec.subtype === 'filled'
  // Every spoke shares one scale, so shapes can be compared across spokes.
  const max = spec.axes.y.max ?? niceCeil(maxAbsOf(shown))
  const min = spec.axes.y.min ?? Math.min(0, ...shown.flatMap((series) => series.values.map((value) => value ?? 0)))
  const names = shown.map((series) => seriesName(spec, series))
  const { title, legend, box } = frame(spec, table, names, shown.length > 1, env)
  const plotWidth = env.width - box.left - box.right
  const plotHeight = env.height - box.top - box.bottom
  // Leave room around the web for the spoke labels.
  const radius = Math.max(20, Math.min(plotWidth / 2 - 56, plotHeight / 2 - 18))

  return {
    ...baseOption(table),
    title,
    legend,
    tooltip: {
      ...tooltipBase('item'),
      formatter: (item: { name: string; color: string; value: Array<number | null>; dataIndex: number }) => {
        const format = valueFormat(spec, shown[item.dataIndex])
        return tooltipTitle(item.name) + table.categories
          .map((category, i) => tooltipRow(i === 0 ? item.color : null, category, item.value[i] === null ? '–' : formatValue(item.value[i], format)))
          .join('')
      },
    },
    radar: {
      center: [Math.round(box.left + plotWidth / 2), Math.round(box.top + plotHeight / 2)],
      radius: Math.round(radius),
      startAngle: 90,
      splitNumber: 4,
      indicator: table.categories.map((name) => ({ name, max, min })),
      axisName: { color: THEME.inkSecondary, fontSize: 11, fontFamily: THEME.font, overflow: 'truncate', width: 90 },
      axisLine: { lineStyle: { color: THEME.grid } },
      splitLine: { show: spec.axes.y.gridlines, lineStyle: { color: THEME.grid } },
      splitArea: { show: false },
    },
    series: [{
      type: 'radar',
      symbol: 'circle',
      symbolSize: 6,
      emphasis: { focus: 'self', lineStyle: { width: 3 } },
      data: shown.map((series) => {
        const color = seriesColor(spec, series.index)
        return {
          name: seriesName(spec, series),
          // A spoke with no value sits on the inner ring rather than breaking the outline.
          value: series.values.map((value) => value ?? min),
          itemStyle: { color, borderColor: THEME.surface, borderWidth: 1 },
          lineStyle: { color, width: 2 },
          areaStyle: filled ? { color, opacity: 0.18 } : undefined,
          label: {
            show: spec.dataLabels,
            color: THEME.inkSecondary,
            fontSize: 10,
            formatter: (item: { value: number }) => formatValue(item.value, valueFormat(spec, series)),
          },
        }
      }),
    }],
  }
}
