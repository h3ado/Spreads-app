/** Funnel chart: stages of a process, widest first. */
import type { ChartTable } from '../data'
import { formatValue } from '../format'
import type { ChartSpec } from '../model'
import {
  baseOption, type ChartOption, DEFAULT_ENV, emptyOption, type Env, frame, inkOn, seriesName, SEQUENTIAL, THEME,
  tooltipBase, tooltipRow, tooltipTitle, valueFormat, visibleSeries,
} from './common'

/**
 * Stages are ordered, so they take one hue stepping from dark to light rather
 * than unrelated colours. The lightest step used still stands out from white.
 */
export function funnelColors(count: number): string[] {
  const darkest = 11
  const lightest = 3
  if (count <= 1) return [SEQUENTIAL[8]]
  return Array.from({ length: count }, (_, i) => SEQUENTIAL[Math.round(darkest - (i * (darkest - lightest)) / (count - 1))])
}

export function buildFunnel(spec: ChartSpec, table: ChartTable, env: Env = DEFAULT_ENV): ChartOption {
  const source = visibleSeries(spec, table)[0]
  const stages = (source?.values ?? [])
    .map((value, i) => ({ name: table.categories[i] || `Stage ${i + 1}`, value: value ?? 0 }))
    .filter((stage) => stage.value > 0)
    .sort((a, b) => b.value - a.value)
  if (!source || !stages.length) return emptyOption('A funnel chart needs one column of positive numbers.')

  const format = valueFormat(spec, source)
  const colors = funnelColors(stages.length)
  const first = stages[0].value
  const { title, legend, box } = frame(spec, table, stages.map((stage) => stage.name), false, env)

  return {
    ...baseOption(table),
    title,
    legend,
    tooltip: {
      ...tooltipBase('item'),
      formatter: (item: { name: string; value: number; color: string }) =>
        tooltipTitle(seriesName(spec, source))
        + tooltipRow(item.color, item.name, formatValue(item.value, format))
        + tooltipRow(null, 'Of first stage', `${formatValue((item.value / first) * 100, '0.#')}%`),
    },
    series: [{
      type: 'funnel',
      name: seriesName(spec, source),
      top: box.top,
      bottom: box.bottom,
      left: Math.max(box.left, Math.round(env.width * 0.12)),
      right: Math.max(box.right, Math.round(env.width * 0.12)),
      sort: 'descending',
      minSize: '6%',
      gap: 2,
      itemStyle: { borderWidth: 0 },
      label: {
        show: true,
        position: 'inside',
        fontSize: 12,
        fontFamily: THEME.font,
        formatter: (item: { name: string; value: number }) => `${item.name}  ${formatValue(item.value, format)}`,
      },
      emphasis: { label: { fontWeight: 600 } },
      data: stages.map((stage, i) => ({
        name: stage.name,
        value: stage.value,
        itemStyle: { color: colors[i] },
        label: { color: inkOn(colors[i]) },
      })),
    }],
  }
}
