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

/** Rough width of label text at 12px. */
const CHAR_WIDTH = 6.8

export interface FunnelStage {
  name: string
  value: number
  /** The label: name and formatted value. */
  text: string
}

/** Stages with a positive value, widest first. */
export function funnelStages(spec: ChartSpec, table: ChartTable): FunnelStage[] {
  const source = visibleSeries(spec, table)[0]
  if (!source) return []
  const format = valueFormat(spec, source)
  return source.values
    .map((value, i) => ({ name: table.categories[i] || `Stage ${i + 1}`, value: value ?? 0 }))
    .filter((stage) => stage.value > 0)
    .sort((a, b) => b.value - a.value)
    .map((stage) => ({ ...stage, text: `${stage.name}  ${formatValue(stage.value, format)}` }))
}

/**
 * Whether each stage's label fits inside it when the funnel is `width` pixels
 * wide at the top. A label that would spill out of its stage is written beside
 * it instead of being cut off.
 */
export function labelsFit(stages: ReadonlyArray<FunnelStage>, width: number): boolean[] {
  const top = stages[0]?.value ?? 1
  return stages.map((stage, i) => {
    // A stage tapers from its own width to the next stage's; the label sits across its middle.
    const next = stages[i + 1]?.value ?? stage.value * 0.6
    const middle = width * ((stage.value + next) / 2 / top)
    return stage.text.length * CHAR_WIDTH + 16 <= middle
  })
}

export function buildFunnel(spec: ChartSpec, table: ChartTable, env: Env = DEFAULT_ENV): ChartOption {
  const source = visibleSeries(spec, table)[0]
  const stages = funnelStages(spec, table)
  if (!source || !stages.length) return emptyOption('A funnel chart needs one column of positive numbers.')

  const format = valueFormat(spec, source)
  const colors = funnelColors(stages.length)
  const first = stages[0].value
  const { title, legend, box } = frame(spec, table, stages.map((stage) => stage.name), false, env)

  // Centre the funnel when every label fits inside; otherwise shift it left to make room beside it.
  const plot = env.width - box.left - box.right
  const margin = Math.round(plot * 0.12)
  const beside = Math.min(180, Math.round(plot * 0.4))
  let inside = labelsFit(stages, plot - margin * 2)
  const centred = inside.every(Boolean)
  if (!centred) inside = labelsFit(stages, plot - margin - beside)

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
      left: box.left + margin,
      right: box.right + (centred ? margin : beside),
      sort: 'descending',
      minSize: '6%',
      gap: 2,
      itemStyle: { borderWidth: 0 },
      label: {
        show: true,
        fontSize: 12,
        fontFamily: THEME.font,
        formatter: (item: { dataIndex: number }) => stages[item.dataIndex]?.text ?? '',
      },
      labelLine: { length: 10, lineStyle: { color: THEME.axis } },
      emphasis: { label: { fontWeight: 600 } },
      data: stages.map((stage, i) => ({
        name: stage.name,
        value: stage.value,
        itemStyle: { color: colors[i] },
        // Inside a fill the ink is black or white by the fill; beside it, ordinary text ink.
        label: inside[i] ? { position: 'inside', color: inkOn(colors[i]) } : { position: 'right', color: THEME.ink },
      })),
    }],
  }
}
