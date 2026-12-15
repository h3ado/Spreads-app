/** Waterfall chart: how a starting value becomes an ending one through rises and falls. */
import type { ChartTable } from '../data'
import { formatValue } from '../format'
import type { ChartSpec } from '../model'
import { safeCssColor } from '../../security/css-color'
import { waterfall, type WaterfallStep } from '../stats'
import {
  axisRoom, baseOption, categoryAxis, type ChartOption, DEFAULT_ENV, type Dict, emptyOption, type Env, frame, gridOf,
  seriesName, type SeriesOption, THEME, tooltipBase, tooltipRow, tooltipTitle, valueAxis, valueFormat, visibleSeries,
} from './common'

/** Read at build time: the theme can change between builds. */
const themeColor = (kind: WaterfallStep['kind']): string => (kind === 'increase' ? THEME.increase : kind === 'decrease' ? THEME.decrease : THEME.total)

const LABELS: Record<WaterfallStep['kind'], string> = { increase: 'Increase', decrease: 'Decrease', total: 'Total' }

/** A chart's own step colour and legend name (`options.waterfallSteps`, e.g. a variance bridge), else the theme's. */
function stepStyle(spec: ChartSpec) {
  const steps = spec.options.waterfallSteps ?? {}
  return {
    colorOf: (kind: WaterfallStep['kind']): string => safeCssColor(steps[kind]?.color, themeColor(kind)),
    labelOf: (kind: WaterfallStep['kind']): string => steps[kind]?.label || LABELS[kind],
  }
}

/** Categories that read like totals ("Total", "Net income", "Closing balance") start out marked as totals. */
export function guessTotals(categories: ReadonlyArray<string>): number[] {
  return categories.flatMap((label, i) => (/^(sub\s*|grand\s*)?total\b|^net\b|\b(ending|closing|opening|starting)\b/i.test(label.trim()) ? [i] : []))
}

/**
 * Rows drawn as totals. Totals are kept by category name, so inserting or
 * sorting rows does not move them onto other rows; charts from before that
 * (and files that only give positions) fall back to row positions.
 */
export function totalIndexes(spec: ChartSpec, categories: ReadonlyArray<string>): number[] {
  const labels = spec.options.totalLabels ?? []
  if (labels.length) {
    const wanted = new Set(labels)
    return categories.flatMap((label, i) => (wanted.has(label) ? [i] : []))
  }
  return spec.options.totals
}

interface RenderApi {
  value(dimension: number): number
  coord(point: number[]): number[]
  size(span: number[]): number[]
}

export function buildWaterfall(spec: ChartSpec, table: ChartTable, env: Env = DEFAULT_ENV): ChartOption {
  const source = visibleSeries(spec, table)[0]
  if (!source || table.rowCount === 0) return emptyOption('A waterfall chart needs one column of numbers.')
  const { colorOf, labelOf } = stepStyle(spec)

  const steps = waterfall(source.values, totalIndexes(spec, table.categories))
  const format = valueFormat(spec, source)
  const signed = (step: WaterfallStep) =>
    (step.kind === 'total' || step.value < 0 ? '' : '+') + formatValue(step.value, format)
  const last = steps.length - 1
  let maxAbs = 0
  for (const step of steps) if (step) maxAbs = Math.max(maxAbs, Math.abs(step.start), Math.abs(step.end))

  const kinds = (['increase', 'decrease', 'total'] as const).filter((kind) => steps.some((step) => step?.kind === kind))
  const { title, legend, box } = frame(spec, table, kinds.map((kind) => labelOf(kind)), true, env)

  const bars: SeriesOption = {
    type: 'custom',
    name: seriesName(spec, source),
    // [category index, bar start, bar end, cell value]; both ends feed the axis range.
    data: steps.map((step, i) => (step
      ? { value: [i, step.start, step.end, step.value], itemStyle: { color: colorOf(step.kind) }, kind: step.kind }
      : { value: [i, null, null, null] })),
    encode: { x: 0, y: [1, 2] },
    renderItem: (_params: unknown, api: RenderApi) => {
      const index = api.value(0)
      const startValue = api.value(1)
      const endValue = api.value(2)
      if (Number.isNaN(startValue) || Number.isNaN(endValue)) return null
      const start = api.coord([index, startValue])
      const end = api.coord([index, endValue])
      const band = api.size([1, 0])[0]
      const width = Math.max(2, Math.min(28, band * 0.6))
      const top = Math.min(start[1], end[1])
      const height = Math.max(1, Math.abs(start[1] - end[1]))
      const step = steps[index]
      const children: Dict[] = [{
        type: 'rect',
        shape: { x: start[0] - width / 2, y: top, width, height, r: 2 },
        style: { fill: step ? colorOf(step.kind) : THEME.total },
      }]
      // A hairline carries each bar's level across to the next one.
      if (index < last && steps[index + 1]) {
        const next = api.coord([index + 1, endValue])
        children.push({
          type: 'line',
          shape: { x1: end[0] + width / 2, y1: end[1], x2: next[0] - width / 2, y2: end[1] },
          style: { stroke: THEME.axis, lineWidth: 1 },
          silent: true,
        })
      }
      if (spec.dataLabels && step) {
        const above = step.end >= step.start
        children.push({
          type: 'text',
          style: {
            text: signed(step),
            x: start[0],
            y: above ? top - 4 : top + height + 4,
            align: 'center',
            verticalAlign: above ? 'bottom' : 'top',
            fill: THEME.inkSecondary,
            fontSize: 11,
            fontFamily: THEME.font,
          },
          silent: true,
        })
      }
      return { type: 'group', children }
    },
  }

  // Empty series whose only job is to put Increase / Decrease / Total in the legend.
  const keys: SeriesOption[] = kinds.map((kind) => ({ type: 'bar', name: labelOf(kind), data: [], itemStyle: { color: colorOf(kind) } }))

  return {
    ...baseOption(table),
    title,
    legend: legend && { ...legend, selectedMode: false },
    grid: gridOf(box),
    tooltip: {
      ...tooltipBase('item'),
      formatter: (item: { dataIndex: number; color: string }) => {
        const step = steps[item.dataIndex]
        if (!step) return ''
        return tooltipTitle(table.categories[item.dataIndex] ?? '')
          + tooltipRow(colorOf(step.kind), labelOf(step.kind), signed(step))
          + (step.kind === 'total' ? '' : tooltipRow(null, 'Running total', formatValue(step.end, format)))
      },
    },
    xAxis: categoryAxis({ labels: table.categories, axis: spec.axes.x, room: axisRoom(env, box) }),
    yAxis: valueAxis({ axis: spec.axes.y, format: source.format, maxAbs }),
    series: [bars, ...keys],
  }
}
