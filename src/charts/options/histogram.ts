/** Histogram (distribution of one column of numbers) and Pareto (sorted bars with a cumulative line). */
import type { ChartTable } from '../data'
import { formatGeneral, formatValue } from '../format'
import type { ChartSpec } from '../model'
import { histogram, pareto, type ParetoItem } from '../stats'
import {
  axisRoom, baseOption, categoryAxis, type ChartOption, DEFAULT_ENV, type Dict, emptyOption, type Env, frame, gridOf,
  paletteColor, seriesColor, seriesName, type SeriesOption, THEME, tooltipBase, tooltipRow, tooltipTitle, valueAxis,
  valueFormat, visibleSeries,
} from './common'

export interface Bin {
  label: string
  count: number
  from: number
  to: number
}

/** Edge labels need just enough decimals to tell neighbouring edges apart. */
function edgeFormatter(width: number, pattern: string | null): (value: number) => string {
  if (pattern && !/^general$/i.test(pattern)) return (value) => formatValue(value, pattern)
  const decimals = width >= 1 ? (Number.isInteger(width) ? 0 : 1) : Math.min(8, Math.ceil(-Math.log10(width)) + 1)
  return (value) => formatGeneral(Number(value.toFixed(decimals)))
}

export function histogramBins(spec: ChartSpec, table: ChartTable): Bin[] {
  const source = visibleSeries(spec, table)[0]
  const values = (source?.values ?? []).filter((value): value is number => value !== null)
  if (!values.length) return []
  const { binRule, binCount, binWidth } = spec.options
  const closed = spec.options.binClosed ?? 'right'
  const { edges, counts, width } = histogram(values, { rule: binRule, count: binCount, width: binWidth, closed })
  const edge = edgeFormatter(width, spec.axes.x.format ?? source.format)
  const last = counts.length - 1
  // Interval notation as Excel writes it: [0, 20], (20, 40] … or, left-closed, [0, 20), … [80, 100].
  const open = (i: number) => (closed === 'right' ? (i === 0 ? '[' : '(') : '[')
  const shut = (i: number) => (closed === 'right' ? ']' : i === last ? ']' : ')')
  return counts.map((count, i) => ({ label: `${open(i)}${edge(edges[i])}, ${edge(edges[i + 1])}${shut(i)}`, count, from: edges[i], to: edges[i + 1] }))
}

/**
 * Pareto items: with a text category column the values are summed per category;
 * with numbers only, the values are binned like a histogram and the bins ranked.
 */
export function paretoItems(spec: ChartSpec, table: ChartTable): ParetoItem[] {
  const source = visibleSeries(spec, table)[0]
  if (!source) return []
  if (table.categoryKind === 'text') return pareto(table.categories, source.values)
  const bins = histogramBins(spec, table)
  return pareto(bins.map((bin) => bin.label), bins.map((bin) => bin.count))
}

export function buildHistogram(spec: ChartSpec, table: ChartTable, env: Env = DEFAULT_ENV): ChartOption {
  const source = visibleSeries(spec, table)[0]
  if (!source) return emptyOption('A histogram needs one column of numbers.')
  const color = seriesColor(spec, source.index)
  const isPareto = spec.subtype === 'pareto'
  const byCategory = isPareto && table.categoryKind === 'text'
  const format = byCategory ? valueFormat(spec, source) : null

  let labels: string[]
  let values: number[]
  let cumulative: number[] = []
  if (isPareto) {
    const items = paretoItems(spec, table)
    labels = items.map((item) => item.label)
    values = items.map((item) => item.value)
    cumulative = items.map((item) => item.cumulative)
  } else {
    const bins = histogramBins(spec, table)
    labels = bins.map((bin) => bin.label)
    values = bins.map((bin) => bin.count)
  }
  if (!labels.length) return emptyOption('A histogram needs one column of numbers.')

  const valueName = byCategory ? seriesName(spec, source) : 'Count'
  const lineColor = paletteColor(spec.palette, 1)
  const { title, legend, box } = frame(spec, table, isPareto ? [valueName, 'Cumulative %'] : [], isPareto, env)
  const series: SeriesOption[] = [{
    type: 'bar',
    name: valueName,
    data: values,
    // Bins touch, parted only by a sliver of surface: the gaps between histogram bars mean nothing.
    barCategoryGap: byCategory ? '35%' : '6%',
    barMaxWidth: byCategory ? 24 : undefined,
    itemStyle: { color, borderRadius: [2, 2, 0, 0] },
    label: {
      show: spec.dataLabels,
      position: 'top',
      color: THEME.inkSecondary,
      fontSize: 11,
      formatter: (item: { value: number }) => formatValue(item.value, format),
    },
  }]
  const count = valueAxis({ axis: spec.axes.y, format: byCategory ? source.format : null, maxAbs: Math.max(0, ...values) })
  const yAxis: Dict[] = [{ ...count, minInterval: byCategory ? undefined : 1 }]
  if (isPareto) {
    series.push({
      type: 'line',
      name: 'Cumulative %',
      data: cumulative,
      yAxisIndex: 1,
      symbol: 'circle',
      symbolSize: 7,
      itemStyle: { color: lineColor, borderColor: THEME.surface, borderWidth: 1.5 },
      lineStyle: { color: lineColor, width: 2 },
    })
    // The cumulative share is a different unit, so it reads against its own 0–100% scale on the right.
    yAxis.push(valueAxis({ axis: { ...spec.axes.y2, gridlines: false }, format: null, maxAbs: 100, secondary: true, percent: true }))
  }

  return {
    ...baseOption(table),
    title,
    legend,
    grid: gridOf(box),
    tooltip: {
      ...tooltipBase('axis'),
      axisPointer: { type: 'shadow', shadowStyle: { color: THEME.wash } },
      formatter: (input: Array<{ dataIndex: number }> | { dataIndex: number }) => {
        const i = (Array.isArray(input) ? input[0] : input)?.dataIndex
        if (i === undefined) return ''
        return tooltipTitle(labels[i])
          + tooltipRow(color, valueName, formatValue(values[i], format))
          + (isPareto ? tooltipRow(lineColor, 'Cumulative', `${formatValue(cumulative[i], '0.0')}%`) : '')
      },
    },
    // Pareto bars are named categories, each needing its label; histogram bin ranges can be thinned.
    xAxis: categoryAxis({ labels, axis: spec.axes.x, room: isPareto ? axisRoom(env, box) - 40 : undefined }),
    yAxis: yAxis.length > 1 ? yAxis : yAxis[0],
    series,
  }
}
