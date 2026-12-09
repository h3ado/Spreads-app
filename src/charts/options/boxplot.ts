/** Box and whisker chart: quartiles, whiskers and outliers of each group of numbers. */
import type { ChartTable } from '../data'
import { formatValue } from '../format'
import type { ChartSpec } from '../model'
import { boxStats, type BoxStats } from '../stats'
import {
  axisRoom, baseOption, categoryAxis, type ChartOption, DEFAULT_ENV, emptyOption, type Env, frame, gridOf, mix, seriesColor,
  seriesName, type SeriesOption, THEME, tooltipBase, tooltipRow, tooltipTitle, valueAxis, valueFormat, visibleSeries,
} from './common'

export interface BoxGroup {
  /** Legend entry. */
  name: string
  color: string
  format: string | null
  /** One entry per axis label; `null` where the group has no numbers. */
  boxes: Array<BoxStats | null>
}

export interface BoxData {
  labels: string[]
  groups: BoxGroup[]
  /** True when the boxes are split by a category column rather than one box per series. */
  grouped: boolean
}

/**
 * With a text category column that repeats its labels, rows are grouped by
 * label and each series gets one box per label. Otherwise every series is one
 * box, side by side.
 */
export function boxData(spec: ChartSpec, table: ChartTable): BoxData {
  const shown = visibleSeries(spec, table)
  const { quartiles, outliers } = spec.options
  const unique = [...new Set(table.categories)]
  const grouped = table.categoryKind === 'text' && unique.length < table.rowCount

  if (grouped) {
    const rowsOf = new Map<string, number[]>(unique.map((label) => [label, []]))
    table.categories.forEach((label, r) => rowsOf.get(label)?.push(r))
    return {
      labels: unique,
      grouped,
      groups: shown.map((series) => ({
        name: seriesName(spec, series),
        color: seriesColor(spec, series.index),
        format: valueFormat(spec, series),
        boxes: unique.map((label) => boxStats(
          (rowsOf.get(label) ?? []).map((r) => series.values[r]).filter((v): v is number => v !== null),
          quartiles,
          outliers,
        )),
      })),
    }
  }
  return {
    labels: shown.map((series) => seriesName(spec, series)),
    grouped,
    groups: shown.map((series, i) => ({
      name: seriesName(spec, series),
      color: seriesColor(spec, series.index),
      format: valueFormat(spec, series),
      boxes: shown.map((_, j) => (i === j ? boxStats(series.values.filter((v): v is number => v !== null), quartiles, outliers) : null)),
    })),
  }
}

export function buildBoxplot(spec: ChartSpec, table: ChartTable, env: Env = DEFAULT_ENV): ChartOption {
  const data = boxData(spec, table)
  if (!data.groups.some((group) => group.boxes.some(Boolean))) return emptyOption('A box plot needs at least one column of numbers.')

  const series: SeriesOption[] = []
  let maxAbs = 0
  // When every series is its own box, one boxplot series holds them all so the boxes are centred on their labels.
  const sets = data.grouped ? data.groups : [null]
  sets.forEach((group) => {
    const boxes = group ? group.boxes : data.groups.map((g, i) => g.boxes[i])
    const colorAt = (i: number) => (group ? group.color : data.groups[i].color)
    series.push({
      type: 'boxplot',
      name: group ? group.name : 'Distribution',
      boxWidth: [8, data.grouped ? 22 : 34],
      data: boxes.map((box, i) => (box
        ? {
            value: [box.low, box.q1, box.median, box.q3, box.high],
            // A pale fill of the series hue with the outline carrying the colour.
            itemStyle: { color: mix(colorAt(i), 255, 0.78), borderColor: colorAt(i), borderWidth: 1.5 },
          }
        : { value: ['-', '-', '-', '-', '-'] })),
      emphasis: { itemStyle: { borderWidth: 2 } },
    })
    const points: Array<{ value: [number, number]; itemStyle: { color: string } }> = []
    boxes.forEach((box, i) => {
      if (!box) return
      maxAbs = Math.max(maxAbs, Math.abs(box.low), Math.abs(box.high), ...box.outliers.map(Math.abs))
      for (const value of box.outliers) points.push({ value: [i, value], itemStyle: { color: colorAt(i) } })
    })
    // Excel marks the mean with an x inside the box. Grouped boxes sit off-centre, where a marker could not follow them.
    if (spec.options.meanMarker !== false && !data.grouped) {
      series.push({
        type: 'scatter',
        name: 'Mean',
        data: boxes.flatMap((b, i) => (b ? [{ value: [i, b.mean], itemStyle: { color: colorAt(i) } }] : [])),
        symbol: 'path://M1,0L5,4L9,0L10,1L6,5L10,9L9,10L5,6L1,10L0,9L4,5L0,1Z',
        symbolSize: 8,
        silent: true,
        tooltip: { show: false },
        z: 5,
      })
    }
    if (points.length) {
      series.push({
        type: 'scatter',
        name: group ? group.name : 'Outliers',
        data: points,
        symbolSize: 7,
        itemStyle: { borderColor: THEME.surface, borderWidth: 1 },
      })
    }
  })

  const legendNames = data.grouped ? data.groups.map((group) => group.name) : []
  const { title, legend, box } = frame(spec, table, legendNames, data.grouped && data.groups.length > 1, env)
  const statsAt = (seriesIndex: number, dataIndex: number): { stats: BoxStats | null; group: BoxGroup } => {
    const name = series[seriesIndex]?.name
    const group = data.grouped ? data.groups.find((g) => g.name === name) ?? data.groups[0] : data.groups[dataIndex]
    return { stats: group?.boxes[dataIndex] ?? null, group }
  }

  return {
    ...baseOption(table),
    title,
    legend,
    grid: gridOf(box),
    tooltip: {
      ...tooltipBase('item'),
      formatter: (item: { seriesIndex: number; seriesType: string; dataIndex: number; value: number[] }) => {
        if (item.seriesType === 'scatter') {
          const index = item.value[0]
          const group = data.grouped ? data.groups.find((g) => g.name === series[item.seriesIndex].name) : data.groups[index]
          return tooltipTitle(data.labels[index] ?? '') + tooltipRow(group?.color ?? null, 'Outlier', formatValue(item.value[1], group?.format ?? null))
        }
        const { stats, group } = statsAt(item.seriesIndex, item.dataIndex)
        if (!stats) return ''
        const text = (value: number) => formatValue(value, group.format)
        const head = data.grouped ? `${data.labels[item.dataIndex]} · ${group.name}` : data.labels[item.dataIndex]
        return tooltipTitle(head)
          + tooltipRow(group.color, 'Upper whisker', text(stats.high))
          + tooltipRow(null, 'Third quartile', text(stats.q3))
          + tooltipRow(null, 'Median', text(stats.median))
          + tooltipRow(null, 'First quartile', text(stats.q1))
          + tooltipRow(null, 'Lower whisker', text(stats.low))
          + tooltipRow(null, 'Mean', text(stats.mean))
          + tooltipRow(null, 'Values', String(stats.n))
      },
    },
    xAxis: categoryAxis({ labels: data.labels, axis: spec.axes.x, room: axisRoom(env, box) }),
    yAxis: valueAxis({ axis: spec.axes.y, format: data.groups[0]?.format ?? null, maxAbs, fit: true }),
    series,
  }
}
