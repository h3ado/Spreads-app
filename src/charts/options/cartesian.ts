/**
 * Column, bar, line, area and combo charts: everything drawn on one category
 * axis and one (or, for combo, two) value axes.
 */
import type { ChartTable, TableSeries } from '../data'
import { formatValue } from '../format'
import type { ChartSpec, SeriesKind } from '../model'
import {
  axisRoom, baseOption, categoryAxis, type ChartOption, dataLabel, DEFAULT_ENV, type Dict, emptyOption, type Env, frame, gridOf,
  isLarge, maxAbsOf, seriesColor, seriesName, seriesOverride, type SeriesOption, THEME, tooltipBase, tooltipRow,
  tooltipTitle, valueAxis, valueFormat, visibleSeries,
} from './common'

interface TooltipParam {
  seriesIndex: number
  seriesName: string
  dataIndex: number
  name: string
  color: string
  value: unknown
}

/** How one series of a combo chart is drawn: the last series becomes a line, the rest columns, unless set. */
export function comboKind(spec: ChartSpec, series: TableSeries, position: number, count: number): SeriesKind {
  return seriesOverride(spec, series.index).kind ?? (count > 1 && position === count - 1 ? 'line' : 'column')
}

/** Each value as a share (0–100) of the absolute total of its category across the given series. */
export function toPercentages(series: ReadonlyArray<{ values: ReadonlyArray<number | null> }>, rowCount: number): Array<Array<number | null>> {
  const totals = new Array<number>(rowCount).fill(0)
  for (const { values } of series) {
    for (let r = 0; r < rowCount; r++) totals[r] += Math.abs(values[r] ?? 0)
  }
  return series.map(({ values }) => Array.from({ length: rowCount }, (_, r) => {
    const value = values[r]
    return value === null || value === undefined || totals[r] === 0 ? null : (value / totals[r]) * 100
  }))
}

export function buildCartesian(spec: ChartSpec, table: ChartTable, env: Env = DEFAULT_ENV): ChartOption {
  const shown = visibleSeries(spec, table)
  if (!shown.length || table.rowCount === 0) return emptyOption('Select a range that contains numbers.')

  const { type, subtype } = spec
  const horizontal = type === 'bar'
  const percent = subtype === 'percent' && type !== 'combo' && type !== 'line'
  const stacked = type !== 'combo' && (subtype === 'stacked' || subtype === 'percent')
  const large = isLarge(table)
  const data = percent ? toPercentages(shown, table.rowCount) : shown.map((series) => series.values)

  const kinds = shown.map((series, position): SeriesKind => {
    if (type === 'combo') return comboKind(spec, series, position, shown.length)
    return type === 'line' ? 'line' : type === 'area' ? 'area' : 'column'
  })
  const secondary = shown.map((series) => type === 'combo' && seriesOverride(spec, series.index).secondary === true)
  const useSecondary = secondary.some(Boolean)
  const formats = shown.map((series, i) => valueFormat(spec, series, secondary[i] ? spec.axes.y2 : spec.axes.y))

  const series: SeriesOption[] = shown.map((source, i) => {
    const override = seriesOverride(spec, source.index)
    const color = seriesColor(spec, source.index)
    const kind = kinds[i]
    const stack = stacked ? 'total' : type === 'combo' ? override.stack : undefined
    const labels = spec.dataLabels || override.labels === true
    const labelFormat = percent ? '0"%"' : formats[i]
    const common: Dict = {
      name: seriesName(spec, source),
      data: data[i],
      stack,
      emphasis: { focus: 'series' },
      yAxisIndex: !horizontal && secondary[i] ? 1 : undefined,
    }

    if (kind === 'column') {
      // Rounded data end, square at the baseline. Stacked segments stay square and are parted by a hairline of surface.
      const radius = stack ? 0 : horizontal ? [0, 2, 2, 0] : [2, 2, 0, 0]
      return {
        ...common,
        type: 'bar',
        // Thin marks: a bar never fills its slot, the leftover is air.
        barMaxWidth: 24,
        barGap: '12%',
        itemStyle: { color, borderRadius: radius, borderColor: stack ? THEME.surface : undefined, borderWidth: stack ? 1 : 0 },
        large,
        label: dataLabel(labels, labelFormat, { position: stack ? 'inside' : horizontal ? 'right' : 'top', color: stack ? '#ffffff' : THEME.inkSecondary }),
      }
    }

    const markers = type === 'line' && subtype === 'markers'
    const smooth = override.smooth ?? (type === 'line' && subtype === 'smooth')
    const area = kind === 'area'
    return {
      ...common,
      type: 'line',
      smooth: smooth ? 0.35 : false,
      step: type === 'line' && subtype === 'step' ? 'end' : undefined,
      stack: type === 'line' && subtype === 'stacked' ? 'total' : stack,
      symbol: 'circle',
      symbolSize: markers ? 8 : 6,
      // A lone point has no line to show it, so it always gets its marker.
      showSymbol: !large && (markers || table.rowCount === 1),
      // Marks crossing a line keep a ring of surface around them.
      itemStyle: { color, borderColor: THEME.surface, borderWidth: markers ? 2 : 1 },
      lineStyle: { width: 2, color, cap: 'round', join: 'round' },
      // Fills are a wash, darker only where stacked bands must read as areas of their own.
      areaStyle: area ? { color, opacity: stacked ? 0.55 : 0.14 } : undefined,
      connectNulls: false,
      sampling: large ? 'lttb' : undefined,
      label: dataLabel(labels && !large, labelFormat, { position: 'top' }),
    }
  })

  const lineStacked = type === 'line' && subtype === 'stacked'
  const primary = shown.filter((_, i) => !secondary[i])
  const primaryMax = stacked || lineStacked ? stackedMax(primary, table.rowCount) : maxAbsOf(primary)
  const fit = kinds.every((kind) => kind === 'line') && !lineStacked
  const names = series.map((s) => s.name as string)
  const { title, legend, box } = frame(spec, table, names, shown.length > 1, env)
  const category = categoryAxis({
    labels: table.categories,
    axis: spec.axes.x,
    vertical: horizontal,
    boundaryGap: !(type === 'line' || type === 'area'),
    // Names are slanted to keep every one; dates and numbers read fine thinned out.
    room: table.categoryKind === 'text' ? axisRoom(env, box) : undefined,
  })
  const value = valueAxis({ axis: spec.axes.y, format: primary[0]?.format ?? shown[0].format, maxAbs: primaryMax, horizontal, percent, fit })
  const valueAxes: Dict[] = [value]
  if (useSecondary && !horizontal) {
    const onSecondary = shown.filter((_, i) => secondary[i])
    valueAxes.push(valueAxis({ axis: spec.axes.y2, format: onSecondary[0].format, maxAbs: maxAbsOf(onSecondary), secondary: true, fit }))
  }


  return {
    ...baseOption(table),
    title,
    legend,
    grid: gridOf(box),
    tooltip: {
      ...tooltipBase('axis'),
      axisPointer: kinds.includes('column')
        ? { type: 'shadow', shadowStyle: { color: 'rgba(11,11,11,0.04)' } }
        : { type: 'line', lineStyle: { color: THEME.axis, type: 'solid' } },
      formatter: (input: TooltipParam | TooltipParam[]) => {
        const items = Array.isArray(input) ? input : [input]
        if (!items.length) return ''
        const rows = items.flatMap((item) => {
          const raw = shown[item.seriesIndex]?.values[item.dataIndex]
          if (raw === null || raw === undefined) return []
          const text = formatValue(raw, formats[item.seriesIndex])
          const share = percent ? data[item.seriesIndex][item.dataIndex] : null
          return [tooltipRow(item.color, item.seriesName, share === null ? text : `${formatValue(share, '0.0')}% (${text})`)]
        })
        return tooltipTitle(table.categories[items[0].dataIndex] ?? '') + rows.join('')
      },
    },
    xAxis: horizontal ? value : category,
    yAxis: horizontal ? category : valueAxes.length > 1 ? valueAxes : value,
    series,
  }
}

/** Largest stacked total, so compact axis labels kick in when the stack reaches five digits. */
function stackedMax(series: ReadonlyArray<TableSeries>, rowCount: number): number {
  let max = 0
  for (let r = 0; r < rowCount; r++) {
    let positive = 0
    let negative = 0
    for (const { values } of series) {
      const value = values[r] ?? 0
      if (value >= 0) positive += value
      else negative -= value
    }
    max = Math.max(max, positive, negative)
  }
  return max
}
