/**
 * Column, bar, line, area and combo charts: everything drawn on one category
 * axis and one (or two) value axes. Categories that are dates are drawn on a
 * time scale by default, as Excel's date axis does, so irregular dates are
 * spaced by time; `axes.x.kind = 'text'` keeps them evenly spaced.
 */
import type { ChartTable, TableSeries } from '../data'
import { formatValue, serialToDate } from '../format'
import { type ChartSpec, dataTableShown, type SeriesKind } from '../model'
import {
  axisRoom, axisTicks, baseOption, categoryAxis, type ChartOption, DEFAULT_ENV, type Dict, emptyOption, type Env, frame, gridOf,
  isLarge, maxAbsOf, seriesColor, seriesName, seriesOverride, type SeriesOption, STYLE, THEME, tooltipBase, tooltipRow,
  tooltipTitle, valueAxis, valueFormat, visibleSeries,
} from './common'
import {
  dashArray, errorBarData, errorBarSeries, labelPosition, labelText, markerSymbol, pointData, seriesLabelSpec, trendLayer,
} from './extras'
import { layoutDataTable, textWidth } from './datatable'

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

/** Milliseconds for ECharts' time axis from an Excel serial date. */
export const serialToTime = (serial: number): number => serialToDate(serial).getTime()

/** Whether the category axis is drawn on a time scale (Excel's date axis). */
export function usesDateAxis(spec: ChartSpec, table: ChartTable): boolean {
  if (spec.type === 'bar' || !table.categoryValues || table.categoryKind !== 'date') return false
  if (spec.axes.x.kind === 'text') return false
  // A date axis needs every category to be a date.
  return table.categoryValues.every((v) => v !== null)
}

/**
 * ECharts' bar spacing for Excel's gap width and overlap. Excel sizes bars from
 * the category: with n bars of width b overlapping by o, a category is
 * b·(1 + (n−1)(1−o)) + gap·b wide.
 */
export function barSpacing(gapWidth: number, overlap: number, count: number): { barGap: string; barCategoryGap: string; barFraction: number; step: number } {
  const g = gapWidth / 100
  const o = overlap / 100
  const cluster = 1 + (Math.max(1, count) - 1) * (1 - o)
  const barFraction = 1 / (cluster + g)
  return { barGap: `${Math.round(-o * 100)}%`, barCategoryGap: `${Number(((g / (cluster + g)) * 100).toFixed(2))}%`, barFraction, step: barFraction * (1 - o) }
}

export function buildCartesian(spec: ChartSpec, table: ChartTable, env: Env = DEFAULT_ENV): ChartOption {
  const shown = visibleSeries(spec, table)
  if (!shown.length || table.rowCount === 0) return emptyOption('Select a range that contains numbers.')

  const { type, subtype } = spec
  const horizontal = type === 'bar'
  const percent = subtype === 'percent' && type !== 'combo' && type !== 'line'
  const stacked = type !== 'combo' && (subtype === 'stacked' || subtype === 'percent')
  const lineStacked = type === 'line' && subtype === 'stacked'
  const large = isLarge(table)
  // A data table puts one column under each category, which needs evenly spaced category slots.
  const tableOn = dataTableShown(spec)
  const dateAxis = !tableOn && usesDateAxis(spec, table)
  const data = percent ? toPercentages(shown, table.rowCount) : shown.map((series) => series.values)

  const kinds = shown.map((series, position): SeriesKind => {
    if (type === 'combo') return comboKind(spec, series, position, shown.length)
    return type === 'line' ? 'line' : type === 'area' ? 'area' : 'column'
  })
  const secondary = shown.map((series) => type === 'combo' && seriesOverride(spec, series.index).secondary === true)
  const useSecondary = secondary.some(Boolean)
  const formats = shown.map((series, i) => valueFormat(spec, series, secondary[i] ? spec.axes.y2 : spec.axes.y))
  const stackOf = (i: number): string | undefined => {
    if (stacked) return 'total'
    if (lineStacked && kinds[i] !== 'column') return 'total'
    return seriesOverride(spec, shown[i].index).stack
  }

  // Forecasts on a category axis need room: blank categories before and after the data.
  let padBefore = 0
  let padAfter = 0
  if (!dateAxis && !stacked) {
    for (const series of shown) {
      const trend = seriesOverride(spec, series.index).trendline
      if (!trend || trend.type === 'movingAverage') continue
      padBefore = Math.max(padBefore, Math.ceil(trend.backward))
      padAfter = Math.max(padAfter, Math.ceil(trend.forward))
    }
    padBefore = Math.min(padBefore, 100)
    padAfter = Math.min(padAfter, 100)
  }
  const pad = <T>(values: T[], blank: T): T[] => (padBefore || padAfter ? [...new Array<T>(padBefore).fill(blank), ...values, ...new Array<T>(padAfter).fill(blank)] : values)
  const times = dateAxis ? (table.categoryValues as number[]).map(serialToTime) : null

  // Clustered columns: Excel's gap width and overlap. Without settings of its own a chart keeps thin bars.
  const columnIndexes = shown.map((_, i) => i).filter((i) => kinds[i] === 'column')
  const columnStacks = new Set(columnIndexes.map((i) => stackOf(i) ?? `#${i}`))
  const spacing = barSpacing(spec.options.gapWidth, spec.options.overlap, columnStacks.size)
  const customSpacing = spec.options.gapWidth !== 150 || spec.options.overlap !== 0
  const hasErrorBars = shown.some((s) => seriesOverride(spec, s.index).errorBars?.y)

  const series: SeriesOption[] = shown.map((source, i) => {
    const override = seriesOverride(spec, source.index)
    const color = seriesColor(spec, source.index)
    const kind = kinds[i]
    const stack = stackOf(i)
    const label = seriesLabelSpec(spec, override)
    const labelFormat = percent ? '0"%"' : formats[i]
    const name = seriesName(spec, source)
    const values = pointData(data[i], override, color)
    const seriesData = times ? values.map((v, r) => [times[r], (v as { value?: unknown })?.value !== undefined ? (v as { value: unknown }).value : v]) : pad(values, null)
    const labelConfig = (mark: 'column' | 'bar' | 'point') => ({
      show: !!label && !(large && kind !== 'column'),
      color: stack && kind === 'column' && (!label?.position || label.position === 'auto' || label.position === 'center') ? '#ffffff' : THEME.inkSecondary,
      fontSize: 11,
      fontFamily: THEME.font,
      position: labelPosition(label?.position ?? 'auto', mark, !!stack && kind === 'column'),
      formatter: (params: { value: unknown; dataIndex: number }) => {
        if (!label) return ''
        const raw = Array.isArray(params.value) ? params.value[params.value.length - 1] : params.value
        const row = params.dataIndex - (times ? 0 : padBefore)
        return labelText(label, { value: typeof raw === 'number' ? raw : null, category: table.categories[row] ?? '', series: name }, labelFormat)
      },
    })
    const common: Dict = {
      name,
      data: seriesData,
      stack,
      emphasis: { focus: 'series' },
      yAxisIndex: !horizontal && secondary[i] ? 1 : undefined,
    }

    if (kind === 'column') {
      // Rounded data end, square at the baseline. Stacked segments stay square and are parted by a hairline of surface.
      const r = STYLE.barRadius
      const radius = stack ? 0 : horizontal ? [0, r, r, 0] : [r, r, 0, 0]
      return {
        ...common,
        type: 'bar',
        // Thin marks: a bar never fills its slot, the leftover is air. Explicit Excel spacing wins.
        barMaxWidth: customSpacing || hasErrorBars ? undefined : 24,
        barGap: customSpacing ? spacing.barGap : '12%',
        barCategoryGap: customSpacing ? spacing.barCategoryGap : undefined,
        // On a date axis a column is one day wide; across months that is a hairline, so keep it readable.
        barMinWidth: dateAxis ? 4 : undefined,
        itemStyle: { color, borderRadius: radius, borderColor: stack ? THEME.surface : undefined, borderWidth: stack ? 1 : 0 },
        large,
        label: labelConfig(horizontal ? 'bar' : 'column'),
      }
    }

    const markers = override.marker
      ? override.marker.symbol !== 'none'
      : (type === 'line' && subtype === 'markers') || STYLE.markers
    const smooth = override.smooth ?? (type === 'line' && subtype === 'smooth')
    const area = kind === 'area'
    const width = override.lineWidth ?? STYLE.lineWidth
    return {
      ...common,
      type: 'line',
      smooth: smooth ? 0.35 : false,
      step: type === 'line' && subtype === 'step' ? 'end' : undefined,
      symbol: markerSymbol(override.marker?.symbol),
      symbolSize: override.marker?.size ?? (markers ? 8 : 6),
      // A lone point has no line to show it, so it always gets its marker.
      showSymbol: !large && (markers || table.rowCount === 1),
      // Marks crossing a line keep a ring of surface around them.
      itemStyle: { color, borderColor: THEME.surface, borderWidth: markers ? 2 : 1 },
      lineStyle: { width, color, cap: 'round', join: 'round', type: dashArray(override.dash, width) },
      // Fills are a wash, darker only where stacked bands must read as areas of their own.
      areaStyle: area ? { color, opacity: stacked ? 0.55 : 0.14 } : undefined,
      connectNulls: false,
      sampling: large ? 'lttb' : undefined,
      label: labelConfig('point'),
    }
  })

  const primary = shown.filter((_, i) => !secondary[i])
  const primaryMax = stacked || lineStacked ? stackedMax(primary, table.rowCount) : maxAbsOf(primary)
  const fit = kinds.every((kind) => kind === 'line') && !lineStacked
  const legendNames = series.filter((_, i) => !seriesOverride(spec, shown[i].index).legendHidden).map((s) => s.name as string)

  // Trendlines and error bars, drawn on an invisible value axis laid over the category axis.
  const overlays: SeriesOption[] = []
  // With a data table points sit in the middle of their column (Excel's "between tick marks").
  const boundaryGap = tableOn || !(type === 'line' || type === 'area')
  const n = table.rowCount
  if (!stacked && !lineStacked) {
    shown.forEach((source, i) => {
      const override = seriesOverride(spec, source.index)
      const color = seriesColor(spec, source.index)
      const name = seriesName(spec, source)
      if (override.trendline) {
        // Excel fits category charts against 1, 2, 3…, date axes against the serial dates.
        const xs = dateAxis ? (table.categoryValues as number[]) : source.values.map((_, r) => r + 1)
        const points = source.values.flatMap((v, r) => (v === null ? [] : [[xs[r], v] as const]))
        const layer = trendLayer(points, override.trendline, color, name, dateAxis ? serialToTime : undefined)
        if (layer) {
          const trendSeries = layer.series as SeriesOption
          if (dateAxis) overlays.push({ ...trendSeries, yAxisIndex: secondary[i] ? 1 : undefined })
          else if (horizontal) overlays.push({ ...trendSeries, data: (trendSeries.data as unknown[]).map(swapPoint), xAxisIndex: 0, yAxisIndex: 1 })
          else overlays.push({ ...trendSeries, xAxisIndex: 1, yAxisIndex: secondary[i] ? 1 : undefined })
          if (!override.legendHidden) legendNames.push(layer.name)
        }
      }
      const bars = override.errorBars?.y
      if (bars) {
        const xs = dateAxis ? (times as number[]) : source.values.map((_, r) => r + padBefore)
        const values = data[i]
        const triples = errorBarData({ x: xs, y: values }, bars, 'y', env.refs ? (ref) => env.refs?.[ref] ?? null : undefined)
        let shift = 0
        if (kinds[i] === 'column' && !dateAxis) {
          const stackKeys = [...columnStacks]
          const k = stackKeys.indexOf(stackOf(i) ?? `#${i}`)
          // ECharts' own spacing when the chart keeps its default: 20% category gap, bars 12% apart.
          const n = stackKeys.length
          const defaultStep = (0.8 / (n + (n - 1) * 0.12)) * 1.12
          shift = (k - (n - 1) / 2) * (customSpacing ? spacing.step : defaultStep)
        }
        overlays.push(errorBarSeries(`${name} error bars`, triples, bars, 'y', {
          horizontal,
          color: THEME.ink,
          yAxisIndex: !horizontal && secondary[i] ? 1 : undefined,
          shift,
        }) as SeriesOption)
      }
    })
  }

  // The table's legend keys replace the legend, as Excel's "Data Table with Legend Keys" does.
  const framed = tableOn && spec.dataTable.showLegendKeys ? { ...spec, legend: { ...spec.legend, show: false } } : spec
  const { title, legend, box } = frame(framed, table, legendNames, shown.length > 1, env)
  const labels = pad(table.categories, '')
  let category: Dict
  if (dateAxis) {
    const pattern = spec.axes.x.format ?? table.categoryFormat
    const ticks = axisTicks(spec.axes.x)
    category = {
      type: 'time',
      // Columns on a date axis need half a day of room at each end.
      boundaryGap: boundaryGap ? ['2%', '2%'] : false,
      inverse: spec.axes.x.reverse || undefined,
      name: spec.axes.x.title || undefined,
      nameLocation: 'middle',
      nameGap: 30,
      nameTextStyle: { color: THEME.inkSecondary, fontSize: 12, fontFamily: THEME.font },
      axisLine: { lineStyle: { color: THEME.axis } },
      ...ticks,
      axisLabel: {
        color: THEME.inkSecondary,
        fontSize: 11,
        fontFamily: THEME.font,
        hideOverlap: true,
        rotate: spec.axes.x.labelRotation ?? 0,
        formatter: (ms: number) => formatValue(ms / 86_400_000 + 25569, pattern),
      },
      splitLine: { show: spec.axes.x.gridlines, lineStyle: { color: THEME.grid } },
      min: spec.axes.x.min !== null ? serialToTime(spec.axes.x.min) : undefined,
      max: spec.axes.x.max !== null ? serialToTime(spec.axes.x.max) : undefined,
    }
  } else {
    category = categoryAxis({
      labels,
      axis: spec.axes.x,
      vertical: horizontal,
      boundaryGap,
      // Names are slanted to keep every one; dates and numbers read fine thinned out.
      room: table.categoryKind === 'text' ? axisRoom(env, box) : undefined,
    })
  }
  const value = valueAxis({ axis: spec.axes.y, format: primary[0]?.format ?? shown[0].format, maxAbs: primaryMax, horizontal, percent, fit })
  const valueAxes: Dict[] = [value]
  if (useSecondary && !horizontal) {
    const onSecondary = shown.filter((_, i) => secondary[i])
    valueAxes.push(valueAxis({ axis: spec.axes.y2, format: onSecondary[0].format, maxAbs: maxAbsOf(onSecondary), secondary: true, fit }))
  }

  // The horizontal axis crossing at a set value: drawn as a line at that value (ECharts always crosses at zero).
  const crosses = spec.axes.y.crossesAt
  if (crosses !== null && series.length && !percent) {
    const first = series[0]
    first.markLine = {
      silent: true,
      symbol: 'none',
      label: { show: false },
      lineStyle: { color: THEME.axis, type: 'solid', width: 1 },
      data: [horizontal ? { xAxis: crosses } : { yAxis: crosses }],
    }
    ;(category.axisLine as Dict).onZero = false
  }

  // The overlay axis spans the same positions as the categories, in Excel's 1-based X units.
  const overlayAxis: Dict | null = !dateAxis && overlays.some((s) => s.type === 'line')
    ? {
      type: 'value',
      show: false,
      min: boundaryGap ? 0.5 - padBefore : 1 - padBefore,
      max: boundaryGap ? n + padAfter + 0.5 : n + padAfter,
      inverse: horizontal ? !spec.axes.x.reverse : spec.axes.x.reverse || undefined,
    }
    : null

  const xAxes: Dict[] = [horizontal ? value : category]
  const yAxes: Dict[] = horizontal ? [category] : valueAxes
  if (overlayAxis) {
    if (horizontal) yAxes.push(overlayAxis)
    else xAxes.push(overlayAxis)
  }

  let grid = gridOf(box)
  let graphic: Dict[] | undefined
  if (tableOn) {
    // Room for the value axis labels left (and right) of the plot, from the widest label it can draw.
    const labelRoom = (axis: Dict, maxAbs: number, hasNegative: boolean, titled: boolean): number => {
      const format = (axis.axisLabel as Dict).formatter as (value: number) => string
      const samples = [maxAbs * 1.25, maxAbs, hasNegative ? -maxAbs * 1.25 : 0]
      const widest = samples.reduce((max, v) => Math.max(max, textWidth(String(format(v)))), 0)
      return widest + 10 + (titled ? 20 : 0)
    }
    const hasNegative = (list: typeof shown) => list.some((s) => s.values.some((v) => v !== null && v < 0))
    const onSecondary = shown.filter((_, i) => secondary[i])
    let leftRoom: number
    let gap = 0
    if (horizontal) {
      // Bars keep their category labels on the left and value labels under the plot; the table goes below those.
      leftRoom = Math.min(132, labels.reduce((max, label) => Math.max(max, textWidth(label)), 0) + 12) + (spec.axes.x.title ? 20 : 0)
      gap = 24 + (spec.axes.y.title ? 18 : 0)
    } else {
      leftRoom = labelRoom(value, primaryMax, hasNegative(primary), !!value.name)
    }
    const rightRoom = valueAxes.length > 1 ? labelRoom(valueAxes[1], maxAbsOf(onSecondary), hasNegative(onSecondary), !!valueAxes[1].name) : 0
    const titleRoom = !horizontal && spec.axes.x.title ? 20 : 0
    const layout = layoutDataTable({
      settings: spec.dataTable,
      env,
      box,
      columns: labels,
      rows: shown.map((source, i) => ({
        name: seriesName(spec, source),
        color: seriesColor(spec, source.index),
        kind: kinds[i],
        values: pad(source.values, null),
        format: source.format,
      })),
      reverse: !horizontal && spec.axes.x.reverse,
      leftRoom,
      rightRoom,
      gap,
      titleRoom,
    })
    grid = layout.grid
    graphic = layout.graphic
    if (!horizontal) {
      // The header row of the table replaces the category labels; the axis title moves under the table.
      category.axisLabel = { ...(category.axisLabel as Dict), show: false }
      category.nameGap = layout.height + 12
    }
  }

  return {
    ...baseOption(table),
    title,
    legend,
    grid,
    ...(graphic ? { graphic } : {}),
    tooltip: {
      ...tooltipBase('axis'),
      axisPointer: kinds.includes('column')
        ? { type: 'shadow', shadowStyle: { color: THEME.wash } }
        : { type: 'line', lineStyle: { color: THEME.axis, type: 'solid' } },
      formatter: (input: TooltipParam | TooltipParam[]) => {
        const items = (Array.isArray(input) ? input : [input]).filter((item) => item.seriesIndex < shown.length)
        if (!items.length) return ''
        const offset = times ? 0 : padBefore
        const rows = items.flatMap((item) => {
          const raw = shown[item.seriesIndex]?.values[item.dataIndex - offset]
          if (raw === null || raw === undefined) return []
          const text = formatValue(raw, formats[item.seriesIndex])
          const share = percent ? data[item.seriesIndex][item.dataIndex - offset] : null
          return [tooltipRow(item.color, item.seriesName, share === null ? text : `${formatValue(share, '0.0')}% (${text})`)]
        })
        return tooltipTitle(table.categories[items[0].dataIndex - offset] ?? '') + rows.join('')
      },
    },
    xAxis: xAxes.length > 1 ? xAxes : xAxes[0],
    yAxis: yAxes.length > 1 ? yAxes : yAxes[0],
    series: [...series, ...overlays],
  }
}

function swapPoint(point: unknown): unknown {
  if (Array.isArray(point)) return [point[1], point[0]]
  const item = point as { value: number[] }
  return { ...item, value: [item.value[1], item.value[0]] }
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
