/** Heatmap: a matrix of numbers shown as a grid of colour. */
import type { ChartTable } from '../data'
import { formatCompact, formatValue } from '../format'
import type { ChartSpec } from '../model'
import {
  baseOption, type ChartOption, DEFAULT_ENV, type Dict, emptyOption, type Env, frame, gridOf, inkOn, seriesName,
  SEQUENTIAL, THEME, tooltipBase, tooltipRow, tooltipTitle, valueFormat, visibleSeries,
} from './common'

/** Two poles and a neutral middle, for data that runs either side of zero. */
export const DIVERGING = ['#ec4647', '#f4a3a3', '#efefef', '#84b9f3', '#257de0']

export interface HeatmapCells {
  columns: string[]
  rows: string[]
  /** `[column, row, value]` for every cell that has a number. */
  cells: Array<[number, number, number]>
  min: number
  max: number
}

export function heatmapCells(spec: ChartSpec, table: ChartTable): HeatmapCells {
  const shown = visibleSeries(spec, table)
  const cells: Array<[number, number, number]> = []
  let min = Infinity
  let max = -Infinity
  shown.forEach((series, x) => {
    series.values.forEach((value, y) => {
      if (value === null) return
      cells.push([x, y, value])
      if (value < min) min = value
      if (value > max) max = value
    })
  })
  return { columns: shown.map((series) => seriesName(spec, series)), rows: table.categories, cells, min, max }
}

export function buildHeatmap(spec: ChartSpec, table: ChartTable, env: Env = DEFAULT_ENV): ChartOption {
  const data = heatmapCells(spec, table)
  if (!data.cells.length) return emptyOption('A heatmap needs a block of numbers.')
  const shown = visibleSeries(spec, table)
  const format = valueFormat(spec, shown[0])
  const diverging = data.min < 0 && data.max > 0
  // A diverging scale is symmetric so the neutral colour sits exactly on zero.
  const bound = Math.max(Math.abs(data.min), Math.abs(data.max))
  const min = diverging ? -bound : data.min
  const max = diverging ? bound : data.max === data.min ? data.min + 1 : data.max
  const colors = diverging ? DIVERGING : [SEQUENTIAL[0], SEQUENTIAL[4], SEQUENTIAL[7], SEQUENTIAL[11]]
  const showScale = spec.legend.show !== false
  const { title, box } = frame(spec, table, [], false, env)
  if (showScale) box.bottom = 44

  const axisStyle: Dict = {
    type: 'category',
    axisLine: { show: false },
    axisTick: { show: false },
    splitLine: { show: false },
    axisLabel: { color: THEME.inkSecondary, fontSize: 11, fontFamily: THEME.font, hideOverlap: true, overflow: 'truncate', width: 110 },
    nameLocation: 'middle',
    nameTextStyle: { color: THEME.inkSecondary, fontSize: 12, fontFamily: THEME.font },
  }
  const scaleText = (value: number) => (format ? formatValue(value, format) : formatCompact(value))

  return {
    ...baseOption(table),
    title,
    grid: gridOf(box),
    tooltip: {
      ...tooltipBase('item'),
      formatter: (item: { value: [number, number, number]; color: string }) =>
        tooltipTitle(data.rows[item.value[1]] ?? '') + tooltipRow(item.color, data.columns[item.value[0]] ?? '', formatValue(item.value[2], format)),
    },
    xAxis: { ...axisStyle, data: data.columns, position: 'top', name: spec.axes.x.title || undefined, nameGap: 26 },
    // Rows run top to bottom, the way they do in the sheet.
    yAxis: { ...axisStyle, data: data.rows, inverse: true, name: spec.axes.y.title || undefined, nameGap: 12 },
    visualMap: {
      type: 'continuous',
      show: showScale,
      min,
      max,
      dimension: 2,
      calculable: false,
      orient: 'horizontal',
      left: 'center',
      bottom: 6,
      itemWidth: 10,
      itemHeight: Math.max(80, Math.min(180, Math.round(env.width * 0.35))),
      text: [scaleText(max), scaleText(min)],
      textStyle: { color: THEME.inkSecondary, fontSize: 11, fontFamily: THEME.font },
      inRange: { color: colors },
    },
    series: [{
      type: 'heatmap',
      name: 'Values',
      // With labels on, each cell's text takes black or white by its own colour, so it reads at both ends of the scale.
      data: spec.dataLabels
        ? data.cells.map((cell) => ({ value: cell, label: { color: inkOn(nearestStop(cell[2], min, max, colors)) } }))
        : data.cells,
      // Cells are parted by a gap of surface rather than outlined.
      itemStyle: { borderColor: THEME.surface, borderWidth: 1 },
      emphasis: { itemStyle: { borderColor: THEME.ink, borderWidth: 1 } },
      progressive: 4000,
      label: {
        show: spec.dataLabels,
        fontSize: 11,
        fontFamily: THEME.font,
        formatter: (item: { value: [number, number, number] }) => formatValue(item.value[2], format),
      },
      labelLayout: { hideOverlap: true },
    }],
  }
}

/** The colour stop closest to where a value falls on the scale. */
function nearestStop(value: number, min: number, max: number, colors: string[]): string {
  const position = max === min ? 0 : Math.min(1, Math.max(0, (value - min) / (max - min)))
  return colors[Math.round(position * (colors.length - 1))]
}
