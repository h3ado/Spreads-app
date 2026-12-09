/**
 * Excel's chart data table: the plotted numbers in a grid under the plot, one
 * column per category and one row per series. ECharts has no such component, so
 * the table is drawn with `graphic` elements in the chart's own instance; it
 * scales, exports and prints with the chart.
 *
 * The plot is laid out in exact pixels while a table is shown (the grid's
 * outer-bounds fitting would move the plot after the columns were placed), so
 * each table column sits exactly under its category slot, and the series-name
 * column fills the room left of the plot, as in Excel.
 */
import { formatValue } from '../format'
import type { DataTableSpec, SeriesKind } from '../model'
import { type Dict, type Env, type Frame, THEME } from './common'

export const ROW_HEIGHT = 20
const FONT_SIZE = 11
const CHAR_WIDTH = 6.2
const KEY_ROOM = 16
const PAD = 6
/** Text width is estimated; wide letters (Q, W, M) would otherwise lose a short name to an ellipsis. */
const NAME_SLACK = 10
/** Narrower than this a value cannot show even one character and its text is skipped. */
const MIN_TEXT_COLUMN = 10

export interface DataTableRow {
  name: string
  color: string
  kind: SeriesKind
  /** One value per column, aligned with `columns`. */
  values: ReadonlyArray<number | null>
  format: string | null
}

export interface DataTableInput {
  settings: DataTableSpec
  env: Env
  /** Room the chart's frame (title, legend) leaves, in pixels from each edge. */
  box: Frame['box']
  /** Header texts, one per category slot, in data order. */
  columns: ReadonlyArray<string>
  rows: ReadonlyArray<DataTableRow>
  /** Columns run right to left (categories in reverse order). */
  reverse?: boolean
  /** Width the axis left of the plot needs for its labels and title. */
  leftRoom: number
  /** Width an axis right of the plot needs (secondary axis), 0 when none. */
  rightRoom?: number
  /** Height between the plot and the table (value-axis labels of bar charts). */
  gap?: number
  /** Height under the table for the category axis title. */
  titleRoom?: number
}

export interface DataTableLayout {
  /** Exact plot rectangle, in pixels from each edge. */
  grid: Dict
  graphic: Dict[]
  /** Table height in pixels. */
  height: number
  /** Distance from the bottom of the plot to the top of the table. */
  gap: number
}

/** Rough width of text at 11px. */
export const textWidth = (text: string): number => text.length * CHAR_WIDTH

/** Rendered text of a value in the table: its series' number format, blank for gaps. */
export function tableValue(value: number | null, format: string | null): string {
  return value === null ? '' : formatValue(value, format)
}

export function layoutDataTable(input: DataTableInput): DataTableLayout {
  const { settings, env, box, columns, rows, reverse = false, rightRoom = 0, gap = 0, titleRoom = 0 } = input
  const keys = settings.showLegendKeys
  const height = ROW_HEIGHT * (rows.length + 1)
  const longestName = rows.reduce((max, row) => Math.max(max, textWidth(row.name)), 0)
  // The name column is the room left of the plot: as wide as the axis needs, wider for the names, never most of the chart.
  const nameColumn = Math.max(input.leftRoom, Math.min(longestName + NAME_SLACK + PAD * 2 + (keys ? KEY_ROOM : 0), Math.max(60, env.width * 0.3)))
  const plotLeft = box.left + nameColumn
  const plotRight = env.width - box.right - rightRoom
  const tableBottom = env.height - box.bottom - titleRoom
  const tableTop = tableBottom - height
  const plotBottom = tableTop - gap
  const grid: Dict = {
    left: plotLeft,
    right: env.width - plotRight,
    top: box.top + 6,
    bottom: env.height - plotBottom,
    outerBoundsMode: 'none',
    containLabel: false,
  }

  const graphic: Dict[] = []
  const width = Math.max(0, plotRight - plotLeft)
  const n = Math.max(1, columns.length)
  const step = width / n
  const left = box.left
  const crisp = (v: number) => Math.round(v) + 0.5
  const textStyle = (text: string, x: number, y: number, room: number, align: 'center' | 'left', ink: string): Dict => ({
    type: 'text',
    silent: true,
    x,
    y,
    style: {
      text,
      fill: ink,
      font: `${FONT_SIZE}px ${THEME.font}`,
      align,
      verticalAlign: 'middle',
      width: Math.max(1, room),
      overflow: 'truncate',
      ellipsis: '…',
    },
  })
  const line = (x1: number, y1: number, x2: number, y2: number): Dict => ({
    type: 'line',
    silent: true,
    shape: { x1, y1, x2, y2 },
    style: { stroke: THEME.axis, lineWidth: 1 },
  })
  const centre = (column: number) => plotLeft + ((reverse ? n - 1 - column : column) + 0.5) * step

  // Header row: the categories, standing in for the category axis labels.
  if (step >= MIN_TEXT_COLUMN) {
    columns.forEach((text, c) => {
      if (text) graphic.push(textStyle(text, centre(c), tableTop + ROW_HEIGHT / 2, step - PAD, 'center', THEME.inkSecondary))
    })
  }

  rows.forEach((row, r) => {
    const mid = tableTop + ROW_HEIGHT * (r + 1.5)
    let x = left + PAD
    if (keys) {
      const keyX = Math.round(x)
      if (row.kind === 'line') {
        graphic.push({ type: 'line', silent: true, shape: { x1: keyX, y1: Math.round(mid) + 0.5, x2: keyX + 10, y2: Math.round(mid) + 0.5 }, style: { stroke: row.color, lineWidth: 2 } })
      } else {
        graphic.push({ type: 'rect', silent: true, shape: { x: keyX, y: Math.round(mid) - 4, width: 8, height: 8, r: 2 }, style: { fill: row.color } })
      }
      x += KEY_ROOM
    }
    graphic.push(textStyle(row.name, x, mid, nameColumn - (x - left) - PAD, 'left', THEME.ink))
    if (step < MIN_TEXT_COLUMN) return
    for (let c = 0; c < columns.length; c++) {
      const text = tableValue(row.values[c] ?? null, row.format)
      if (text) graphic.push(textStyle(text, centre(c), mid, step - PAD, 'center', THEME.inkSecondary))
    }
  })

  if (settings.horizontalBorders) {
    for (let r = 1; r <= rows.length; r++) {
      const y = crisp(tableTop + ROW_HEIGHT * r)
      graphic.push(line(left, y, plotRight, y))
    }
    // Top edge of the categories, which is the category axis line on column charts.
    graphic.push(line(plotLeft, crisp(tableTop), plotRight, crisp(tableTop)))
  }
  if (settings.verticalBorders) {
    for (let c = 0; c < n; c++) {
      const x = crisp(plotLeft + c * step)
      graphic.push(line(x, tableTop, x, tableBottom))
    }
  }
  if (settings.outline) {
    const top = crisp(tableTop)
    const bottom = crisp(tableBottom) - 1
    const headerBottom = crisp(tableTop + ROW_HEIGHT)
    const l = crisp(left)
    const pl = crisp(plotLeft)
    const r = crisp(plotRight) - 1
    // The empty cell above the series names is left open, as in Excel.
    graphic.push({
      type: 'polygon',
      silent: true,
      shape: { points: [[pl, top], [r, top], [r, bottom], [l, bottom], [l, headerBottom], [pl, headerBottom]] },
      style: { fill: 'none', stroke: THEME.axis, lineWidth: 1 },
    })
  }

  return { grid, graphic, height, gap }
}
