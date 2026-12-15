/**
 * The header block a timeline writes at its anchor, and the defined names over it.
 *
 *          anchor col     first period …
 *   row 0  Period #       1        2        …
 *   row 1  Start          2024-07-01 …
 *   row 2  End            2024-09-30 …
 *   row 3  Days           92       …
 *   row 4  Fiscal year    FY2025   …   (the number 2025, format "FY"0)
 *   row 5  Fiscal quarter Q1       …   (the number 1, format "Q"0)
 *   row 6  A/F            A        F …
 *
 * Plain values with number formats (no formulas), so Excel shows the block as it is. Names
 * `TL_<name>_Index`, `_Start`, `_End`, `_Days`, `_FY`, `_FQ` and `_AF` cover one header row
 * each over the period columns (workbook scope, absolute references), so
 * `=INDEX(TL_Main_Days, COLUMN()-COLUMN(TL_Main_Days)+1)` works anywhere.
 *
 * Pure (cell data as plain objects); src/finance/timeline/service.ts writes it.
 */
import type { ICellData, IStyleData } from '@univerjs/presets'
import { quoteSheet } from '../../refs/mover'
import { columnLabel } from '../../audit/formula/parse'
import { cellStyle, FMT } from '../templates/builder'
import { firstColumn, lastColumn, type Timeline, TIMELINE_HEADER_HEIGHT } from './model'
import { computePeriods, serialOf } from './periods'

export const HEADER_ROWS = [
  { key: 'Index', label: 'Period #' },
  { key: 'Start', label: 'Start' },
  { key: 'End', label: 'End' },
  { key: 'Days', label: 'Days' },
  { key: 'FY', label: 'Fiscal year' },
  { key: 'FQ', label: 'Fiscal quarter' },
  { key: 'AF', label: 'A/F' },
] as const

export type HeaderKey = typeof HEADER_ROWS[number]['key']
export const HEADER_HEIGHT: typeof TIMELINE_HEADER_HEIGHT = HEADER_ROWS.length

export const FY_FORMAT = '"FY"0'
export const FQ_FORMAT = '"Q"0'
export const DATE_FORMAT = FMT.date

/** Actual periods are shaded so the cut-off is visible at a glance. */
const ACTUAL_FILL = '#EDEDED'

const style = (format?: string, bold = false, actual = false): IStyleData => {
  const s: IStyleData = { ...cellStyle('label', format, bold), ht: 3 }
  if (actual) s.bg = { rgb: ACTUAL_FILL }
  return s
}

const NUMBER = 2
const TEXT = 1

/** Cells of the header block, keyed by sheet row and column (row labels included). */
export function headerCells(timeline: Timeline): Record<number, Record<number, ICellData>> {
  const periods = computePeriods(timeline)
  const out: Record<number, Record<number, ICellData>> = {}
  const top = timeline.anchor.row
  HEADER_ROWS.forEach((row, r) => {
    const line: Record<number, ICellData> = { [timeline.anchor.column]: { v: row.label, t: TEXT, s: { ...cellStyle('header'), ...(r === 0 ? { bl: 1 } : {}) } } }
    periods.forEach((p, i) => {
      const column = firstColumn(timeline) + i * timeline.columnsPerPeriod
      let cell: ICellData
      switch (row.key) {
        case 'Index': cell = { v: p.index, t: NUMBER, s: style('0', true, p.actual) }; break
        case 'Start': cell = { v: serialOf(p.start), t: NUMBER, s: style(DATE_FORMAT, false, p.actual) }; break
        case 'End': cell = { v: serialOf(p.end), t: NUMBER, s: style(DATE_FORMAT, false, p.actual) }; break
        case 'Days': cell = { v: p.days, t: NUMBER, s: style('0', false, p.actual) }; break
        case 'FY': cell = { v: p.fiscalYear, t: NUMBER, s: style(FY_FORMAT, false, p.actual) }; break
        case 'FQ': cell = { v: p.fiscalQuarter, t: NUMBER, s: style(FQ_FORMAT, false, p.actual) }; break
        case 'AF': cell = { v: p.actual ? 'A' : 'F', t: TEXT, s: style(undefined, true, p.actual) }; break
      }
      line[column] = cell
    })
    out[top + r] = line
  })
  return out
}

/** `TL_<name>_<key>` */
export const headerName = (timelineName: string, key: HeaderKey): string => `TL_${timelineName}_${key}`

/** The defined names over the header rows: name → absolute reference text (no `=`). */
export function headerNames(timeline: Timeline, sheetName: string): Array<{ name: string; ref: string; key: HeaderKey }> {
  const from = columnLabel(firstColumn(timeline))
  const to = columnLabel(lastColumn(timeline))
  const sheet = quoteSheet(sheetName)
  return HEADER_ROWS.map((row, r) => {
    const line = timeline.anchor.row + r + 1
    return { key: row.key, name: headerName(timeline.name, row.key), ref: `${sheet}!$${from}$${line}:$${to}$${line}` }
  })
}

/** The block's area (labels included). */
export const headerArea = (timeline: Timeline) => ({
  startRow: timeline.anchor.row,
  endRow: timeline.anchor.row + HEADER_HEIGHT - 1,
  startColumn: timeline.anchor.column,
  endColumn: lastColumn(timeline),
})
