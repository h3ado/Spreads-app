import { buildTable, type CellValue, type ChartTable, type TableOptions } from '../../src/charts/data'
import { type ChartSpec, type ChartType, createSpec } from '../../src/charts/model'
import type { ChartOption, SeriesOption } from '../../src/charts/options'

/** Builds a table from literal rows. `formats` maps a column index to a number format for its data cells. */
export function tableOf(values: CellValue[][], options: TableOptions = {}, formats: Record<number, string> = {}): ChartTable {
  return buildTable({ values, formatAt: (row, column) => (typeof values[row][column] === 'number' ? formats[column] ?? null : null) }, options)
}

export function specOf(type: ChartType, subtype?: string, extra: Partial<ChartSpec> = {}): ChartSpec {
  const base = createSpec({ id: 'chart-1', type, source: { sheetId: 'sheet-1', range: { startRow: 0, endRow: 9, startColumn: 0, endColumn: 3 } } })
  return { ...base, ...(subtype ? { subtype } : {}), ...extra, options: { ...base.options, ...extra.options } }
}

export const REGIONS: CellValue[][] = [
  ['Region', 'Q1', 'Q2', 'Q3'],
  ['North', 12000, 15000, 17500],
  ['South', 9000, 11000, 10500],
  ['East', 14000, 13500, 16000],
  ['West', 7000, 9500, 12000],
]

export function seriesOfType(option: ChartOption, type: string): SeriesOption[] {
  return option.series.filter((series) => series.type === type)
}

/** The message of the "cannot draw this" placeholder, or `null` for a real chart. */
export function emptyMessage(option: ChartOption): string | null {
  const title = option.title as { text?: string; top?: string } | undefined
  return option.series.length === 0 && title?.top === 'middle' ? title.text ?? '' : null
}

export type Axis = { type?: string; data?: string[]; min?: number; max?: number; name?: string; inverse?: boolean; position?: string; scale?: boolean; axisLabel: { formatter?: (value: number) => string }; splitLine: { show: boolean } }

export function axis(option: ChartOption, key: 'xAxis' | 'yAxis', index = 0): Axis {
  const value = option[key]
  return (Array.isArray(value) ? value[index] : value) as Axis
}
