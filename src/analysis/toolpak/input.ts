/**
 * Reading a tool's input range: splitting it into variables by columns or rows,
 * taking labels from the first row or column, and refusing text the way Excel
 * does ("Input range contains non-numeric data").
 */
import { type CellValue, ToolError } from './grid'

export type Raw = CellValue[][]
export type GroupedBy = 'columns' | 'rows'

export interface Groups {
  names: string[]
  /** One array of numbers per variable; empty cells are left out. */
  data: number[][]
  /** The same with empty cells kept as null, aligned with the input. */
  cells: Array<Array<number | null>>
}

const isEmpty = (value: CellValue) => value === null || value === ''

export function transpose<T>(rows: T[][]): T[][] {
  const width = Math.max(0, ...rows.map((row) => row.length))
  return Array.from({ length: width }, (_, c) => rows.map((row) => row[c]))
}

/**
 * `defaultName(i)` names variable i (0-based) when there are no labels: Excel says
 * "Column 1" in some tools and "Column1" in others.
 */
export function readGroups(raw: Raw, groupedBy: GroupedBy, labels: boolean, defaultName: (i: number, groupedBy: GroupedBy) => string, what = 'Input range'): Groups {
  const lines = groupedBy === 'columns' ? transpose(raw) : raw.map((row) => row.slice())
  if (!lines.length) throw new ToolError(`${what} is empty.`)
  const names: string[] = []
  const cells: Array<Array<number | null>> = []
  lines.forEach((line, i) => {
    let values = line
    if (labels) {
      const label = line[0]
      names.push(isEmpty(label) ? defaultName(i, groupedBy) : String(label))
      values = line.slice(1)
    } else names.push(defaultName(i, groupedBy))
    cells.push(values.map((value) => {
      if (isEmpty(value)) return null
      if (typeof value !== 'number') throw new ToolError(`${what} contains non-numeric data.`)
      return value
    }))
  })
  const data = cells.map((line) => line.filter((value): value is number => value !== null))
  if (data.every((line) => line.length === 0)) throw new ToolError(`${what} contains no numbers.`)
  return { names, data, cells }
}

/** All numbers of a range in reading order, after an optional label in its first cell. */
export function readValues(raw: Raw, labels: boolean, what = 'Input range'): { label: string | null; values: number[] } {
  const vertical = raw.length >= (raw[0]?.length ?? 0)
  const flat = vertical ? transpose(raw).flat() : raw.flat()
  let label: string | null = null
  let cells = flat
  if (labels) {
    label = isEmpty(flat[0]) ? null : String(flat[0])
    cells = flat.slice(1)
  }
  const values: number[] = []
  for (const value of cells) {
    if (isEmpty(value)) continue
    if (typeof value !== 'number') throw new ToolError(`${what} contains non-numeric data.`)
    values.push(value)
  }
  if (!values.length) throw new ToolError(`${what} contains no numbers.`)
  return { label, values }
}

/** One column or one row of numbers, empty cells kept as gaps (for series tools). */
export function readSeries(raw: Raw, labels: boolean, what = 'Input range'): { label: string | null; values: number[] } {
  const columns = raw[0]?.length ?? 0
  if (raw.length > 1 && columns > 1) throw new ToolError(`${what} must be a single row or a single column.`)
  return readValues(raw, labels, what)
}

export const columnName = (i: number, groupedBy: GroupedBy) => `${groupedBy === 'columns' ? 'Column' : 'Row'} ${i + 1}`
export const columnNameTight = (i: number, groupedBy: GroupedBy) => `${groupedBy === 'columns' ? 'Column' : 'Row'}${i + 1}`
