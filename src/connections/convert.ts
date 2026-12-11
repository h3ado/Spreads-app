/**
 * From a fetched table to typed values: the column types the user chose in the
 * preview, then dates as spreadsheet serial numbers.
 */
import { coerce } from '../../server/connections/table.mjs'
import type { FetchedTable } from './client'
import type { Column, ColumnType, Scalar } from './model'

export const DATE_PATTERN = 'yyyy-mm-dd'
export const DATETIME_PATTERN = 'yyyy-mm-dd hh:mm:ss'

const EPOCH_1899 = Date.UTC(1899, 11, 30)
const DAY_MS = 86_400_000

/** Spreadsheet serial of ISO date or date-time text (as the server writes it), or null. */
export function serialFromIso(iso: string): number | null {
  const m = /^(\d{4})-(\d{2})-(\d{2})(?:T(\d{2}):(\d{2}):(\d{2})(?:\.(\d{1,3}))?)?$/.exec(iso)
  if (!m) return null
  const ms = Date.UTC(Number(m[1]), Number(m[2]) - 1, Number(m[3]), Number(m[4] ?? 0), Number(m[5] ?? 0), Number(m[6] ?? 0), Number((m[7] ?? '0').padEnd(3, '0')))
  if (!Number.isFinite(ms)) return null
  const serial = (ms - EPOCH_1899) / DAY_MS
  // Serial 1 is 1900-01-01; earlier dates cannot be serials.
  return serial >= 1 ? Math.round(serial * 1e10) / 1e10 : null
}

/**
 * Applies chosen column types (by column name) to a fetched table. Returns a new
 * table when anything changes; the rows are converted in place when `inPlace`.
 */
export function withColumnTypes(table: FetchedTable, types: Record<string, ColumnType> | undefined, inPlace = false): FetchedTable {
  if (!types) return table
  const changes = table.columns.map((column, c) => ({ c, type: types[column.name] })).filter(({ c, type }) => type && type !== table.columns[c].type)
  if (!changes.length) return table
  const rows = inPlace ? table.rows : table.rows.map((row) => [...row])
  for (const row of rows) for (const { c, type } of changes) row[c] = coerce(row[c] ?? null, type as ColumnType)
  const columns: Column[] = table.columns.map((column) => (types[column.name] ? { ...column, type: types[column.name] } : column))
  return { ...table, columns, rows }
}

export interface TypedCell {
  v: string | number
  /** 1 text, 2 number, 3 boolean */
  t: 1 | 2 | 3
  pattern?: string
}

/** The cell for one value in a column of the given type; null for an empty value. */
export function cellOf(value: Scalar, type: ColumnType): TypedCell | null {
  if (value === null || value === '') return null
  if (typeof value === 'boolean') return { v: value ? 1 : 0, t: 3 }
  if (typeof value === 'number') return { v: value, t: 2 }
  if (type === 'date' || type === 'datetime') {
    const serial = serialFromIso(value)
    if (serial !== null) return { v: serial, t: 2, pattern: type === 'date' ? DATE_PATTERN : DATETIME_PATTERN }
  }
  return { v: value, t: 1 }
}

/** Text form of a value for the preview grid. */
export function previewText(value: Scalar, type: ColumnType): string {
  if (value === null) return ''
  if (typeof value === 'boolean') return value ? 'TRUE' : 'FALSE'
  if ((type === 'date' || type === 'datetime') && typeof value === 'string') return value.replace('T', ' ')
  return String(value)
}

/** Rows as CSV text (for loading into DuckDB): ISO dates, TRUE/FALSE, RFC 4180 quoting. */
export function tableToCsv(table: FetchedTable): string {
  const quote = (text: string) => (/[",\r\n]/.test(text) ? `"${text.replace(/"/g, '""')}"` : text)
  const lines: string[] = [table.columns.map((column) => quote(column.name)).join(',')]
  for (const row of table.rows) {
    lines.push(row.map((value) => (value === null ? '' : typeof value === 'boolean' ? (value ? 'true' : 'false') : quote(String(value)))).join(','))
  }
  return lines.join('\n') + '\n'
}
