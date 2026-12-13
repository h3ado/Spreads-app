/**
 * A data sheet's rows as worksheet cells for file export: field names in row 1,
 * values below (dates as serial numbers with a date format), at most Excel's
 * 1,048,576 rows, and the report line that says what was written. Pure apart from
 * the injected `stream`.
 */
import type { ICellData, IWorksheetData } from '@univerjs/presets'
import { ident, int, join, type Sql, sql } from '../data/db/sql'
import { type CellScalar, type Column, formatCount } from '../data/model'
import type { FileReport } from '../io/xlsx/report'
import { cellValue } from './criteria'
import { EXCEL_MAX_ROWS } from './model'
import { allColumns, RID, rowsRelation, type SheetSource } from './queries'

export type Streamer = (statement: Sql, onBatch: (rows: CellScalar[][]) => void) => Promise<void>

export const EXPORT_STYLES = {
  'bigsheet-date': { n: { pattern: 'yyyy-mm-dd' } },
  'bigsheet-datetime': { n: { pattern: 'yyyy-mm-dd hh:mm:ss' } },
  'bigsheet-header': { bl: 1 },
}

/** The statement that reads the first `limit` rows as cell values, in storage order. */
export function exportRowsSql(source: SheetSource, limit: number): Sql {
  return sql`SELECT ${join(allColumns(source).map((column) => cellValue(column)))} FROM ${rowsRelation(source)} AS s ORDER BY ${ident(RID)} LIMIT ${int(limit)}`
}

export async function dataSheetCells(
  sheet: Partial<IWorksheetData>,
  source: SheetSource,
  totalRows: number,
  stream: Streamer,
  report?: FileReport,
  maxRows = EXCEL_MAX_ROWS,
): Promise<Partial<IWorksheetData>> {
  const columns: Column[] = allColumns(source)
  const name = sheet.name ?? 'Data'
  const limit = Math.max(0, Math.min(totalRows, maxRows - 1))
  const cellData: Record<number, Record<number, ICellData>> = { 0: Object.fromEntries(columns.map((column, c) => [c, { v: column.name, t: 1, s: 'bigsheet-header' }])) }
  let r = 1
  await stream(exportRowsSql(source, limit), (batch) => {
    for (const row of batch) {
      const line: Record<number, ICellData> = {}
      row.forEach((value, c) => {
        if (value === null) return
        const kind = columns[c].kind
        if (typeof value === 'number') line[c] = { v: value, t: 2, ...(kind === 'date' ? { s: 'bigsheet-date' } : kind === 'datetime' ? { s: 'bigsheet-datetime' } : {}) }
        else if (typeof value === 'boolean') line[c] = { v: value ? 1 : 0, t: 3 }
        else line[c] = { v: value, t: 1 }
      })
      cellData[r++] = line
    }
  })
  if (totalRows > limit) {
    report?.approximated('Data sheets', `"${name}": the first ${formatCount(limit)} of ${formatCount(totalRows)} rows were written as values (the format's limit is ${formatCount(maxRows)} rows including the field names). Export as Parquet keeps every row`)
  } else {
    report?.info('Data sheets', `"${name}": ${formatCount(totalRows)} rows written as values, field names in row 1 (sort and filters are not exported)`)
  }
  return { ...sheet, cellData: cellData as IWorksheetData['cellData'], rowCount: Math.max(r, sheet.rowCount ?? 0), columnCount: Math.max(columns.length, sheet.columnCount ?? 0) }
}
