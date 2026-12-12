/**
 * Parquet files and the grid, through the DuckDB engine of src/data:
 * - Open: the file's first rows become a sheet (header row in bold, dates and
 *   times formatted); a larger file is also imported whole as a data table.
 * - Export: a sheet range (used range or selection; column types inferred) or a
 *   data table, written with DuckDB's `COPY … (FORMAT parquet)`.
 */
import type { ICellData, IWorkbookData } from '@univerjs/presets'
import type { CellScalar, Column } from '../data/model'

/** Rows of a Parquet file placed in the sheet when it is opened; the rest stays in a data table. */
export const PARQUET_SHEET_ROWS = 100_000

const MS_PER_DAY = 86_400_000
const EPOCH_OFFSET_DAYS = 25569

function cellOf(value: CellScalar, column: Column): ICellData | null {
  if (value === null || value === '') return null
  if (typeof value === 'boolean') return { v: value ? 1 : 0, t: 3 }
  if (typeof value === 'number') {
    if (column.kind === 'date') return { v: value / MS_PER_DAY + EPOCH_OFFSET_DAYS, t: 2, s: { n: { pattern: 'yyyy-mm-dd' } } }
    if (column.kind === 'datetime') return { v: value / MS_PER_DAY + EPOCH_OFFSET_DAYS, t: 2, s: { n: { pattern: 'yyyy-mm-dd hh:mm:ss' } } }
    return Number.isFinite(value) ? { v: value, t: 2 } : { v: String(value), t: 1 }
  }
  return { v: value, t: 1 }
}

/** Workbook data for the first rows of a Parquet file (pure, for tests). */
export function parquetWorkbook(name: string, columns: Column[], rows: CellScalar[][]): Partial<IWorkbookData> {
  const cellData: Record<number, Record<number, ICellData>> = { 0: {} }
  columns.forEach((column, c) => {
    cellData[0][c] = { v: column.name, t: 1, s: { bl: 1 } }
  })
  rows.forEach((row, r) => {
    const line: Record<number, ICellData> = {}
    row.forEach((value, c) => {
      const cell = cellOf(value, columns[c])
      if (cell) line[c] = cell
    })
    cellData[r + 1] = line
  })
  const sheetId = 'parquet-1'
  return {
    name,
    sheetOrder: [sheetId],
    sheets: {
      [sheetId]: {
        id: sheetId,
        name: name.slice(0, 31) || 'Data',
        rowCount: Math.max(1000, rows.length + 1 + 20),
        columnCount: Math.max(26, columns.length + 2),
        cellData,
        freeze: { xSplit: 0, ySplit: 1, startRow: 1, startColumn: -1 },
      },
    },
    styles: {},
  } as Partial<IWorkbookData>
}

export interface OpenedParquet {
  data: Partial<IWorkbookData>
  total: number
  shown: number
  columns: number
}

/** Reads a Parquet file for opening it as a sheet. */
export async function openParquet(name: string, bytes: Uint8Array): Promise<OpenedParquet> {
  const { loadDataController } = await import('../data')
  const controller = await loadDataController()
  const { columns, rows, total } = await controller.readParquet(bytes, PARQUET_SHEET_ROWS)
  return { data: parquetWorkbook(name, columns, rows), total, shown: rows.length, columns: columns.length }
}

/** After a large file was opened as a sheet: imports the whole file as a data table of the new workbook. */
export async function importParquetAsTable(name: string, bytes: Uint8Array): Promise<{ name: string; rows: number }> {
  const { loadDataController } = await import('../data')
  const controller = await loadDataController()
  const table = await controller.importFile(new File([bytes.slice()], name), { format: 'parquet' })
  return { name: table.name, rows: table.rowCount }
}

export type ParquetSource =
  | { kind: 'range'; sheetId: string; range: { startRow: number; endRow: number; startColumn: number; endColumn: number }; header: boolean }
  | { kind: 'table'; tableId: string }

export async function exportParquet(source: ParquetSource): Promise<Uint8Array> {
  const { loadDataController } = await import('../data')
  const controller = await loadDataController()
  return controller.exportParquet(source)
}

/** The data tables of the open workbook, for the export dialog. */
export async function dataTables(): Promise<Array<{ id: string; name: string; rows: number }>> {
  try {
    const { loadDataController } = await import('../data')
    const controller = await loadDataController()
    return controller.tables().map(({ table }) => ({ id: table.id, name: table.name, rows: table.rowCount }))
  } catch {
    return []
  }
}
