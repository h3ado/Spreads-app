/**
 * A data sheet's cells are not in the workbook snapshot (they live in the
 * database). File formats that hold cells (xlsx, xlsm, ods, csv) get them filled
 * in here, as values, up to Excel's row limit, with a line in the export report.
 * The data sheet feature registers the filler when it starts; without data sheets
 * the snapshot passes through untouched.
 */
import type { IWorkbookData } from '@univerjs/presets'
import type { FileReport } from '../io/xlsx/report'

export type SnapshotFiller = (format: string, data: IWorkbookData, report?: FileReport, activeSheetId?: string) => Promise<IWorkbookData>

let filler: SnapshotFiller | null = null

export function setSnapshotFiller(next: SnapshotFiller | null): void {
  filler = next
}

const CELL_FORMATS = new Set(['xlsx', 'xlsm', 'ods', 'csv'])

/** The snapshot with data sheets' rows as cells, for formats that hold cells. */
export async function fillDataSheets(format: string, data: IWorkbookData, report?: FileReport, activeSheetId?: string): Promise<IWorkbookData> {
  if (!filler || !CELL_FORMATS.has(format)) return data
  return filler(format, data, report, activeSheetId)
}
