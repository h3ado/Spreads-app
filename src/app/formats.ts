/**
 * Shell helpers for the formats that need the live grid or the data engine
 * (Markdown, HTML, Parquet), kept out of App.tsx so the shell only wires them up.
 */
import type { FUniver } from '@univerjs/presets'
import type { SheetTable } from '../io/tables'
import type { ParquetChoices } from '../io/ui/ParquetDialog'

/** What Export can write: workbook formats (an .xlsx also encrypted with a password), Markdown (active sheet or all sheets), HTML and Parquet. */
export type ExportChoice = 'xlsx' | 'xlsx-password' | 'xlsm' | 'csv' | 'ods' | 'md' | 'md-all' | 'html' | 'parquet'

/** The sheets as displayed, for Markdown/HTML: the active sheet only, or every visible sheet. */
export async function liveTables(api: FUniver, scope: 'active' | 'all'): Promise<SheetTable[]> {
  const live = await import('../io/tables-live')
  const workbook = api.getActiveWorkbook()
  if (!workbook) throw new Error('No workbook is open.')
  const sheets = scope === 'active'
    ? [workbook.getActiveSheet().getSheet()]
    : workbook.getSheets().map((sheet) => sheet.getSheet()).filter((sheet) => !sheet.isSheetHidden())
  return live.readSheets(sheets)
}

function label(rect: { startRow: number; endRow: number; startColumn: number; endColumn: number }): string {
  const name = (index: number) => {
    let out = ''
    for (let n = index + 1; n > 0; n = Math.floor((n - 1) / 26)) out = String.fromCharCode(65 + ((n - 1) % 26)) + out
    return out
  }
  return `${name(rect.startColumn)}${rect.startRow + 1}:${name(rect.endColumn)}${rect.endRow + 1}`
}

/** The ranges the Parquet export dialog offers for the active sheet. */
export async function parquetChoices(api: FUniver): Promise<ParquetChoices> {
  const live = await import('../io/tables-live')
  const workbook = api.getActiveWorkbook()
  if (!workbook) throw new Error('No workbook is open.')
  const fSheet = workbook.getActiveSheet()
  const sheet = fSheet.getSheet()
  const used = live.usedRect(sheet)
  const range = workbook.getActiveRange()?.getRange()
  const clipped = range ? live.clipToUsed(sheet, range) : null
  const multi = clipped && (clipped.endRow > clipped.startRow || clipped.endColumn > clipped.startColumn) ? clipped : null
  return {
    sheetId: fSheet.getSheetId(),
    sheetName: fSheet.getSheetName(),
    used,
    usedLabel: used ? label(used) : null,
    selection: multi ? { ...multi, label: label(multi) } : null,
  }
}
