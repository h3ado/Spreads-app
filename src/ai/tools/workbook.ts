/**
 * Reading the workbook for the tools, through Univer's facade and sheet model only,
 * so the same code runs in the app and against the headless engine in tests.
 */
import type { FUniver, ICellData, Nullable } from '@univerjs/presets'
import type { FWorkbook, FWorksheet } from '@univerjs/sheets/facade'
import { readSpills, type SheetSpills } from '../../functions/spills'
import { type A1Range, formatRange, parseA1 } from '../a1'

export type CellScalar = string | number | boolean | null

/** A tool that cannot run; its message goes back to Claude as an error result. */
export class ToolError extends Error {}

export interface Bounds {
  startRow: number
  endRow: number
  startColumn: number
  endColumn: number
}

export function activeWorkbook(api: FUniver): FWorkbook {
  const workbook = api.getActiveWorkbook()
  if (!workbook) throw new ToolError('No workbook is open.')
  return workbook
}

export function sheetByName(api: FUniver, name: string | null | undefined): FWorksheet {
  const workbook = activeWorkbook(api)
  if (!name) return workbook.getActiveSheet()
  const sheet = workbook.getSheets().find((s) => s.getSheetName() === name)
    ?? workbook.getSheets().find((s) => s.getSheetName().toLowerCase() === name.toLowerCase())
  if (!sheet) throw new ToolError(`There is no sheet named "${name}". Sheets: ${workbook.getSheets().map((s) => s.getSheetName()).join(', ')}.`)
  return sheet
}

/** Resolves an A1 reference to a sheet and a range clamped to that sheet's size. */
export function resolveRange(api: FUniver, text: string): { sheet: FWorksheet; range: A1Range } {
  const parsed = parseA1(text)
  if (!parsed) throw new ToolError(`"${text}" is not an A1 reference such as "A1:C10" or "Sheet1!B2".`)
  const sheet = sheetByName(api, parsed.sheet)
  const model = sheet.getSheet()
  if (parsed.startRow >= model.getRowCount() || parsed.startColumn >= model.getColumnCount()) {
    throw new ToolError(`${text} is outside the sheet (${model.getRowCount()} rows, ${model.getColumnCount()} columns).`)
  }
  return {
    sheet,
    range: {
      sheet: sheet.getSheetName(),
      startRow: parsed.startRow,
      endRow: Math.min(parsed.endRow, model.getRowCount() - 1),
      startColumn: parsed.startColumn,
      endColumn: Math.min(parsed.endColumn, model.getColumnCount() - 1),
    },
  }
}

export function spillsOf(api: FUniver, sheet: FWorksheet, unitId?: string): SheetSpills | undefined {
  return readSpills(api, unitId ?? activeWorkbook(api).getId())[sheet.getSheetId()]
}

/** The block from A1 to the last cell holding anything (stored or spilled); null for an empty sheet. */
export function usedRange(api: FUniver, sheet: FWorksheet, unitId?: string): Bounds | null {
  let endRow = -1
  let endColumn = -1
  sheet.getSheet().getCellMatrix().forValue((row, column, cell) => {
    if (cell && ((cell.v !== undefined && cell.v !== null && cell.v !== '') || cell.f || cell.si || cell.p)) {
      if (row > endRow) endRow = row
      if (column > endColumn) endColumn = column
    }
  })
  for (const [row, columns] of Object.entries(spillsOf(api, sheet, unitId)?.cells ?? {})) {
    for (const column of Object.keys(columns)) {
      endRow = Math.max(endRow, Number(row))
      endColumn = Math.max(endColumn, Number(column))
    }
  }
  return endRow < 0 ? null : { startRow: 0, endRow, startColumn: 0, endColumn }
}

function scalar(cell: Nullable<ICellData>): CellScalar {
  if (!cell) return null
  let v = cell.v
  if ((v === undefined || v === null || v === '') && cell.p) {
    // Rich text: the paragraphs' plain text.
    v = (cell.p as { body?: { dataStream?: string } }).body?.dataStream?.replace(/\r?\n$/, '').replace(/\r/g, '\n') ?? ''
  }
  if (v === undefined || v === null || v === '') return null
  // Univer stores booleans as 1/0 with a boolean cell type.
  if (cell.t === 3) return v === 1 || v === true || v === 'TRUE'
  return v as CellScalar
}

export interface CellRead {
  value: CellScalar
  formula: string | null
  format: string | null
}

/** One cell as stored, with spilled results (which the sheet does not store) filled in. */
export function readCell(sheet: FWorksheet, row: number, column: number, spills?: SheetSpills): CellRead {
  const model = sheet.getSheet()
  const raw = model.getCellRaw(row, column)
  let formula: string | null = raw?.f ?? null
  // Copies of a shared formula store only its id; the facade rebuilds their text.
  if (!formula && raw?.si) formula = sheet.getRange(row, column).getFormula() || null
  let value = scalar(raw)
  if (value === null && !formula) value = scalar(spills?.cells[row]?.[column])
  const format = model.getCellStyle(row, column)?.n?.pattern ?? null
  return { value, formula, format }
}

export function a1(sheet: FWorksheet, bounds: Bounds, withSheet = true): string {
  return formatRange({ sheet: sheet.getSheetName(), ...bounds }, withSheet)
}
