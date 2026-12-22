/**
 * Helpers for templates built in code: a worksheet from A1-addressed cells, a workbook from
 * sheets, and the shared styles. Pure.
 */
import type { ICellData, IStyleData, IWorkbookData, IWorksheetData } from '@univerjs/presets'
import { parseCell } from '../../io/a1'

export type Cell = string | number | { v?: string | number; f?: string; s?: IStyleData }

export const HEAD: IStyleData = { bl: 1, cl: { rgb: '#FFFFFF' }, bg: { rgb: '#4472C4' } }
export const TITLE: IStyleData = { bl: 1, fs: 18, cl: { rgb: '#44546A' } }
export const SUB: IStyleData = { it: 1, cl: { rgb: '#595959' } }
export const INPUT: IStyleData = { cl: { rgb: '#3F3F76' }, bg: { rgb: '#FFF2CC' } }
export const TOTAL: IStyleData = { bl: 1, bd: { t: { s: 1, cl: { rgb: '#4472C4' } }, b: { s: 7, cl: { rgb: '#4472C4' } } } }
export const MONEY = '#,##0.00_);(#,##0.00)'
export const DATE = 'yyyy-mm-dd'

export const money = (s: IStyleData = {}): IStyleData => ({ ...s, n: { pattern: MONEY } })

export function sheet(id: string, name: string, cells: Record<string, Cell>, widths: Record<number, number> = {}, frozen?: { rows: number; columns: number }): Partial<IWorksheetData> {
  const cellData: Record<number, Record<number, ICellData>> = {}
  let maxRow = 0
  let maxColumn = 0
  for (const [address, spec] of Object.entries(cells)) {
    const { row, column } = parseCell(address)!
    maxRow = Math.max(maxRow, row)
    maxColumn = Math.max(maxColumn, column)
    const cell: ICellData = {}
    const value = typeof spec === 'object' ? spec : { v: spec }
    if (value.f) cell.f = value.f
    else if (typeof value.v === 'number') {
      cell.v = value.v
      cell.t = 2
    } else if (value.v !== undefined) {
      cell.v = value.v
      cell.t = 1
    }
    if (typeof spec === 'object' && spec.s) cell.s = spec.s
    ;(cellData[row] ??= {})[column] = cell
  }
  const columnData = Object.fromEntries(Object.entries(widths).map(([c, w]) => [c, { w }]))
  return {
    id,
    name,
    rowCount: Math.max(100, maxRow + 50),
    columnCount: Math.max(26, maxColumn + 5),
    cellData,
    columnData,
    ...(frozen ? { freeze: { xSplit: frozen.columns, ySplit: frozen.rows, startRow: frozen.rows, startColumn: frozen.columns } } : {}),
  }
}

export function book(name: string, sheets: Array<Partial<IWorksheetData>>): Partial<IWorkbookData> {
  return { name, sheetOrder: sheets.map((s) => s.id!), sheets: Object.fromEntries(sheets.map((s) => [s.id!, s])) as IWorkbookData['sheets'] }
}

