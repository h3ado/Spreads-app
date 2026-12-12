/**
 * Reads cells from the live grid for Markdown/HTML output: the text the grid shows
 * (number formats applied) and the composed style, through the print renderer's
 * cell reader, with merges. Hidden rows and columns are left out, as a copy does.
 */
import type { Worksheet } from '@univerjs/presets'
import { readCell } from '../print/cells'
import type { SheetTable, TableCell } from './tables'

export interface CellRect {
  startRow: number
  endRow: number
  startColumn: number
  endColumn: number
}

/** Most cells a Markdown/HTML copy or export reads, so a whole-column selection cannot hang the page. */
export const MAX_TABLE_CELLS = 500_000

/** The used part of a sheet, from A1. */
export function usedRect(sheet: Worksheet): CellRect | null {
  const range = sheet.getCellMatrix().getDataRange()
  if (range.endRow < 0 || range.endColumn < 0) return null
  return { startRow: 0, endRow: range.endRow, startColumn: 0, endColumn: range.endColumn }
}

/** Clips a selection (whole rows or columns) to the used part of the sheet. */
export function clipToUsed(sheet: Worksheet, rect: CellRect): CellRect | null {
  const used = usedRect(sheet)
  if (!used) return null
  const clipped = {
    startRow: rect.startRow,
    endRow: Math.min(rect.endRow, used.endRow),
    startColumn: rect.startColumn,
    endColumn: Math.min(rect.endColumn, used.endColumn),
  }
  return clipped.endRow < clipped.startRow || clipped.endColumn < clipped.startColumn ? null : clipped
}

export function readTable(sheet: Worksheet, rect: CellRect): SheetTable['rows'] {
  const rowsInRect: number[] = []
  for (let r = rect.startRow; r <= rect.endRow; r++) if (sheet.getRowVisible(r)) rowsInRect.push(r)
  const columns: number[] = []
  for (let c = rect.startColumn; c <= rect.endColumn; c++) if (sheet.getColVisible(c)) columns.push(c)
  if (rowsInRect.length * columns.length > MAX_TABLE_CELLS) throw new Error(`That is more than ${MAX_TABLE_CELLS.toLocaleString()} cells; select a smaller range.`)
  const rowIndex = new Map(rowsInRect.map((r, i) => [r, i]))
  const columnIndex = new Map(columns.map((c, i) => [c, i]))
  const out: SheetTable['rows'] = rowsInRect.map((r) => columns.map((c) => {
    const cell = readCell(sheet, r, c)
    return cell ? ({ text: cell.hideText ? '' : cell.text, kind: cell.kind, style: cell.style } satisfies TableCell) : null
  }))
  for (const merge of sheet.getMergeData()) {
    if (merge.endRow < rect.startRow || merge.startRow > rect.endRow || merge.endColumn < rect.startColumn || merge.startColumn > rect.endColumn) continue
    const visibleRows = rowsInRect.filter((r) => r >= merge.startRow && r <= merge.endRow)
    const visibleColumns = columns.filter((c) => c >= merge.startColumn && c <= merge.endColumn)
    if (!visibleRows.length || !visibleColumns.length) continue
    visibleRows.forEach((r, i) => visibleColumns.forEach((c, j) => {
      const at = out[rowIndex.get(r)!]
      const index = columnIndex.get(c)!
      if (i === 0 && j === 0) {
        at[index] = { ...(at[index] ?? { text: '', kind: 'text' }), colSpan: visibleColumns.length, rowSpan: visibleRows.length }
      } else at[index] = { text: '', kind: 'text', covered: true }
    }))
  }
  return out
}

/** Sheets as tables of their used ranges, for Markdown/HTML export. */
export function readSheets(sheets: Worksheet[]): SheetTable[] {
  return sheets.map((sheet) => {
    const rect = usedRect(sheet)
    return { name: sheet.getName(), rows: rect ? readTable(sheet, rect) : [] }
  })
}
