/**
 * Whether Insert › Slicer and Timeline apply to the selection, for greying their buttons. Runs on
 * every selection change, so it looks at a bounded number of cells; when a block of data is larger
 * than that and holds no date so far, Timeline stays available and the command itself explains.
 */
import type { Injector } from '@univerjs/presets'
import { getController as peekDataController } from '../data/current'
import { cellIsoDate } from './keys'
import { autoFilterRange, cellText, listTables, readCell, workbookOf } from './sheet-data'

interface Area { startRow: number; endRow: number; startColumn: number; endColumn: number }

const ROWS = 60
const COLUMNS = 60
const NONE = { slicer: false, timeline: false }

export function slicersApply(injector: Injector, unitId: string, sheetId: string, selection: Area): { slicer: boolean; timeline: boolean } {
  const workbook = workbookOf(injector, unitId)
  const sheet = workbook?.getSheetBySheetId(sheetId)
  if (!workbook || !sheet) return NONE
  const { startRow: row, startColumn: column } = selection
  const holds = (a: Area) => row >= a.startRow && row <= a.endRow && column >= a.startColumn && column <= a.endColumn

  // In a pivot table both buttons open its field list, where its slicers are added.
  const inPivot = peekDataController()?.pivots.list(unitId).some(({ anchor, footprint }) => anchor.sheetId === sheetId && footprint
    && holds({ startRow: anchor.row, endRow: anchor.row + footprint.rows - 1, startColumn: anchor.column, endColumn: anchor.column + footprint.columns - 1 }))
  if (inPivot) return { slicer: true, timeline: true }

  const filled = (r: number, c: number) => r >= 0 && c >= 0 && cellText(sheet.getCell(r, c)) !== ''
  const filter = autoFilterRange(injector, unitId, sheetId)
  let area: Area | null = listTables(injector, unitId).find((table) => table.sheetId === sheetId && holds(table.range))?.range ?? (filter && holds(filter) ? filter : null)
  let cut = false
  if (!area && selection.endRow > row) {
    // Several rows selected: the first is the header row, so it must hold something.
    const last = Math.min(selection.endColumn, column + COLUMNS)
    for (let c = column; c <= last && !area; c++) if (filled(row, c)) area = selection
  } else if (!area && filled(row, column)) {
    // One cell: the filled block around it, which needs a second row.
    let [left, right, top, bottom] = [column, column, row, row]
    while (column - left < COLUMNS && filled(row, left - 1)) left--
    while (right - column < COLUMNS && filled(row, right + 1)) right++
    const rowFilled = (r: number) => {
      for (let c = left; c <= right; c++) if (filled(r, c)) return true
      return false
    }
    while (row - top < ROWS && rowFilled(top - 1)) top--
    while (bottom - row < ROWS && rowFilled(bottom + 1)) bottom++
    if (bottom > top) area = { startRow: row - top >= ROWS ? top - 1 : top, endRow: bottom, startColumn: left, endColumn: right }
    cut = row - top >= ROWS || bottom - row >= ROWS || column - left >= COLUMNS || right - column >= COLUMNS
  }
  if (!area || area.endRow <= area.startRow) return NONE

  const lastRow = Math.min(area.endRow, area.startRow + 2 * ROWS + 2)
  const lastColumn = Math.min(area.endColumn, area.startColumn + 2 * COLUMNS)
  for (let r = area.startRow + 1; r <= lastRow; r++) {
    for (let c = area.startColumn; c <= lastColumn; c++) if (cellIsoDate(readCell(sheet, workbook, r, c)) !== null) return { slicer: true, timeline: true }
  }
  return { slicer: true, timeline: cut || lastRow < area.endRow || lastColumn < area.endColumn }
}
