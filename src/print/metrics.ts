/**
 * Reads what pagination needs from a live Univer sheet: row heights and column
 * widths in points (hidden and filtered-out ones as 0), the used range
 * (content, fills, borders, merged cells, pictures and charts) and where each
 * drawing sits. Small and synchronous, so the page-break lines on the grid can
 * use it without loading the print runtime.
 */
import type { Injector, IRange, Worksheet } from '@univerjs/presets'
import { ISheetDrawingService } from '@univerjs/sheets-drawing'
import type { CellRange } from './model'
import { POINTS_PER_PIXEL } from './model'
import type { SheetMetrics } from './paginate'

export interface DrawingPlacement {
  id: string
  /** Univer drawing record. */
  drawing: Record<string, unknown>
  /** Sheet points from the top-left of A1. */
  x: number
  y: number
  width: number
  height: number
  /** Last row and column the drawing covers. */
  endRow: number
  endColumn: number
}

interface Anchor {
  column: number
  columnOffset: number
  row: number
  rowOffset: number
}

export interface LiveMetrics extends SheetMetrics {
  rowTop(row: number): number
  columnLeft(column: number): number
  drawings: DrawingPlacement[]
}

/** Running totals with a cache, so repeated lookups over a big sheet stay cheap. */
function prefix(size: (i: number) => number, count: number): (index: number) => number {
  const totals = [0]
  return (index: number) => {
    const i = Math.max(0, Math.min(count, index))
    while (totals.length <= i) {
      const n = totals.length - 1
      totals.push(totals[n] + size(n))
    }
    return totals[i]
  }
}

export function liveMetrics(injector: Injector | null, worksheet: Worksheet): LiveMetrics {
  const rowCount = worksheet.getRowCount()
  const columnCount = worksheet.getColumnCount()
  const rowCache = new Map<number, number>()
  const columnCache = new Map<number, number>()
  const rowHeight = (row: number) => {
    let h = rowCache.get(row)
    if (h === undefined) {
      h = worksheet.getRowVisible(row) ? worksheet.getRowHeight(row) * POINTS_PER_PIXEL : 0
      rowCache.set(row, h)
    }
    return h
  }
  const columnWidth = (column: number) => {
    let w = columnCache.get(column)
    if (w === undefined) {
      w = worksheet.getColVisible(column) ? worksheet.getColumnWidth(column) * POINTS_PER_PIXEL : 0
      columnCache.set(column, w)
    }
    return w
  }
  const rowTop = prefix(rowHeight, rowCount)
  const columnLeft = prefix(columnWidth, columnCount)

  const drawings: DrawingPlacement[] = []
  if (injector?.has(ISheetDrawingService)) {
    const data = injector.get(ISheetDrawingService).getDrawingData(worksheet.getUnitId(), worksheet.getSheetId()) ?? {}
    for (const [id, raw] of Object.entries(data)) {
      const drawing = raw as unknown as Record<string, unknown> & {
        axisAlignSheetTransform?: { from: Anchor; to: Anchor }
        sheetTransform?: { from: Anchor; to: Anchor }
        transform?: { width?: number; height?: number }
      }
      const anchors = drawing.axisAlignSheetTransform ?? drawing.sheetTransform
      if (!anchors?.from || !anchors.to) continue
      const at = (anchor: Anchor) => ({
        x: columnLeft(anchor.column) + (columnWidth(anchor.column) > 0 ? anchor.columnOffset * POINTS_PER_PIXEL : 0),
        y: rowTop(anchor.row) + (rowHeight(anchor.row) > 0 ? anchor.rowOffset * POINTS_PER_PIXEL : 0),
      })
      const from = at(anchors.from)
      const to = at(anchors.to)
      const width = to.x - from.x
      const height = to.y - from.y
      if (width <= 0 || height <= 0) continue
      drawings.push({ id, drawing, x: from.x, y: from.y, width, height, endRow: anchors.to.row, endColumn: anchors.to.column })
    }
  }

  return { rowCount, columnCount, rowHeight, columnWidth, rowTop, columnLeft, usedRange: usedRangeOf(worksheet, drawings), drawings }
}

/** Cells with content or formatting, merged cells, and (from A1) pictures and charts. */
export function usedRangeOf(worksheet: Worksheet, drawings: DrawingPlacement[]): CellRange | null {
  let used: CellRange | null = null
  const grow = (range: IRange | CellRange) => {
    used = used
      ? { startRow: Math.min(used.startRow, range.startRow), endRow: Math.max(used.endRow, range.endRow), startColumn: Math.min(used.startColumn, range.startColumn), endColumn: Math.max(used.endColumn, range.endColumn) }
      : { startRow: range.startRow, endRow: range.endRow, startColumn: range.startColumn, endColumn: range.endColumn }
  }
  const cells = worksheet.getCellMatrixPrintRange()
  if (cells && cells.startRow >= 0 && cells.endRow >= 0) grow(cells)
  for (const merge of worksheet.getMergeData()) grow(merge)
  for (const placement of drawings) grow({ startRow: 0, startColumn: 0, endRow: Math.min(worksheet.getRowCount() - 1, placement.endRow), endColumn: Math.min(worksheet.getColumnCount() - 1, placement.endColumn) })
  return used
}
