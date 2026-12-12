/**
 * The shared-workbook change journal as the client sees it (records come from
 * GET /api/collab/docs/:id/changes, written by server/collab/history.mjs), and
 * moving its addresses forward to where those cells are now.
 *
 * Each cell record names the address the cell had at its revision. Every row or
 * column insert, remove and move journaled after it shifts that address, exactly
 * as the collaboration transforms do (src/collab/ot/axis.ts); a cell whose row
 * or column was later removed has no current address.
 */
import type { CellRecord, HistoryRecord, StructuralRecord } from '../../server/collab/history.mjs'
import { mapIndex, type Structural } from '../collab/ot/axis'

export type { CellRecord, HistoryRecord, StructuralRecord }

export interface Author {
  id: string
  name: string
  color: string
}

export const isCellRecord = (record: HistoryRecord): record is CellRecord => !('op' in record)

/** A structural record as an axis op (null for sheet-level records). */
export function axisOp(record: StructuralRecord): Structural | null {
  if (!record.axis || record.at === undefined || record.count === undefined) return null
  if (record.op === 'move') return { kind: 'move', sheet: record.sheetId, axis: record.axis, from: record.at, count: record.count, to: record.to ?? record.at }
  if (record.op === 'insert' || record.op === 'remove') return { kind: record.op, sheet: record.sheetId, axis: record.axis, at: record.at, count: record.count }
  return null
}

export interface Located<T> {
  record: T
  /** Where the cell (or the first inserted row/column) is now. */
  row: number
  col: number
}

export interface ForwardResult {
  /** Cell records whose cell still exists, at their current address. */
  cells: Array<Located<CellRecord>>
  /** Rows and columns inserted by these records that still exist, at their current index. */
  insertedRows: Map<string, Set<number>>
  insertedCols: Map<string, Set<number>>
  /** Sheets the records removed. */
  removedSheets: Set<string>
}

/**
 * Moves every cell record (and every inserted row/column) forward through the
 * structural records that come after it, to its address now. One pass, oldest
 * first: each structural record moves everything collected so far on its sheet.
 */
export function forwardRecords(records: HistoryRecord[]): ForwardResult {
  type Live = { record: CellRecord; row: number; col: number }
  const live = new Map<string, Live[]>()
  const insertedRows = new Map<string, Set<number>>()
  const insertedCols = new Map<string, Set<number>>()
  const removedSheets = new Set<string>()
  const remapSet = (set: Set<number> | undefined, op: Structural) => {
    if (!set) return set
    const next = new Set<number>()
    for (const index of set) {
      const mapped = mapIndex(op, index)
      if (mapped !== null) next.add(mapped)
    }
    return next
  }
  for (const record of records) {
    if (isCellRecord(record)) {
      let list = live.get(record.sheetId)
      if (!list) live.set(record.sheetId, (list = []))
      list.push({ record, row: record.row, col: record.col })
      continue
    }
    if (record.op === 'remove-sheet') {
      live.delete(record.sheetId)
      insertedRows.delete(record.sheetId)
      insertedCols.delete(record.sheetId)
      removedSheets.add(record.sheetId)
      continue
    }
    if (record.op === 'insert-sheet') {
      removedSheets.delete(record.sheetId)
      continue
    }
    const op = axisOp(record)
    if (!op) continue
    const list = live.get(record.sheetId)
    if (list) {
      const kept: Live[] = []
      for (const item of list) {
        if (op.axis === 'row') {
          const row = mapIndex(op, item.row)
          if (row === null) continue
          item.row = row
        } else {
          const col = mapIndex(op, item.col)
          if (col === null) continue
          item.col = col
        }
        kept.push(item)
      }
      live.set(record.sheetId, kept)
    }
    const sets = op.axis === 'row' ? insertedRows : insertedCols
    const moved = remapSet(sets.get(record.sheetId), op)
    if (moved) sets.set(record.sheetId, moved)
    if (op.kind === 'insert') {
      const set = sets.get(record.sheetId) ?? new Set<number>()
      for (let i = 0; i < op.count; i++) set.add(op.at + i)
      sets.set(record.sheetId, set)
    }
  }
  const cells: Array<Located<CellRecord>> = []
  for (const list of live.values()) for (const item of list) cells.push({ record: item.record, row: item.row, col: item.col })
  return { cells, insertedRows, insertedCols, removedSheets }
}

/** A journaled cell value as text, the way the panels show it. */
export function summaryText(summary: CellRecord['before']): string {
  if (!summary) return ''
  if (summary.f !== undefined) return summary.f
  const v = summary.v
  if (typeof v === 'boolean') return v ? 'TRUE' : 'FALSE'
  return v === undefined || v === null ? '' : String(v)
}
