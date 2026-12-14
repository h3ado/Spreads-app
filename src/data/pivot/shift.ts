/**
 * Pivots follow structure changes the way Excel's do. Pure.
 *
 * - Inserting or deleting rows/columns above or left of a pivot moves its output (the
 *   anchor); inserting inside the output stretches it (the next draw closes the gap),
 *   deleting part of it shrinks it, deleting all of it leaves nothing to clear.
 * - A range source moves the same way, grows when rows/columns are inserted inside it
 *   and shrinks when some are deleted. Deleting all of it makes the source invalid
 *   (Excel: "Reference isn't valid").
 * - Sheets are referred to by id, so renaming a sheet changes nothing; deleting the
 *   sheet a pivot is on deletes the pivot (in the same undo step).
 * - A range that is a sheet table follows the table's own range (`followTable`).
 *
 * These run inside the structural command's undo step (src/util/follow-structure.ts),
 * so undo puts definitions back exactly.
 */
import { type InsertRemove, shiftIndex, shiftSpan, STRUCTURE_MUTATIONS } from '../../util/ref-shift'
import type { CellRange, PivotDef, PivotSource } from './model'

/** An insert or removal of rows or columns on one sheet (shared helpers in src/util/ref-shift.ts). */
export type StructureChange = InsertRemove

export { STRUCTURE_MUTATIONS }

export interface PivotFollow {
  next: PivotDef
  /**
   * The pivot should be drawn again: rows of its source were deleted, or its output was
   * split or cut by the change.
   */
  refresh: boolean
}

/** The definition after a structural change on a sheet; null when nothing about it moves. */
export function followPivot(def: PivotDef, change: StructureChange): PivotFollow | null {
  let next = def
  let refresh = false
  const key = change.axis === 'row' ? 'row' : 'column'
  if (def.anchor.sheetId === change.sheetId) {
    const start = def.anchor[key]
    const size = def.footprint ? (change.axis === 'row' ? def.footprint.rows : def.footprint.columns) : 0
    if (size > 0) {
      const span = shiftSpan(start, start + size - 1, change)
      if (!span) {
        // The whole output was deleted: its cells are gone, so there is nothing left to clear.
        next = { ...next, anchor: { ...def.anchor, [key]: change.at }, footprint: null, chartArea: null }
      } else {
        const length = span[1] - span[0] + 1
        if (span[0] !== start) next = { ...next, anchor: { ...def.anchor, [key]: span[0] } }
        if (length !== size) {
          next = { ...next, footprint: { ...def.footprint!, [change.axis === 'row' ? 'rows' : 'columns']: length } }
          refresh = true
        }
      }
    } else {
      const moved = shiftIndex(start, change) ?? change.at
      if (moved !== start) next = { ...next, anchor: { ...def.anchor, [key]: moved } }
    }
  }
  if (def.source.kind === 'range' && def.source.sheetId === change.sheetId && !def.source.deleted) {
    const range: CellRange = def.source.range
    const [startKey, endKey] = change.axis === 'row' ? ['startRow', 'endRow'] as const : ['startColumn', 'endColumn'] as const
    const span = shiftSpan(range[startKey], range[endKey], change)
    if (!span) {
      next = { ...next, source: { ...def.source, deleted: true } }
      refresh = true
    } else if (span[0] !== range[startKey] || span[1] !== range[endKey]) {
      next = { ...next, source: { ...def.source, range: { ...range, [startKey]: span[0], [endKey]: span[1] } } }
      // New blank rows add nothing until they are typed into; removed rows change the numbers.
      if (change.kind === 'remove' && span[1] - span[0] !== range[endKey] - range[startKey]) refresh = true
    }
  }
  return next === def ? null : { next, refresh }
}

/** The definition after a structural change, or the same object when nothing moves. */
export function shiftPivot(def: PivotDef, change: StructureChange): PivotDef {
  return followPivot(def, change)?.next ?? def
}

/** What a sheet table looks like to a pivot: where it is and how many header and totals rows it has. */
export interface TableShape {
  id: string
  sheetId: string
  range: CellRange
  hasHeader: boolean
  totalsRowCount: number
}

/**
 * The range a table-linked source should read: the table's header row and data rows (no
 * totals row). Null when the table is gone or has no header (a pivot needs field names).
 */
export function tableSourceRange(table: TableShape): CellRange | null {
  if (!table.hasHeader) return null
  const endRow = table.range.endRow - Math.max(0, table.totalsRowCount)
  if (endRow < table.range.startRow) return null
  return { startRow: table.range.startRow, endRow, startColumn: table.range.startColumn, endColumn: table.range.endColumn }
}

/**
 * A table-linked source after the tables changed: follows the table's range (it grew,
 * shrank or moved). Null when nothing changes. A table that is not listed (deleted, or
 * not loaded yet while a workbook opens) leaves the source on its last range.
 */
export function followTable(source: PivotSource, tables: readonly TableShape[]): PivotSource | null {
  if (source.kind !== 'range' || !source.table) return null
  const table = tables.find((candidate) => candidate.id === source.table)
  if (!table) return null
  const range = tableSourceRange(table)
  if (!range) return null
  if (table.sheetId === source.sheetId && JSON.stringify(range) === JSON.stringify(source.range) && !source.deleted) return null
  return { kind: 'range', sheetId: table.sheetId, range, table: table.id }
}

/** The table a range source lies in exactly (header row to last data row), to link a new pivot to it. */
export function tableForRange(source: PivotSource, tables: readonly TableShape[]): TableShape | null {
  if (source.kind !== 'range') return null
  return tables.find((table) => {
    if (table.sheetId !== source.sheetId) return false
    const range = tableSourceRange(table)
    if (!range) return false
    const r = source.range
    // The selection grown from a single cell may stop at the totals row or include it.
    return r.startRow === range.startRow && r.startColumn === range.startColumn && r.endColumn === range.endColumn && (r.endRow === range.endRow || r.endRow === table.range.endRow)
  }) ?? null
}
