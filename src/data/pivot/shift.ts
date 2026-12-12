/**
 * Pivots follow inserted and deleted rows and columns: the anchor (top-left cell of
 * the output) and a range source move with the sheet, the way Excel's do. Pure.
 */
import { type InsertRemove, shiftIndex, shiftSpan, STRUCTURE_MUTATIONS } from '../../util/ref-shift'
import type { CellRange, PivotDef } from './model'

/** An insert or removal of rows or columns on one sheet (shared helpers in src/util/ref-shift.ts). */
export type StructureChange = InsertRemove

export { STRUCTURE_MUTATIONS }

/** Where a single row/column index goes. A removed one lands on the first row after the removed block. */
function pivotIndex(index: number, change: StructureChange): number {
  return shiftIndex(index, change) ?? change.at
}

/** The definition after a structural change on a sheet, or the same object when nothing moves. */
export function shiftPivot(def: PivotDef, change: StructureChange): PivotDef {
  let next = def
  if (def.anchor.sheetId === change.sheetId) {
    const key = change.axis === 'row' ? 'row' : 'column'
    const moved = pivotIndex(def.anchor[key], change)
    if (moved !== def.anchor[key]) next = { ...next, anchor: { ...def.anchor, [key]: moved } }
  }
  if (def.source.kind === 'range' && def.source.sheetId === change.sheetId) {
    const range: CellRange = def.source.range
    const [startKey, endKey] = change.axis === 'row' ? ['startRow', 'endRow'] as const : ['startColumn', 'endColumn'] as const
    const span = shiftSpan(range[startKey], range[endKey], change)
    if (span && (span[0] !== range[startKey] || span[1] !== range[endKey])) {
      next = { ...next, source: { ...def.source, range: { ...range, [startKey]: span[0], [endKey]: span[1] } } }
    }
  }
  return next
}
