/**
 * Pivots follow inserted and deleted rows and columns: the anchor (top-left cell of
 * the output) and a range source move with the sheet, the way Excel's do. Pure.
 */
import type { CellRange, PivotDef } from './model'

export interface StructureChange {
  kind: 'insert' | 'remove'
  axis: 'row' | 'column'
  sheetId: string
  /** First inserted or removed row/column. */
  at: number
  count: number
}

/** Univer's structural mutations, by id. */
export const STRUCTURE_MUTATIONS: Record<string, Pick<StructureChange, 'kind' | 'axis'>> = {
  'sheet.mutation.insert-row': { kind: 'insert', axis: 'row' },
  'sheet.mutation.insert-col': { kind: 'insert', axis: 'column' },
  'sheet.mutation.remove-rows': { kind: 'remove', axis: 'row' },
  'sheet.mutation.remove-col': { kind: 'remove', axis: 'column' },
}

/** Where a single row/column index goes. A removed one lands on the first row after the removed block. */
function shiftIndex(index: number, change: StructureChange): number {
  if (change.kind === 'insert') return change.at <= index ? index + change.count : index
  const last = change.at + change.count - 1
  if (last < index) return index - change.count
  if (change.at <= index) return change.at
  return index
}

/** A span [start, end]: inserting inside it grows it; removing shrinks it. Null when all of it is removed. */
function shiftSpan(start: number, end: number, change: StructureChange): [number, number] | null {
  if (change.kind === 'insert') {
    if (change.at <= start) return [start + change.count, end + change.count]
    if (change.at <= end) return [start, end + change.count]
    return [start, end]
  }
  const last = change.at + change.count - 1
  const removedInside = Math.max(0, Math.min(end, last) - Math.max(start, change.at) + 1)
  if (removedInside === end - start + 1) return null
  const before = Math.max(0, Math.min(start - 1, last) - change.at + 1)
  return [start - before, end - before - removedInside]
}

/** The definition after a structural change on a sheet, or the same object when nothing moves. */
export function shiftPivot(def: PivotDef, change: StructureChange): PivotDef {
  let next = def
  if (def.anchor.sheetId === change.sheetId) {
    const key = change.axis === 'row' ? 'row' : 'column'
    const moved = shiftIndex(def.anchor[key], change)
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
