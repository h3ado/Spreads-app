/** The row/column structure change a mutation makes (kept apart from transform.ts so cell history can use it without loading the transforms). */
import type { Structural } from './axis'
import { MUT, type Mut } from './types'

export function structuralOf(m: Mut): Structural | null {
  const p = m.params
  switch (m.id) {
    case MUT.insertRow: return { kind: 'insert', sheet: p.subUnitId, axis: 'row', at: p.range.startRow, count: p.range.endRow - p.range.startRow + 1 }
    case MUT.insertCol: return { kind: 'insert', sheet: p.subUnitId, axis: 'col', at: p.range.startColumn, count: p.range.endColumn - p.range.startColumn + 1 }
    case MUT.removeRows: return { kind: 'remove', sheet: p.subUnitId, axis: 'row', at: p.range.startRow, count: p.range.endRow - p.range.startRow + 1 }
    case MUT.removeCol: return { kind: 'remove', sheet: p.subUnitId, axis: 'col', at: p.range.startColumn, count: p.range.endColumn - p.range.startColumn + 1 }
    case MUT.moveRows: return { kind: 'move', sheet: p.subUnitId, axis: 'row', from: p.sourceRange.startRow, count: p.sourceRange.endRow - p.sourceRange.startRow + 1, to: p.targetRange.startRow }
    case MUT.moveCols: return { kind: 'move', sheet: p.subUnitId, axis: 'col', from: p.sourceRange.startColumn, count: p.sourceRange.endColumn - p.sourceRange.startColumn + 1, to: p.targetRange.startColumn }
    default: return null
  }
}
