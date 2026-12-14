/**
 * Moving the references inside a formula through row/column inserts and removals, the way
 * Excel adjusts them. Used by the three-way merge to bring a formula written on one side into
 * the merged workbook's coordinates, where the other side's inserted or deleted rows also
 * apply. The work is done by the shared reference mover (src/refs/mover.ts), which also moves
 * whole-row/column references and linked-data dot syntax. Pure.
 */
import { moveFormulaAll, quoteSheet, renameSheetsInFormula } from '../refs/mover'
import type { InsertRemove, RefTextContext } from '../util/ref-shift'

export { quoteSheet }

/**
 * `formula` (with its `=`) after each change in turn. `renameSheet` gives a sheet's new name
 * for a reference to it by its old one (a sheet renamed on the other side), or null.
 */
export function shiftFormula(formula: string, changes: readonly InsertRemove[], context: RefTextContext, renameSheet?: (name: string) => string | null): string {
  if (!changes.length && !renameSheet) return formula
  const moved = moveFormulaAll(formula, changes, context)
  return renameSheet ? renameSheetsInFormula(moved, renameSheet) : moved
}

/**
 * The inserts and removals that take indices of one side to the merged sequence. `entries`
 * is the merged sequence including the entries dropped from it: for each, whether the side
 * has it and whether the merged result keeps it. Consecutive changes of one kind are joined.
 */
export function axisChanges(entries: ReadonlyArray<{ inSide: boolean; inMerged: boolean }>, axis: 'row' | 'column', sheetId: string): InsertRemove[] {
  const out: InsertRemove[] = []
  let position = 0
  const push = (kind: 'insert' | 'remove') => {
    const last = out[out.length - 1]
    if (last && last.kind === kind && (kind === 'remove' ? last.at === position : last.at + last.count === position)) last.count++
    else out.push({ kind, axis, sheetId, at: position, count: 1 })
  }
  for (const entry of entries) {
    if (entry.inSide && entry.inMerged) position++
    else if (entry.inSide) push('remove')
    else if (entry.inMerged) {
      push('insert')
      position++
    }
  }
  return out
}
