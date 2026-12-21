/**
 * Text that overflows into neighbouring cells stops at the freeze line, as in Excel.
 *
 * Univer lets a frozen cell's text run on past the last frozen column. The run-on part is then
 * also drawn in the scrolling pane, where it moves with the scroll, so after scrolling the
 * sentence is cut and shifted ("change|recast, totals…"). Here the overflow range Univer works
 * out for a cell (SpreadsheetSkeleton.getOverflowPosition) is clamped to the cell's own side of
 * the freeze line: a frozen cell overflows only into frozen columns, and a scrolling cell never
 * back into the frozen ones. Display only: nothing in the workbook changes.
 */
import { SpreadsheetSkeleton } from '@univerjs/engine-render'

interface FreezeInfo {
  xSplit: number
  startColumn: number
}

interface SkeletonLike {
  worksheet?: { getFreeze?(): FreezeInfo | null | undefined }
}

type OverflowPosition = (this: SkeletonLike, contentSize: unknown, horizontalAlign: unknown, row: number, column: number, columnCount: number) => { startColumn: number; endColumn: number }

const PATCHED = Symbol.for('spreads.freeze-overflow')

/** The overflow range of a cell at `column`, kept on its side of a freeze line at `freezeStart` (the first scrolling column). */
export function clampToFreeze(range: { startColumn: number; endColumn: number }, column: number, freeze: FreezeInfo | null | undefined): { startColumn: number; endColumn: number } {
  if (!freeze || freeze.xSplit <= 0) return range
  const firstScrolling = freeze.startColumn
  if (column < firstScrolling) return { startColumn: range.startColumn, endColumn: Math.min(range.endColumn, firstScrolling - 1) }
  return { startColumn: Math.max(range.startColumn, firstScrolling), endColumn: range.endColumn }
}

export function installFreezeOverflow(): void {
  const proto = SpreadsheetSkeleton.prototype as unknown as { getOverflowPosition: OverflowPosition; [PATCHED]?: boolean }
  if (proto[PATCHED] || typeof proto.getOverflowPosition !== 'function') return
  const original = proto.getOverflowPosition
  proto.getOverflowPosition = function (this: SkeletonLike, contentSize, horizontalAlign, row, column, columnCount) {
    const range = original.call(this, contentSize, horizontalAlign, row, column, columnCount)
    let freeze: FreezeInfo | null | undefined
    try {
      freeze = this.worksheet?.getFreeze?.()
    } catch {
      return range
    }
    return clampToFreeze(range, column, freeze)
  }
  proto[PATCHED] = true
}
