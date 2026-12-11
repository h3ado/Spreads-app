/**
 * The side-by-side view's layout: both sheets drawn on one set of lines, so a
 * row inserted on the right leaves a gap on the left and both grids scroll
 * together. Pure.
 */
import type { CompareResult, DifferenceKind, SheetSummary } from './compare'

export interface Line {
  /** Index on the old side, or -1 where the line exists only on the new side. */
  old: number
  /** Index on the new side, or -1. */
  new: number
}

/** Lines for one axis from the new -> old map, with deleted old indices placed where they were. */
export function alignedLines(map: Int32Array | undefined, oldCount: number, newCount: number): Line[] {
  const lines: Line[] = []
  if (!map) {
    for (let i = 0; i < Math.max(oldCount, newCount); i++) lines.push({ old: i < oldCount ? i : -1, new: i < newCount ? i : -1 })
    return lines
  }
  const mapped = new Set<number>()
  for (const old of map) if (old >= 0) mapped.add(old)
  let nextOld = 0
  const flushOld = (until: number) => {
    for (; nextOld < until; nextOld++) if (!mapped.has(nextOld)) lines.push({ old: nextOld, new: -1 })
  }
  for (let j = 0; j < newCount; j++) {
    const old = j < map.length ? map[j] : -1
    if (old >= 0) {
      flushOld(old)
      lines.push({ old, new: j })
      nextOld = Math.max(nextOld, old + 1)
    } else lines.push({ old: -1, new: j })
  }
  flushOld(oldCount)
  return lines
}

/** Which cells to colour, per side: `r,c` -> kind; whole rows/columns inserted or deleted as `r,*` / `*,c`. */
export function highlights(result: CompareResult, sheet: SheetSummary): { old: Map<string, DifferenceKind>; new: Map<string, DifferenceKind> } {
  const old = new Map<string, DifferenceKind>()
  const next = new Map<string, DifferenceKind>()
  for (const d of result.differences) {
    if (d.sheet !== sheet.name) continue
    if (d.kind === 'row-inserted' && d.row !== undefined) next.set(`${d.row},*`, d.kind)
    else if (d.kind === 'row-deleted' && d.beforeRow !== undefined) old.set(`${d.beforeRow},*`, d.kind)
    else if (d.kind === 'column-inserted' && d.column !== undefined) next.set(`*,${d.column}`, d.kind)
    else if (d.kind === 'column-deleted' && d.beforeColumn !== undefined) old.set(`*,${d.beforeColumn}`, d.kind)
    if (d.row === undefined || d.column === undefined) continue
    if (d.kind === 'cell-removed') old.set(`${d.beforeRow ?? d.row},${d.beforeColumn ?? d.column}`, d.kind)
    else {
      next.set(`${d.row},${d.column}`, d.kind)
      if (d.kind !== 'cell-added') old.set(`${d.beforeRow ?? d.row},${d.beforeColumn ?? d.column}`, d.kind)
    }
  }
  return { old, new: next }
}

/** The colour of one cell: its own difference, else its row's or column's. */
export function markOf(marks: Map<string, DifferenceKind>, row: number, column: number): DifferenceKind | undefined {
  return marks.get(`${row},${column}`) ?? marks.get(`${row},*`) ?? marks.get(`*,${column}`)
}
