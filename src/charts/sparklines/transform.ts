/** How sparkline groups follow structural changes of the sheet. Pure. */
import type { CellRange } from '../model'
import type { Sparkline, SparklineGroup } from './model'

export interface SheetRange {
  sheetId: string
  range: CellRange
}

const same = (a: SheetRange, b: SheetRange) => a.sheetId === b.sheetId && a.range.startRow === b.range.startRow
  && a.range.endRow === b.range.endRow && a.range.startColumn === b.range.startColumn && a.range.endColumn === b.range.endColumn

/**
 * Applies a reference mapping (row insert, delete, move, cut-paste) to every
 * location cell and source range of a sheet's groups. Returns the groups per
 * sheet afterwards (more than one sheet only when a cut-paste carried
 * sparklines elsewhere), or `null` when nothing changed. A sparkline whose cell
 * or whose whole source was deleted is dropped; a group left empty goes too.
 */
export function mapGroups(
  groups: ReadonlyArray<SparklineGroup>,
  sheetId: string,
  map: (ref: SheetRange) => SheetRange | null,
): Record<string, SparklineGroup[]> | null {
  let changed = false
  const out: Record<string, SparklineGroup[]> = { [sheetId]: [] }
  for (const group of groups) {
    const buckets = new Map<string, Sparkline[]>()
    for (const sparkline of group.sparklines) {
      const location: SheetRange = { sheetId, range: { startRow: sparkline.row, endRow: sparkline.row, startColumn: sparkline.column, endColumn: sparkline.column } }
      const nextLocation = map(location)
      const nextSource = map(sparkline.source)
      if (!nextLocation || !nextSource) {
        changed = true
        continue
      }
      if (!same(location, nextLocation) || !same(sparkline.source, nextSource)) changed = true
      const list = buckets.get(nextLocation.sheetId) ?? []
      list.push({ row: nextLocation.range.startRow, column: nextLocation.range.startColumn, source: nextSource })
      buckets.set(nextLocation.sheetId, list)
    }
    // The date range follows too; a deleted one turns the date axis off.
    let dateAxis = group.dateAxis ?? null
    if (dateAxis) {
      const next = map(dateAxis)
      if (!next || !same(dateAxis, next)) changed = true
      dateAxis = next
    }
    for (const [target, sparklines] of buckets) {
      ;(out[target] ??= []).push({ ...group, id: target === sheetId ? group.id : `${group.id}-${target}`, sparklines, dateAxis })
    }
  }
  return changed ? out : null
}

/**
 * Where a reference goes in a cut-paste: a reference wholly inside the cut cells
 * moves with them (possibly to another sheet); anything else stays where it is.
 */
export function moveRangeRef(ref: SheetRange, fromSheet: string, from: CellRange, toSheet: string, to: CellRange): SheetRange | null {
  const inside = ref.sheetId === fromSheet && ref.range.startRow >= from.startRow && ref.range.endRow <= from.endRow
    && ref.range.startColumn >= from.startColumn && ref.range.endColumn <= from.endColumn
  if (inside) {
    const dr = to.startRow - from.startRow
    const dc = to.startColumn - from.startColumn
    return {
      sheetId: toSheet,
      range: { startRow: ref.range.startRow + dr, endRow: ref.range.endRow + dr, startColumn: ref.range.startColumn + dc, endColumn: ref.range.endColumn + dc },
    }
  }
  return ref
}
