/**
 * Print settings follow the sheet: print areas, print titles (`$1:$2`, `$A:$B`) and manual
 * page breaks move with inserted, deleted and moved rows and columns (src/refs/mover.ts),
 * in the same undo step (wired in store.ts). An area or title whose cells are all deleted
 * is dropped, as is a break on a deleted row or column. Pure.
 */
import { hasRefError, moveCell, moveFormulaAll, type MoverContext, type RefChange } from '../refs/mover'
import type { PrintSettings } from '../io/xlsx/print'

/** A sheet's settings after the changes (the same object when nothing moves). */
export function movePrintSettings(settings: PrintSettings, sheetId: string, changes: readonly RefChange[], ctx: MoverContext): PrintSettings {
  const move = (ref: string) => moveFormulaAll(ref, changes, { ...ctx, homeSheetId: sheetId })
  let next = settings
  if (settings.printArea?.length) {
    const areas = settings.printArea.map(move)
    if (areas.some((area, i) => area !== settings.printArea![i])) {
      const kept = areas.filter((area) => !hasRefError(area))
      next = { ...next, printArea: kept }
      if (!kept.length) delete next.printArea
    }
  }
  if (settings.printTitles) {
    const titles: NonNullable<PrintSettings['printTitles']> = {}
    for (const key of ['rows', 'columns'] as const) {
      const ref = settings.printTitles[key]
      if (!ref) continue
      const moved = move(ref)
      if (!hasRefError(moved)) titles[key] = moved
    }
    if (JSON.stringify(titles) !== JSON.stringify(settings.printTitles)) {
      next = { ...next, printTitles: titles }
      if (!titles.rows && !titles.columns) delete next.printTitles
    }
  }
  const breaks = (list: number[] | undefined, axis: 'row' | 'column'): number[] | undefined => {
    if (!list?.length) return list
    const out: number[] = []
    for (const after of list) {
      let cell: { row: number; column: number } | null = axis === 'row' ? { row: after - 1, column: 0 } : { row: 0, column: after - 1 }
      for (const change of changes) {
        if (!cell) break
        const moved = moveCell(cell, sheetId, change)
        if (moved === null) cell = null
        else if (moved) cell = moved
      }
      if (cell) out.push((axis === 'row' ? cell.row : cell.column) + 1)
    }
    return out.length === list.length && out.every((n, i) => n === list[i]) ? list : out
  }
  const rowBreaks = breaks(settings.rowBreaks, 'row')
  const colBreaks = breaks(settings.colBreaks, 'column')
  if (rowBreaks !== settings.rowBreaks) next = { ...next, rowBreaks: rowBreaks ?? [] }
  if (colBreaks !== settings.colBreaks) next = { ...next, colBreaks: colBreaks ?? [] }
  return next
}
