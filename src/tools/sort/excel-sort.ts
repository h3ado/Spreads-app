/**
 * Sort A to Z and Z to A as Excel does them. Univer sorts exactly the cells selected: one cell gave an
 * error, one column of a table was sorted without its rows, and a header row was sorted into the data.
 * Here one cell sorts the block around it by its column, one column of a wider block asks whether to
 * take the rest along, and a header row stays on top.
 */
import { activeTarget, type Engine, guessHeaders, selectionOf, type Target } from '../shared/sheet'
import type { Rect } from '../shared/cells'

interface Location { range: Rect; unitId: string; subUnitId: string; colIndex: number }

/** What the sort service is asked to detect: true takes the block around the selection, undefined asks, false neither. */
export function extendFor(target: Target, selection: Rect): boolean | undefined {
  const { startRow, endRow, startColumn, endColumn } = selection
  if (startColumn !== endColumn) return false
  if (startRow === endRow) return true
  const last = Math.min(endRow, target.sheet.getCellMatrix().getDataRange().endRow)
  for (const column of [startColumn - 1, startColumn + 1]) {
    if (column < 0 || column >= target.sheet.getColumnCount()) continue
    for (let row = startRow; row <= last; row++) {
      const value = target.sheet.getCellRaw(row, column)?.v
      if (value !== undefined && value !== null && value !== '') return undefined
    }
  }
  return false
}

/** The block without its header row, when it has one. */
export function withoutHeader(target: Target, location: Location): Location {
  const { range } = location
  return guessHeaders(target, range) ? { ...location, range: { ...range, startRow: range.startRow + 1 } } : location
}

/** The part of Univer's sort service (SheetsSortUIService, which it does not export) used here. */
interface SortService {
  triggerSortDirectly(ascending: boolean, extend: boolean | undefined, location?: Location): Promise<boolean>
  _detectSortLocation(extend: boolean | undefined): Promise<Location | null>
}

/** Excel's words for the question ("Extend range sorting or keep range sorting?" in Univer). */
const WORDING = {
  'sheets-sort-ui': { dialog: {
    'sort-reminder': 'Sort Warning',
    'sort-reminder-desc': 'There is data next to your selection. If you sort only the selection, it no longer matches the cells beside it.',
    'sort-reminder-ext': 'Expand the selection',
    'sort-reminder-no': 'Continue with the current selection',
    confirm: 'OK',
  } },
}

export async function sortAsExcel(engine: Engine, service: SortService, ascending: boolean): Promise<boolean> {
  const target = activeTarget(engine)
  const selection = selectionOf(engine)
  if (!target || !selection) return false
  engine.univerAPI.loadLocales('enUS', WORDING)
  const location = await service._detectSortLocation(extendFor(target, selection))
  return location ? service.triggerSortDirectly(ascending, false, withoutHeader(target, location)) : false
}
