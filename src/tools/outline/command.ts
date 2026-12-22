import type { Rect } from '../shared/cells'
import { type RangeInput, requireTarget, resolveRange, type ToolContext } from '../shared/context'
import { fail, isRawHidden, readFormulas, setHidden, type Target, transaction, usedBounds } from '../shared/sheet'
import {
  type AxisOutline, autoOutline, canGroup, emptyOutline, type Group, groupRange, groupsOf, isCollapsed, levelAt, mapLevels, maxLevel, reconcile,
  type Run, setCollapsed, type SheetOutline, showLevel, ungroupRange, type VisibilityChange,
} from './logic'

export type Axis = 'rows' | 'columns'

const unit = (axis: Axis) => (axis === 'rows' ? 'row' : 'column') as 'row' | 'column'

export function outlineOf(context: ToolContext, target: Target): SheetOutline {
  return context.state.outline(target.unitId, target.subUnitId) ?? emptyOutline()
}

/** Rows unless whole columns are selected, which is how Excel decides without asking. */
function axisOfSelection(context: ToolContext, target: Target, rect: Rect): Axis {
  const type = context.engine.univerAPI.getActiveWorkbook()?.getActiveRange()?.getRange().rangeType
  if (type === 2) return 'columns'
  if (type === 1) return 'rows'
  const wholeColumns = rect.startRow === 0 && rect.endRow >= target.sheet.getRowCount() - 1
  return wholeColumns ? 'columns' : 'rows'
}

function span(axis: Axis, rect: Rect): [number, number] {
  return axis === 'rows' ? [rect.startRow, rect.endRow] : [rect.startColumn, rect.endColumn]
}

/**
 * Stores a new outline and applies the visibility changes that go with it, as
 * one undoable step. Rows are shown before others are hidden so that the two
 * mutations never overlap.
 */
async function commit(context: ToolContext, target: Target, outline: SheetOutline, changes: Partial<Record<Axis, VisibilityChange>>): Promise<void> {
  await transaction(context.engine, target.unitId, () => {
    for (const axis of ['rows', 'columns'] as const) {
      const change = changes[axis]
      if (!change) continue
      setHidden(context.engine, target, unit(axis), change.show, false)
      setHidden(context.engine, target, unit(axis), change.hide, true)
    }
    context.state.set(target, 'outline', outline)
  })
}

function hiddenTest(target: Target, axis: Axis): (index: number) => boolean {
  return (index) => isRawHidden(target.sheet, unit(axis), index)
}

/** Replaces one axis of the outline, dropping collapsed groups that no longer exist and showing what they hid. */
async function replaceAxis(context: ToolContext, target: Target, axis: Axis, next: AxisOutline): Promise<void> {
  const change = reconcile(next, hiddenTest(target, axis))
  await commit(context, target, { ...outlineOf(context, target), [axis]: change.axis }, { [axis]: change })
}

export interface GroupRequest {
  axis?: Axis
  range?: RangeInput
}

export async function groupSelection(context: ToolContext, request: GroupRequest = {}): Promise<{ axis: Axis; start: number; end: number }> {
  const { target, rect } = resolveRange(context, request.range, { expand: false })
  const axis = request.axis ?? axisOfSelection(context, target, rect)
  const [start, end] = span(axis, rect)
  const current = outlineOf(context, target)[axis]
  if (!canGroup(current, start, end)) fail('These cells are already grouped eight levels deep, which is the most an outline can hold.')
  await replaceAxis(context, target, axis, groupRange(current, start, end))
  return { axis, start, end }
}

export async function ungroupSelection(context: ToolContext, request: GroupRequest = {}): Promise<{ axis: Axis; start: number; end: number }> {
  const { target, rect } = resolveRange(context, request.range, { expand: false })
  const axis = request.axis ?? axisOfSelection(context, target, rect)
  const [start, end] = span(axis, rect)
  const current = outlineOf(context, target)[axis]
  let grouped = false
  for (const [s, e] of current.levels) if (s <= end && e >= start) grouped = true
  if (!grouped) fail(`The selected ${axis} are not grouped.`)
  await replaceAxis(context, target, axis, ungroupRange(current, start, end))
  return { axis, start, end }
}

export async function clearOutline(context: ToolContext): Promise<void> {
  const target = requireTarget(context)
  const outline = outlineOf(context, target)
  const rows = reconcile({ ...outline.rows, levels: [] }, hiddenTest(target, 'rows'))
  const columns = reconcile({ ...outline.columns, levels: [] }, hiddenTest(target, 'columns'))
  await commit(context, target, { rows: rows.axis, columns: columns.axis }, { rows, columns })
}

export async function autoOutlineSheet(context: ToolContext): Promise<{ rows: number; columns: number }> {
  const target = requireTarget(context)
  const used = usedBounds(target.sheet)
  const formulas = readFormulas(context.engine, target, { startRow: 0, startColumn: 0, endRow: used.endRow, endColumn: used.endColumn })
  const found = autoOutline(formulas)
  if (!found.rows.length && !found.columns.length) fail('No outline could be made: the sheet has no summary formulas such as =SUM(B2:B9) next to the cells they add up.')
  const outline = outlineOf(context, target)
  const rows = reconcile({ ...outline.rows, levels: found.rows, summaryAfter: found.rowsSummaryAfter }, hiddenTest(target, 'rows'))
  const columns = reconcile({ ...outline.columns, levels: found.columns, summaryAfter: found.columnsSummaryAfter }, hiddenTest(target, 'columns'))
  await commit(context, target, { rows: rows.axis, columns: columns.axis }, { rows, columns })
  return { rows: groupsOf(found.rows).length, columns: groupsOf(found.columns).length }
}

/** Collapses or expands one group. `at` is any index inside the group and `level` its depth (the innermost group by default). */
export async function setGroupCollapsed(context: ToolContext, axis: Axis, at: number, collapse: boolean, level?: number): Promise<void> {
  const target = requireTarget(context)
  const outline = outlineOf(context, target)
  const depth = level ?? levelAt(outline[axis].levels, at)
  const group = groupsOf(outline[axis].levels).find((g: Group) => g.level === depth && g.start <= at && g.end >= at) ?? fail('There is no group there.')
  if (isCollapsed(outline[axis], group) === collapse) return
  const change = setCollapsed(outline[axis], group, collapse, hiddenTest(target, axis))
  await commit(context, target, { ...outline, [axis]: change.axis }, { [axis]: change })
}

/**
 * Show Detail / Hide Detail for the selection: Hide collapses the innermost open group the
 * selected rows are in (or, from a summary row, the group beside it); Show expands the outermost
 * collapsed group there. Rows first, then columns.
 */
export async function setDetail(context: ToolContext, show: boolean): Promise<void> {
  const { target, rect } = resolveRange(context, undefined, { expand: false })
  const outline = outlineOf(context, target)
  for (const axis of ['rows', 'columns'] as const) {
    const [start, end] = span(axis, rect)
    const groups = groupsOf(outline[axis].levels).filter((g: Group) => isCollapsed(outline[axis], g) === show)
    const inside = groups.filter((g) => g.start <= end && g.end >= start)
    // A summary row sits just outside its group (below or above it).
    const near = inside.length ? inside : groups.filter((g) => g.start <= end + 1 && g.end >= start - 1)
    if (!near.length) continue
    const group = near.reduce((best, g) => ((show ? g.level < best.level : g.level > best.level) ? g : best))
    const change = setCollapsed(outline[axis], group, !show, hiddenTest(target, axis))
    await commit(context, target, { ...outline, [axis]: change.axis }, { [axis]: change })
    return
  }
  fail(show ? 'There is no collapsed group at the selected cells.' : 'The selected cells are not in a group. Group rows or columns first (Data › Group).')
}

/** The numbered level buttons: show everything above `level`, collapse the rest. */
export async function showOutlineLevel(context: ToolContext, axis: Axis, level: number): Promise<void> {
  const target = requireTarget(context)
  const outline = outlineOf(context, target)
  if (!outline[axis].levels.length) return
  const change = showLevel(outline[axis], Math.max(1, Math.min(level, maxLevel(outline[axis].levels) + 1)), hiddenTest(target, axis))
  await commit(context, target, { ...outline, [axis]: change.axis }, { [axis]: change })
}

/**
 * Sets the row levels of a block outright (used by Subtotal and Consolidate,
 * which build an outline for the rows they wrote). Must run inside a transaction.
 */
export function setRowLevels(context: ToolContext, target: Target, start: number, end: number, levels: Run[], summaryAfter: boolean): void {
  const outline = outlineOf(context, target)
  let runs = mapLevels(outline.rows.levels, start, end, () => 0)
  for (const [s, e, level] of levels) runs = mapLevels(runs, start + s, start + e, () => level)
  const change = reconcile({ ...outline.rows, levels: runs, summaryAfter }, hiddenTest(target, 'rows'))
  setHidden(context.engine, target, 'row', change.show, false)
  setHidden(context.engine, target, 'row', change.hide, true)
  context.state.set(target, 'outline', { ...outline, rows: change.axis })
}
