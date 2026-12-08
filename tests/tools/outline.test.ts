import { describe, expect, it } from 'vitest'
import {
  type AxisOutline, autoOutline, canGroup, cleanOutline, emptyAxis, groupRange, groupsOf, insertIndices, insertInto, isCollapsed, levelAt, mapLevels,
  MAX_LEVEL, moveIndices, normalize, reconcile, removeFrom, removeIndices, type Run, setCollapsed, showLevel, ungroupRange,
} from '../../src/tools/outline/logic'

const axis = (levels: Run[], extra: Partial<AxisOutline> = {}): AxisOutline => ({ ...emptyAxis(), levels, ...extra })
const nobody = () => false

describe('levels', () => {
  it('grouping adds a level and nested groups stack', () => {
    let a = groupRange(emptyAxis(), 1, 8)
    a = groupRange(a, 2, 4)
    expect(a.levels).toEqual([[1, 1, 1], [2, 4, 2], [5, 8, 1]])
    expect(groupsOf(a.levels)).toEqual([{ level: 1, start: 1, end: 8 }, { level: 2, start: 2, end: 4 }])
    expect(levelAt(a.levels, 3)).toBe(2)
    expect(levelAt(a.levels, 0)).toBe(0)
    expect(levelAt(a.levels, 9)).toBe(0)
  })

  it('overlapping groups behave like Excel: the overlap is one level deeper', () => {
    const a = groupRange(groupRange(emptyAxis(), 2, 5), 4, 8)
    expect(a.levels).toEqual([[2, 3, 1], [4, 5, 2], [6, 8, 1]])
    expect(groupsOf(a.levels)).toEqual([{ level: 1, start: 2, end: 8 }, { level: 2, start: 4, end: 5 }])
  })

  it('ungrouping removes one level and may split a group', () => {
    const a = ungroupRange(groupRange(emptyAxis(), 1, 8), 4, 5)
    expect(a.levels).toEqual([[1, 3, 1], [6, 8, 1]])
    expect(groupsOf(a.levels).length).toBe(2)
    expect(ungroupRange(a, 0, 20).levels).toEqual([])
  })

  it('stops at eight levels', () => {
    let a = emptyAxis()
    for (let i = 0; i < 12; i++) a = groupRange(a, 0, 3)
    expect(a.levels).toEqual([[0, 3, MAX_LEVEL]])
    expect(canGroup(a, 0, 3)).toBe(false)
    expect(canGroup(a, 0, 4)).toBe(true)
    expect(groupsOf(a.levels).length).toBe(8)
  })

  it('adjacent groups of the same level merge, as in Excel', () => {
    const a = groupRange(groupRange(emptyAxis(), 1, 2), 3, 4)
    expect(groupsOf(a.levels)).toEqual([{ level: 1, start: 1, end: 4 }])
  })

  it('normalises run lists', () => {
    expect(normalize([[5, 6, 1], [1, 2, 1], [3, 4, 1], [8, 9, 0], [7, 7, 2]])).toEqual([[1, 6, 1], [7, 7, 2]])
    expect(mapLevels([[2, 3, 1]], 0, 5, (level) => level + 1)).toEqual([[0, 1, 1], [2, 3, 2], [4, 5, 1]])
  })
})

describe('collapsing', () => {
  const nested = axis([[1, 1, 1], [2, 4, 2], [5, 8, 1]])
  const outer = { level: 1, start: 1, end: 8 }
  const inner = { level: 2, start: 2, end: 4 }

  it('hides the rows of a collapsed group and shows them again', () => {
    const collapsed = setCollapsed(nested, inner, true, nobody)
    expect(collapsed.hide).toEqual([[2, 4]])
    expect(collapsed.show).toEqual([])
    expect(isCollapsed(collapsed.axis, inner)).toBe(true)
    const expanded = setCollapsed(collapsed.axis, inner, false, nobody)
    expect(expanded.show).toEqual([[2, 4]])
    expect(expanded.axis.hidden).toEqual([])
    expect(expanded.axis.collapsed).toEqual([])
  })

  it('does not reveal rows the user hid by hand', () => {
    const byHand = (i: number) => i === 3
    const collapsed = setCollapsed(nested, inner, true, byHand)
    expect(collapsed.hide).toEqual([[2, 2], [4, 4]])
    const expanded = setCollapsed(collapsed.axis, inner, false, byHand)
    expect(expanded.show).toEqual([[2, 2], [4, 4]])
  })

  it('keeps an inner group hidden while its parent is collapsed', () => {
    const both = setCollapsed(setCollapsed(nested, inner, true, nobody).axis, outer, true, nobody)
    expect(both.hide).toEqual([[1, 1], [5, 8]])
    expect(both.axis.hidden).toEqual([[1, 8, 1]])
    // Expanding the parent leaves the inner group's rows hidden.
    const parentOpen = setCollapsed(both.axis, outer, false, nobody)
    expect(parentOpen.show).toEqual([[1, 1], [5, 8]])
    expect(parentOpen.axis.hidden).toEqual([[2, 4, 1]])
    // Expanding the inner group under a collapsed parent shows nothing yet.
    const innerOpen = setCollapsed(both.axis, inner, false, nobody)
    expect(innerOpen.show).toEqual([])
    expect(innerOpen.axis.hidden).toEqual([[1, 8, 1]])
  })

  it('level buttons collapse every group at that depth or deeper', () => {
    const one = showLevel(nested, 1, nobody)
    expect(one.hide).toEqual([[1, 8]])
    const two = showLevel(one.axis, 2, nobody)
    expect(two.show).toEqual([[1, 1], [5, 8]])
    expect(two.axis.collapsed).toEqual([[2, 2]])
    const three = showLevel(two.axis, 3, nobody)
    expect(three.show).toEqual([[2, 4]])
    expect(three.axis.collapsed).toEqual([])
  })

  it('ungrouping a collapsed group shows its rows', () => {
    const collapsed = setCollapsed(nested, inner, true, nobody).axis
    const flattened = ungroupRange(collapsed, 2, 4)
    const result = reconcile(flattened, nobody)
    expect(result.show).toEqual([[2, 4]])
    expect(result.axis.collapsed).toEqual([])
    expect(result.axis.hidden).toEqual([])
  })
})

describe('following inserted, deleted and moved rows', () => {
  it('shifts and grows groups on insert', () => {
    expect(insertInto([[2, 5, 1]], 0, 2)).toEqual([[4, 7, 1]])
    expect(insertInto([[2, 5, 1]], 3, 2)).toEqual([[2, 7, 1]])
    expect(insertInto([[2, 5, 1]], 6, 2)).toEqual([[2, 5, 1]])
    // Inserting at a group's first row pushes the group down instead of growing it.
    expect(insertInto([[2, 5, 1]], 2, 1)).toEqual([[3, 6, 1]])
    expect(insertInto([[2, 5, 1]], 3, 2, false)).toEqual([[2, 2, 1], [5, 7, 1]])
  })

  it('shrinks and drops groups on delete', () => {
    expect(removeFrom([[2, 5, 1]], 0, 2)).toEqual([[0, 3, 1]])
    expect(removeFrom([[2, 5, 1]], 3, 2)).toEqual([[2, 3, 1]])
    expect(removeFrom([[2, 5, 1]], 1, 3)).toEqual([[1, 2, 1]])
    expect(removeFrom([[2, 5, 1]], 4, 9)).toEqual([[2, 3, 1]])
    expect(removeFrom([[2, 5, 1]], 2, 4)).toEqual([])
    expect(removeFrom([[2, 5, 1]], 8, 1)).toEqual([[2, 5, 1]])
  })

  it('carries collapsed state and hidden rows along', () => {
    const start = setCollapsed(axis([[2, 4, 1]]), { level: 1, start: 2, end: 4 }, true, nobody).axis
    const inserted = insertIndices(start, 0, 3)
    expect(inserted.levels).toEqual([[5, 7, 1]])
    expect(inserted.collapsed).toEqual([[1, 5]])
    expect(inserted.hidden).toEqual([[5, 7, 1]])
    const removed = removeIndices(inserted, 0, 3)
    expect(removed).toEqual(start)
    // A row inserted inside a collapsed group joins the group but is not hidden by it.
    const inside = insertIndices(start, 3, 1)
    expect(inside.levels).toEqual([[2, 5, 1]])
    expect(inside.hidden).toEqual([[2, 2, 1], [4, 5, 1]])
    // Deleting the whole group forgets that it was collapsed.
    expect(removeIndices(start, 2, 3)).toEqual({ ...emptyAxis() })
  })

  it('moves levels with their rows', () => {
    const start = axis([[2, 3, 1]])
    expect(moveIndices(start, 2, 2, 6).levels).toEqual([[4, 5, 1]])
    expect(moveIndices(start, 2, 2, 0).levels).toEqual([[0, 1, 1]])
    // Moving ungrouped rows into the middle of a group splits it.
    expect(moveIndices(axis([[2, 5, 1]]), 8, 1, 4).levels).toEqual([[2, 3, 1], [5, 6, 1]])
    expect(moveIndices(start, 2, 2, 3)).toBe(start)
  })
})

describe('autoOutline', () => {
  it('groups the rows a SUM below them adds up, nesting subtotals inside a grand total', () => {
    const formulas: (string | null)[][] = [
      [null, null],
      [null, null],
      [null, null],
      [null, '=SUM(B2:B3)'],
      [null, null],
      [null, null],
      [null, '=SUBTOTAL(9,B5:B6)'],
      [null, '=SUM(B2:B7)'],
    ]
    const result = autoOutline(formulas)
    expect(result.rows).toEqual([[1, 2, 2], [3, 3, 1], [4, 5, 2], [6, 6, 1]])
    expect(result.columns).toEqual([])
    expect(result.rowsSummaryAfter).toBe(true)
  })

  it('groups columns from formulas to their right and honours the origin', () => {
    const result = autoOutline([[null, null, null, '=SUM($B$3:$D$3)']], { row: 2, column: 1 })
    expect(result.columns).toEqual([[1, 3, 1]])
    expect(result.rows).toEqual([])
  })

  it('detects summaries above their detail', () => {
    const result = autoOutline([['=sum(a2:a4)'], [null], [null], [null]])
    expect(result.rows).toEqual([[1, 3, 1]])
    expect(result.rowsSummaryAfter).toBe(false)
  })

  it('ignores other sheets, single cells, unrelated ranges and non-aggregates', () => {
    const formulas = [[null, null, '=SUM(Sheet2!A1:A5)'], [null, null, '=A1+B1'], [null, null, '=VLOOKUP(A1,A1:B2,2)'], ['=SUM(E10:F12)', null, '=SUM(A1,B1)']]
    expect(autoOutline(formulas)).toEqual({ rows: [], columns: [], rowsSummaryAfter: true, columnsSummaryAfter: true })
  })
})

describe('cleanOutline', () => {
  it('repairs malformed saved data', () => {
    const cleaned = cleanOutline({ rows: { levels: [[3, 4, 2], [1, 2, 99], 'x', [5, 5]], collapsed: [[1, 1], 'bad'], hidden: null, summaryAfter: false } })
    expect(cleaned.rows.levels).toEqual([[1, 2, 8], [3, 4, 2]])
    expect(cleaned.rows.collapsed).toEqual([[1, 1]])
    expect(cleaned.rows.hidden).toEqual([])
    expect(cleaned.rows.summaryAfter).toBe(false)
    expect(cleaned.columns).toEqual(emptyAxis())
    expect(cleanOutline(null)).toEqual({ rows: emptyAxis(), columns: emptyAxis() })
  })
})
