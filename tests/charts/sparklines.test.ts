import { describe, expect, it } from 'vitest'
import { axisBounds, dateFractions, emphasis, extent, layoutSparkline, PADDING, prepareValues, ptToPx } from '../../src/charts/sparklines/layout'
import {
  clearCells, createGroup, groupCells, planSparklines, readState, sparklineAt, ungroupCells,
} from '../../src/charts/sparklines/model'
import { mapGroups, moveRangeRef } from '../../src/charts/sparklines/transform'

const box = { x: 100, y: 50, width: 104, height: 24 }
const r = (startRow: number, endRow: number, startColumn: number, endColumn: number) => ({ startRow, endRow, startColumn, endColumn })
const group = (extra = {}) => createGroup({ id: 'g', sparklines: [{ row: 0, column: 5, source: { sheetId: 's', range: r(0, 0, 0, 4) } }], ...extra })

describe('sparkline values and bounds', () => {
  it('turns empty cells into zero only when asked', () => {
    expect(prepareValues([1, null, 3], 'zero')).toEqual([1, 0, 3])
    expect(prepareValues([1, null, 3], 'gap')).toEqual([1, null, 3])
  })
  it('finds the extent and ignores gaps', () => {
    expect(extent([null, 4, -2, 9, null])).toEqual({ min: -2, max: 9 })
    expect(extent([null])).toBeNull()
  })
  it('picks each axis end by its own rule', () => {
    const own = { min: 2, max: 8 }
    const shared = { min: -5, max: 20 }
    expect(axisBounds({ minAxis: 'individual', maxAxis: 'individual', manualMin: null, manualMax: null }, own, shared)).toEqual(own)
    expect(axisBounds({ minAxis: 'group', maxAxis: 'individual', manualMin: null, manualMax: null }, own, shared)).toEqual({ min: -5, max: 8 })
    expect(axisBounds({ minAxis: 'custom', maxAxis: 'group', manualMin: 0, manualMax: null }, own, shared)).toEqual({ min: 0, max: 20 })
    expect(axisBounds({ minAxis: 'individual', maxAxis: 'individual', manualMin: null, manualMax: null }, null, shared)).toBeNull()
  })
  it('converts points to pixels', () => {
    expect(ptToPx(0.75)).toBe(1)
  })
})

describe('sparkline date axis', () => {
  const dated = (extra = {}) => group({ dateAxis: { sheetId: 's', range: r(1, 1, 0, 3) }, ...extra })
  it('turns dates into positions from 0 to 1, leaving out points without a date', () => {
    expect(dateFractions([45000, 45001, 45010], 3)).toEqual([0, 0.1, 1])
    expect(dateFractions([45000, null, 45010], 3)).toEqual([0, null, 1])
    expect(dateFractions([45000, 45000], 2)).toBeNull()
    expect(dateFractions([45000], 2)).toBeNull()
    expect(dateFractions(null, 2)).toBeNull()
  })
  it('spaces line points by date, right-to-left too, and drops undated points', () => {
    const inner = { x: box.x + PADDING, width: box.width - 2 * PADDING }
    const xs = layoutSparkline([1, 2, 3, 4], dated(), box, { min: 1, max: 4 }, [0, 1, 2, 10]).lines[0].map(([x]) => x)
    expect(xs).toEqual([inner.x, inner.x + inner.width / 10, inner.x + inner.width / 5, inner.x + inner.width])
    const rtl = layoutSparkline([1, 2, 3, 4], dated({ rightToLeft: true }), box, { min: 1, max: 4 }, [0, 1, 2, 10]).lines[0].map(([x]) => x)
    expect(rtl[0]).toBeCloseTo(inner.x + inner.width)
    expect(rtl[3]).toBeCloseTo(inner.x)
    expect(layoutSparkline([1, 2, 3, 4], dated(), box, { min: 1, max: 4 }, [0, null, 2, 10]).lines[0]).toHaveLength(3)
    // Without dates (or without a date axis) the spacing stays even.
    const even = layoutSparkline([1, 2, 3, 4], group(), box, { min: 1, max: 4 }, [0, 1, 2, 10]).lines[0].map(([x]) => x)
    expect(even[1] - even[0]).toBeCloseTo(even[2] - even[1])
  })
  it('places columns by date inside the box', () => {
    const bars = layoutSparkline([1, 2, 3], dated({ type: 'column' }), box, { min: 0, max: 3 }, [0, 9, 10]).bars
    const slot = (box.width - 2 * PADDING) / 3
    expect(bars[0].x + bars[0].width / 2).toBeCloseTo(box.x + PADDING + slot / 2)
    expect(bars[2].x + bars[2].width / 2).toBeCloseTo(box.x + box.width - PADDING - slot / 2)
    expect(bars[1].x).toBeGreaterThan(bars[0].x + (bars[2].x - bars[0].x) * 0.8)
  })
  it('keeps the date range when rows are inserted and drops it when it is deleted', () => {
    const shift = (ref: { sheetId: string; range: ReturnType<typeof r> }) => ({ ...ref, range: { ...ref.range, startRow: ref.range.startRow + 1, endRow: ref.range.endRow + 1 } })
    const moved = mapGroups([dated()], 's', shift)!.s[0]
    expect(moved.dateAxis).toEqual({ sheetId: 's', range: r(2, 2, 0, 3) })
    const gone = mapGroups([dated()], 's', (ref) => (ref.range.startRow === 1 ? null : ref))!.s[0]
    expect(gone.dateAxis).toBeNull()
    expect(readState({ sheets: { s: [{ ...dated(), dateAxis: { sheetId: 's', range: r(1, 1, 0, 3) } }] } }).sheets.s[0].dateAxis).toEqual({ sheetId: 's', range: r(1, 1, 0, 3) })
    expect(readState({ sheets: { s: [{ ...dated(), dateAxis: 'A1:B1' }] } }).sheets.s[0].dateAxis).toBeNull()
  })
})

describe('sparkline geometry', () => {
  it('runs a line edge to edge, highest value at the top', () => {
    const shapes = layoutSparkline([0, 10, 5], group(), box, { min: 0, max: 10 })
    expect(shapes.lines).toHaveLength(1)
    const [p0, p1, p2] = shapes.lines[0]
    expect(p0[0]).toBe(box.x + PADDING)
    expect(p2[0]).toBe(box.x + box.width - PADDING)
    expect(p1[0]).toBe((p0[0] + p2[0]) / 2)
    expect(p0[1]).toBe(box.y + box.height - PADDING)
    expect(p1[1]).toBe(box.y + PADDING)
    expect(p2[1]).toBe(box.y + box.height / 2)
  })
  it('breaks the line at gaps and joins it when connecting', () => {
    expect(layoutSparkline([1, null, 3, 4], group(), box, { min: 1, max: 4 }).lines.map((l) => l.length)).toEqual([1, 2])
    expect(layoutSparkline([1, null, 3, 4], group({ emptyCells: 'span' }), box, { min: 1, max: 4 }).lines.map((l) => l.length)).toEqual([3])
    // Zero: the empty cell is a point at zero.
    const zero = layoutSparkline([1, null, 3], group({ emptyCells: 'zero' }), box, { min: 0, max: 3 })
    expect(zero.lines[0][1][1]).toBe(box.y + box.height - PADDING)
  })
  it('draws right to left when asked', () => {
    const ltr = layoutSparkline([0, 10], group(), box, { min: 0, max: 10 }).lines[0]
    const rtl = layoutSparkline([0, 10], group({ rightToLeft: true }), box, { min: 0, max: 10 }).lines[0]
    expect(rtl[0][0]).toBe(ltr[1][0])
    expect(rtl[0][1]).toBe(ltr[0][1])
  })
  it('centres a flat series', () => {
    const shapes = layoutSparkline([5, 5, 5], group(), box, { min: 5, max: 5 })
    expect(shapes.lines[0].every(([, y]) => y === box.y + box.height / 2)).toBe(true)
  })
  it('grows columns from zero and keeps a pixel for the smallest', () => {
    const shapes = layoutSparkline([-5, 0, 10], group({ type: 'column' }), box, { min: -5, max: 10 })
    const zeroY = box.y + PADDING + (box.height - 2 * PADDING) * (10 / 15)
    expect(shapes.bars).toHaveLength(3)
    expect(shapes.bars[0].y).toBeCloseTo(zeroY)
    expect(shapes.bars[0].height).toBeCloseTo((box.height - 2 * PADDING) * (5 / 15))
    expect(shapes.bars[1].height).toBe(1)
    expect(shapes.bars[2].y + shapes.bars[2].height).toBeCloseTo(zeroY)
    // Slots are equal and bars stay inside them.
    const slot = (box.width - 2 * PADDING) / 3
    expect(shapes.bars[1].x + shapes.bars[1].width / 2).toBeCloseTo(box.x + PADDING + slot * 1.5)
    expect(shapes.bars[0].width).toBeLessThan(slot)
  })
  it('draws positive columns from the bottom when the axis starts above zero', () => {
    const shapes = layoutSparkline([2, 4], group({ type: 'column' }), box, { min: 2, max: 4 })
    expect(shapes.bars[0].y + shapes.bars[0].height).toBe(box.y + box.height - PADDING)
    expect(shapes.bars[1].y).toBe(box.y + PADDING)
  })
  it('makes win/loss bars half height either side of the middle, and nothing for zero', () => {
    const shapes = layoutSparkline([3, -1, 0, 100], group({ type: 'winloss', negative: true, axis: true }), box, null)
    expect(shapes.bars).toHaveLength(3)
    const mid = box.y + box.height / 2
    expect(shapes.bars[0].y + shapes.bars[0].height).toBe(mid)
    expect(shapes.bars[1].y).toBe(mid)
    expect(shapes.bars[0].height).toBe(shapes.bars[2].height)
    expect(shapes.bars[1].color).toBe(group().colors.negative)
    expect(shapes.axisY).toBe(mid)
  })
  it('places the axis at zero only when zero is in range', () => {
    expect(layoutSparkline([-1, 1], group({ axis: true }), box, { min: -1, max: 1 }).axisY).toBe(box.y + box.height / 2)
    expect(layoutSparkline([1, 2], group({ axis: true }), box, { min: 1, max: 2 }).axisY).toBeNull()
  })
  it('colours high, low, first, last and negative points, extremes winning', () => {
    const g = group({ high: true, low: true, first: true, last: true, negative: true })
    const c = g.colors
    expect(emphasis([-2, 5, -9, 1], g, c)).toEqual([c.first, c.high, c.low, c.last])
    expect(emphasis([1, -1, 3], { ...g, high: false, low: false, first: false, last: false }, c)).toEqual([null, c.negative, null])
    const markers = layoutSparkline([1, 2, 3], group({ markers: true }), box, { min: 1, max: 3 })
    expect(markers.markers).toHaveLength(3)
    // Markers sit on the line points, which leave room for their radius.
    expect(markers.markers[0].x).toBe(markers.lines[0][0][0])
    expect(markers.markers[0].x - markers.markerRadius).toBeGreaterThanOrEqual(box.x)
  })
  it('draws nothing in a cell too small', () => {
    const shapes = layoutSparkline([1, 2], group(), { x: 0, y: 0, width: 3, height: 3 }, { min: 1, max: 2 })
    expect(shapes.lines).toEqual([])
  })
})

describe('sparkline groups', () => {
  it('cuts a block of data into one sparkline per row or column', () => {
    const rows = planSparklines('s', r(1, 3, 1, 12), r(1, 3, 13, 13))
    expect(Array.isArray(rows) && rows.map((s) => [s.row, s.column, s.source.range.startRow, s.source.range.startColumn, s.source.range.endColumn])).toEqual([
      [1, 13, 1, 1, 12], [2, 13, 2, 1, 12], [3, 13, 3, 1, 12],
    ])
    const columns = planSparklines('s', r(1, 12, 1, 3), r(13, 13, 1, 3))
    expect(Array.isArray(columns) && columns.map((s) => [s.row, s.column, s.source.range.startColumn, s.source.range.endRow])).toEqual([
      [13, 1, 1, 12], [13, 2, 2, 12], [13, 3, 3, 12],
    ])
    expect(planSparklines('s', r(0, 2, 0, 2), r(0, 1, 5, 6))).toMatch(/single row or a single column/)
    expect(planSparklines('s', r(0, 2, 0, 2), r(0, 0, 5, 5))).toMatch(/single row or a single column/)
    expect(planSparklines('s', r(0, 2, 0, 5), r(0, 3, 9, 9))).toMatch(/does not match/)
  })
  it('clears, ungroups and groups by cells', () => {
    const plan = planSparklines('s', r(0, 2, 0, 4), r(0, 2, 5, 5))
    if (typeof plan === 'string') throw new Error(plan)
    const groups = [createGroup({ id: 'a', sparklines: plan, high: true })]
    expect(clearCells(groups, r(1, 1, 5, 5))[0].sparklines.map((s) => s.row)).toEqual([0, 2])
    expect(clearCells(groups, r(0, 9, 0, 9))).toEqual([])
    const split = ungroupCells(groups, r(0, 2, 5, 5))
    expect(split).toHaveLength(3)
    expect(split.every((g) => g.high && g.sparklines.length === 1)).toBe(true)
    const joined = groupCells(split, r(0, 2, 5, 5))
    expect(joined).toHaveLength(1)
    expect(joined[0].sparklines).toHaveLength(3)
    expect(sparklineAt(joined, 2, 5)?.index).toBeGreaterThanOrEqual(0)
    expect(sparklineAt(joined, 3, 5)).toBeNull()
  })
  it('reads stored state tolerantly', () => {
    const state = readState({
      version: 1,
      sheets: {
        s1: [
          { id: 'x', type: 'column', colors: { series: '#FF0000', low: 'red' }, lineWeight: -1, sparklines: [{ row: 1, column: 2, source: { sheetId: 's1', range: r(1, 1, 3, 9) } }, { row: 'bad' }] },
          { id: 'empty', sparklines: [] },
        ],
        s2: 'nonsense',
      },
    })
    expect(Object.keys(state.sheets)).toEqual(['s1'])
    const [g] = state.sheets.s1
    expect(g.type).toBe('column')
    expect(g.colors.series).toBe('#ff0000')
    expect(g.colors.low).toBe(createGroup({ id: '', sparklines: [] }).colors.low)
    expect(g.lineWeight).toBeGreaterThan(0)
    expect(g.sparklines).toHaveLength(1)
    expect(readState(null).sheets).toEqual({})
  })
})

describe('sparklines following cells', () => {
  const plan = planSparklines('s', r(0, 2, 0, 4), r(0, 2, 5, 5)) as ReturnType<typeof planSparklines> & object[]
  const groups = [createGroup({ id: 'a', sparklines: plan as never })]
  const shiftRows = (at: number, count: number) => (ref: { sheetId: string; range: ReturnType<typeof r> }) => {
    if (ref.sheetId !== 's') return ref
    const move = (n: number) => (n >= at ? n + count : n)
    return { sheetId: ref.sheetId, range: { ...ref.range, startRow: move(ref.range.startRow), endRow: move(ref.range.endRow) } }
  }
  it('moves location and source together', () => {
    const next = mapGroups(groups, 's', shiftRows(1, 2))
    expect(next?.s[0].sparklines.map((s) => [s.row, s.source.range.startRow])).toEqual([[0, 0], [3, 3], [4, 4]])
    expect(mapGroups(groups, 's', (ref) => ref)).toBeNull()
  })
  it('drops sparklines whose cell is deleted', () => {
    const next = mapGroups(groups, 's', (ref) => (ref.range.startRow === 1 && ref.range.endRow === 1 ? null : ref))
    expect(next?.s[0].sparklines.map((s) => s.row)).toEqual([0, 2])
  })
  it('carries cut-pasted sparklines to their new place', () => {
    const moved = moveRangeRef({ sheetId: 's', range: r(2, 2, 5, 5) }, 's', r(0, 5, 5, 5), 't', r(10, 15, 1, 1))
    expect(moved).toEqual({ sheetId: 't', range: r(12, 12, 1, 1) })
    expect(moveRangeRef({ sheetId: 's', range: r(2, 2, 0, 4) }, 's', r(0, 5, 5, 5), 's', r(10, 15, 1, 1))).toEqual({ sheetId: 's', range: r(2, 2, 0, 4) })
    const next = mapGroups(groups, 's', (ref) => moveRangeRef(ref, 's', r(0, 2, 5, 5), 't', r(0, 2, 7, 7)))
    expect(next?.t[0].sparklines.map((s) => [s.row, s.column])).toEqual([[0, 7], [1, 7], [2, 7]])
    expect(next?.s).toEqual([])
  })
})
