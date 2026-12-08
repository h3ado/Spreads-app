import { describe, expect, it } from 'vitest'
import {
  anchorOf, arrowShape, boxVisible, createProjection, distanceToSegment, DOT_RADIUS, HEAD_LENGTH, ICON_SIZE, offSheetMarker, segmentVisible, type ViewMetrics,
} from '../../src/audit/arrows/geometry'

/** A sheet of 100 x 26 cells, 20 units tall and 80 wide, headers 46 x 20, as Univer lays it out. */
function metrics(overrides: Partial<ViewMetrics> = {}, hidden: { rows?: number[]; columns?: number[] } = {}): ViewMetrics {
  const edge = (size: number, header: number, skip: number[] = []) => (index: number) => {
    let at = header
    for (let i = 0; i < index; i++) if (!skip.includes(i)) at += size
    return at
  }
  return {
    zoom: 1,
    headerWidth: 46,
    headerHeight: 20,
    rowTop: edge(20, 20, hidden.rows),
    columnLeft: edge(80, 46, hidden.columns),
    rowCount: 100,
    columnCount: 26,
    freeze: { startRow: -1, startColumn: -1, xSplit: 0, ySplit: 0 },
    scroll: { sheetViewStartRow: 0, sheetViewStartColumn: 0, offsetX: 0, offsetY: 0 },
    width: 800,
    height: 500,
    ...overrides,
  }
}

const cell = (row: number, column: number) => ({ startRow: row, endRow: row, startColumn: column, endColumn: column })

describe('cells to pixels', () => {
  it('places a cell under the headers', () => {
    const view = createProjection(metrics())
    expect(view.box(cell(0, 0))).toEqual({ left: 46, top: 20, right: 126, bottom: 40 })
    expect(view.box(cell(2, 3))).toEqual({ left: 286, top: 60, right: 366, bottom: 80 })
    expect(view.box({ startRow: 1, endRow: 3, startColumn: 0, endColumn: 1 })).toEqual({ left: 46, top: 40, right: 206, bottom: 100 })
    expect(view.pane).toEqual({ x: 46, y: 20 })
  })

  it('scales with zoom', () => {
    for (const zoom of [0.5, 1, 2]) {
      const view = createProjection(metrics({ zoom }))
      expect(view.box(cell(2, 3))).toEqual({ left: 286 * zoom, top: 60 * zoom, right: 366 * zoom, bottom: 80 * zoom })
    }
  })

  it('follows the scroll position, including a partly scrolled first row', () => {
    const view = createProjection(metrics({ scroll: { sheetViewStartRow: 10, sheetViewStartColumn: 2, offsetX: 5, offsetY: 7 } }))
    // Row 10 starts 7 units above the header's lower edge; column 2 starts 5 units left of the header's right edge.
    expect(view.box(cell(10, 2))).toEqual({ left: 41, top: 13, right: 121, bottom: 33 })
    expect(view.box(cell(12, 3))).toEqual({ left: 121, top: 53, right: 201, bottom: 73 })
    // A cell that has scrolled away keeps its true position, off the canvas: arrows to it keep their direction.
    expect(view.box(cell(0, 0)).top).toBe(20 - 10 * 20 - 7)
    expect(view.covered({ row: 0, column: 5 })).toBe(true)
    expect(view.covered({ row: 11, column: 5 })).toBe(false)
    expect(view.covered({ row: 11, column: 0 })).toBe(true)
  })

  it('keeps frozen rows and columns in place and scrolls the rest', () => {
    const view = createProjection(metrics({
      freeze: { startRow: 2, startColumn: 1, xSplit: 1, ySplit: 2 },
      // With frozen panes Univer counts the scroll position from the first unfrozen row and column.
      scroll: { sheetViewStartRow: 18, sheetViewStartColumn: 5, offsetX: 0, offsetY: 0 },
    }))
    expect(view.box(cell(0, 0))).toEqual({ left: 46, top: 20, right: 126, bottom: 40 })
    expect(view.box(cell(1, 0))).toEqual({ left: 46, top: 40, right: 126, bottom: 60 })
    expect(view.pane).toEqual({ x: 126, y: 60 })
    // Row 21 (index 20) and column G (index 6) are the first unfrozen ones in view.
    expect(view.box(cell(20, 6))).toEqual({ left: 126, top: 60, right: 206, bottom: 80 })
    // Frozen row, scrolling column: only the column moves.
    expect(view.box(cell(0, 7))).toEqual({ left: 206, top: 20, right: 286, bottom: 40 })
  })

  it('stops a cell hidden behind a frozen pane at the pane\'s edge', () => {
    const view = createProjection(metrics({
      freeze: { startRow: 2, startColumn: 1, xSplit: 1, ySplit: 2 },
      scroll: { sheetViewStartRow: 18, sheetViewStartColumn: 5, offsetX: 0, offsetY: 0 },
    }))
    // Row 5 and column C have scrolled under the frozen rows and column.
    expect(view.box(cell(4, 2))).toEqual({ left: 126, top: 60, right: 126, bottom: 60 })
    expect(anchorOf(view.box(cell(4, 8)))).toEqual({ x: 286 + 14, y: 60 })
    expect(view.covered({ row: 4, column: 8 })).toBe(true)
    expect(view.covered({ row: 0, column: 8 })).toBe(false)
    expect(view.covered({ row: 25, column: 2 })).toBe(true)
  })

  it('stretches a range that starts in the frozen pane and ends in the scrolling one', () => {
    const view = createProjection(metrics({
      freeze: { startRow: 2, startColumn: 0, xSplit: 0, ySplit: 2 },
      scroll: { sheetViewStartRow: 3, sheetViewStartColumn: 0, offsetX: 0, offsetY: 0 },
    }))
    // A1:A8: rows 1-2 are frozen, rows 3-5 are scrolled under them, rows 6-8 show below.
    expect(view.box({ startRow: 0, endRow: 7, startColumn: 0, endColumn: 0 })).toEqual({ left: 46, top: 20, right: 126, bottom: 120 })
  })

  it('shows frozen rows that do not start at the top of the sheet', () => {
    // Frozen while scrolled: rows 4-5 are frozen, rows 1-3 are not shown at all.
    const view = createProjection(metrics({ freeze: { startRow: 5, startColumn: 0, xSplit: 0, ySplit: 2 } }))
    expect(view.box(cell(3, 0)).top).toBe(20)
    expect(view.box(cell(5, 0)).top).toBe(60)
  })

  it('collapses hidden rows and columns onto the edge between their neighbours', () => {
    const view = createProjection(metrics({}, { rows: [2], columns: [1] }))
    const hiddenRow = view.box(cell(2, 0))
    expect(hiddenRow.top).toBe(60)
    expect(hiddenRow.bottom).toBe(60)
    expect(view.box(cell(3, 0)).top).toBe(60)
    const hiddenColumn = view.box(cell(0, 1))
    expect([hiddenColumn.left, hiddenColumn.right]).toEqual([126, 126])
    // An arrow to a hidden cell ends on that edge.
    expect(anchorOf(hiddenRow)).toEqual({ x: 46 + 14, y: 60 })
    expect(anchorOf(hiddenColumn)).toEqual({ x: 126, y: 30 })
  })

  it('clamps references beyond the sheet to its last row and column', () => {
    const view = createProjection(metrics())
    expect(view.box({ startRow: 0, endRow: 1_048_575, startColumn: 0, endColumn: 0 }).bottom).toBe(20 + 100 * 20)
  })
})

describe('arrows', () => {
  it('anchors near the left edge, vertically centred', () => {
    expect(anchorOf({ left: 100, top: 40, right: 180, bottom: 60 })).toEqual({ x: 114, y: 50 })
    // A narrow cell: its middle.
    expect(anchorOf({ left: 100, top: 40, right: 110, bottom: 60 })).toEqual({ x: 105, y: 50 })
  })

  it('builds a dot, a shaft that stops at the head, and a head whose tip is the target', () => {
    const shape = arrowShape({ x: 0, y: 0 }, { x: 100, y: 0 })!
    expect(shape.dot).toEqual({ x: 0, y: 0 })
    expect(shape.line).toEqual([{ x: 0, y: 0 }, { x: 100 - HEAD_LENGTH, y: 0 }])
    expect(shape.head[0]).toEqual({ x: 100, y: 0 })
    expect(shape.head[1].x).toBeCloseTo(100 - HEAD_LENGTH)
    expect(shape.head[1].y).toBeCloseTo(3)
    expect(shape.head[2].y).toBeCloseTo(-3)
    expect(DOT_RADIUS).toBeGreaterThan(1)
  })

  it('points the head along the arrow in any direction', () => {
    const down = arrowShape({ x: 10, y: 10 }, { x: 10, y: 110 })!
    expect(down.head[0]).toEqual({ x: 10, y: 110 })
    expect(down.line[1].y).toBeCloseTo(110 - HEAD_LENGTH)
    const diagonal = arrowShape({ x: 0, y: 0 }, { x: 30, y: 40 })!
    // 50 long: the base of the head is HEAD_LENGTH back along (0.6, 0.8).
    expect(diagonal.line[1].x).toBeCloseTo(30 - 0.6 * HEAD_LENGTH)
    expect(diagonal.line[1].y).toBeCloseTo(40 - 0.8 * HEAD_LENGTH)
  })

  it('shrinks the head on a very short arrow and draws nothing between coinciding ends', () => {
    const short = arrowShape({ x: 0, y: 0 }, { x: 5, y: 0 })!
    expect(short.line[1].x).toBeCloseTo(2)
    expect(arrowShape({ x: 3, y: 3 }, { x: 3.4, y: 3 })).toBeNull()
  })

  it('puts the other-sheet icon up-left for precedents and down-right for dependents', () => {
    const box = { left: 300, top: 200, right: 380, bottom: 220 }
    const bounds = { width: 800, height: 500 }
    const precedents = offSheetMarker(box, 'precedents', bounds)
    expect(precedents.icon.right).toBeLessThan(314)
    expect(precedents.icon.bottom).toBeLessThan(210)
    expect(precedents.icon.right - precedents.icon.left).toBe(ICON_SIZE)
    // The arrow runs from the icon to the cell.
    expect(precedents.arrow!.head[0]).toEqual({ x: 314, y: 210 })
    const dependents = offSheetMarker(box, 'dependents', bounds)
    expect(dependents.icon.left).toBeGreaterThan(314)
    expect(dependents.icon.top).toBeGreaterThan(210)
    expect(dependents.arrow!.dot).toEqual({ x: 314, y: 210 })
  })

  it('keeps the icon on the canvas for cells at an edge', () => {
    const corner = offSheetMarker({ left: 0, top: 0, right: 20, bottom: 10 }, 'precedents', { width: 800, height: 500 })
    expect(corner.icon.left).toBeGreaterThanOrEqual(0)
    expect(corner.icon.top).toBeGreaterThanOrEqual(0)
    const far = offSheetMarker({ left: 780, top: 490, right: 800, bottom: 500 }, 'dependents', { width: 800, height: 500 })
    expect(far.icon.right).toBeLessThanOrEqual(800)
    expect(far.icon.bottom).toBeLessThanOrEqual(500)
  })
})

describe('what is in view', () => {
  it('tells whether a segment crosses the viewport', () => {
    expect(segmentVisible({ x: 10, y: 10 }, { x: 50, y: 50 }, 100, 100)).toBe(true)
    // Both ends outside, passing through.
    expect(segmentVisible({ x: -50, y: 50 }, { x: 150, y: 50 }, 100, 100)).toBe(true)
    expect(segmentVisible({ x: -50, y: -10 }, { x: 150, y: 110 }, 100, 100)).toBe(true)
    // Entirely to one side.
    expect(segmentVisible({ x: -50, y: -50 }, { x: -10, y: 300 }, 100, 100)).toBe(false)
    expect(segmentVisible({ x: 10, y: 150 }, { x: 90, y: 400 }, 100, 100)).toBe(false)
    // Cutting past a corner without entering.
    expect(segmentVisible({ x: -100, y: 60 }, { x: 60, y: -100 }, 100, 100)).toBe(false)
    expect(segmentVisible({ x: 5, y: -3 }, { x: 80, y: -3 }, 100, 100, 4)).toBe(true)
  })

  it('tells whether a box touches the viewport', () => {
    expect(boxVisible({ left: -10, top: -10, right: 5, bottom: 5 }, 100, 100)).toBe(true)
    expect(boxVisible({ left: 101, top: 0, right: 150, bottom: 50 }, 100, 100)).toBe(false)
  })

  it('measures the distance from a point to an arrow for hit-testing', () => {
    expect(distanceToSegment({ x: 5, y: 3 }, { x: 0, y: 0 }, { x: 10, y: 0 })).toBe(3)
    expect(distanceToSegment({ x: 13, y: 4 }, { x: 0, y: 0 }, { x: 10, y: 0 })).toBe(5)
    expect(distanceToSegment({ x: 1, y: 1 }, { x: 1, y: 1 }, { x: 1, y: 1 })).toBe(0)
  })
})
