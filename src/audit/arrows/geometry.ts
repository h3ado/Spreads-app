/**
 * Where things are on screen, as pure functions: cells to pixel boxes (scroll,
 * zoom, frozen panes, hidden rows), and boxes to the lines, dots and
 * arrowheads of tracer arrows. The overlay that draws them is layer.ts.
 *
 * Coordinates. "Sheet units" are Univer's layout units: unscaled, measured
 * from the outer corner of the headers, with hidden rows and columns taking no
 * space. "Pixels" are CSS pixels from the top-left corner of the sheet canvas.
 */

export interface CellRect {
  startRow: number
  endRow: number
  startColumn: number
  endColumn: number
}

export interface Box {
  left: number
  top: number
  right: number
  bottom: number
}

export interface Point {
  x: number
  y: number
}

/** Everything needed to place a cell on screen. Edges are in sheet units. */
export interface ViewMetrics {
  zoom: number
  /** Size of the header strip, in sheet units. */
  headerWidth: number
  headerHeight: number
  /** Top edge of a row and left edge of a column; index `count` gives the far edge of the sheet. */
  rowTop(row: number): number
  columnLeft(column: number): number
  rowCount: number
  columnCount: number
  /** Univer's freeze: rows `startRow - ySplit .. startRow - 1` and columns `startColumn - xSplit .. startColumn - 1` stay put. */
  freeze: { startRow: number; startColumn: number; xSplit: number; ySplit: number }
  /** First row and column of the scrolling pane counted from where it starts, plus the part of them scrolled away (sheet units). */
  scroll: { sheetViewStartRow: number; sheetViewStartColumn: number; offsetX: number; offsetY: number }
  /** Canvas size in pixels. */
  width: number
  height: number
}

interface AxisView {
  /** Pixel position of a sheet-unit edge that belongs to `index`. */
  place(edge: number, index: number): number
  /** Whether the row (column) `index` has scrolled out of sight before the start of the scrolling pane. */
  covered(index: number): boolean
  /** Where the scrolling pane begins, in pixels. */
  paneStart: number
}

function axisView(
  zoom: number, header: number, edgeOf: (index: number) => number, count: number,
  freezeStart: number, split: number, viewStart: number, offset: number,
): AxisView {
  const frozen = split > 0 && freezeStart > 0
  const firstFrozen = frozen ? Math.max(0, freezeStart - split) : 0
  const firstScrolling = frozen ? freezeStart : 0
  // Rows above the first frozen one are not shown at all; everything shifts up by their height.
  const lead = edgeOf(firstFrozen) - header
  const scrolled = edgeOf(Math.min(count, firstScrolling + viewStart)) - edgeOf(firstScrolling) + offset
  const paneStart = (edgeOf(firstScrolling) - lead) * zoom
  const raw = (edge: number) => (edge - lead - scrolled) * zoom
  return {
    paneStart,
    covered: (index) => index >= firstScrolling && raw(edgeOf(index + 1)) <= paneStart,
    place(edge, index) {
      if (frozen && index < freezeStart) return (edge - lead) * zoom
      // Without frozen panes a cell that scrolls away simply leaves the canvas, and an arrow to it
      // keeps its true direction. Behind a frozen pane it would land on the frozen cells instead,
      // so there it stops at the pane's edge.
      return frozen ? Math.max(paneStart, raw(edge)) : raw(edge)
    },
  }
}

export interface Projection {
  /**
   * Pixel box of a range. A scrolled-away part keeps its true (off-canvas) position, except behind
   * a frozen pane, where it collapses onto the pane's edge.
   */
  box(range: CellRect): Box
  /** Whether a cell has scrolled out of sight above or to the left of the scrolling pane. */
  covered(cell: { row: number; column: number }): boolean
  /** Where the scrolling pane begins (below the header and any frozen rows; right of the header and any frozen columns). */
  pane: Point
  width: number
  height: number
}

export function createProjection(metrics: ViewMetrics): Projection {
  const { zoom, freeze, scroll } = metrics
  const rows = axisView(zoom, metrics.headerHeight, metrics.rowTop, metrics.rowCount, freeze.startRow, freeze.ySplit, scroll.sheetViewStartRow, scroll.offsetY)
  const columns = axisView(zoom, metrics.headerWidth, metrics.columnLeft, metrics.columnCount, freeze.startColumn, freeze.xSplit, scroll.sheetViewStartColumn, scroll.offsetX)
  const clampRow = (row: number) => Math.max(0, Math.min(metrics.rowCount - 1, row))
  const clampColumn = (column: number) => Math.max(0, Math.min(metrics.columnCount - 1, column))
  return {
    pane: { x: columns.paneStart, y: rows.paneStart },
    width: metrics.width,
    height: metrics.height,
    covered: ({ row, column }) => rows.covered(clampRow(row)) || columns.covered(clampColumn(column)),
    box(range) {
      const startRow = clampRow(range.startRow)
      const endRow = clampRow(range.endRow)
      const startColumn = clampColumn(range.startColumn)
      const endColumn = clampColumn(range.endColumn)
      const top = rows.place(metrics.rowTop(startRow), startRow)
      const left = columns.place(metrics.columnLeft(startColumn), startColumn)
      return {
        left,
        top,
        // The far edge belongs to the last row and column of the range, so a range that starts frozen and ends scrolling stretches.
        right: Math.max(left, columns.place(metrics.columnLeft(endColumn + 1), endColumn)),
        bottom: Math.max(top, rows.place(metrics.rowTop(endRow + 1), endRow)),
      }
    },
  }
}

// --------------------------------------------------------------------- arrows

export const DOT_RADIUS = 2.5
export const HEAD_LENGTH = 9
export const HEAD_WIDTH = 6
/** How far in from a cell's left edge an arrow starts or ends, at most. */
const ANCHOR_INSET = 14

/** Where an arrow touches a cell: near its left edge, vertically centred; on the edge itself for a collapsed (hidden) cell. */
export function anchorOf(box: Box): Point {
  const width = box.right - box.left
  return { x: box.left + Math.min(width / 2, ANCHOR_INSET), y: (box.top + box.bottom) / 2 }
}

export interface ArrowShape {
  /** Centre of the dot at the source. */
  dot: Point
  /** The shaft, from the dot to the base of the head. */
  line: [Point, Point]
  /** Tip first, then the two corners of the base. */
  head: [Point, Point, Point]
}

/** An arrow from `from` to `to`. Null when the two ends coincide (nothing to draw). */
export function arrowShape(from: Point, to: Point): ArrowShape | null {
  const dx = to.x - from.x
  const dy = to.y - from.y
  const length = Math.hypot(dx, dy)
  if (length < 1) return null
  const ux = dx / length
  const uy = dy / length
  // A very short arrow gets a proportionally smaller head rather than one longer than itself.
  const head = Math.min(HEAD_LENGTH, length * 0.6)
  const half = (HEAD_WIDTH / 2) * (head / HEAD_LENGTH)
  const base = { x: to.x - ux * head, y: to.y - uy * head }
  return {
    dot: from,
    line: [from, base],
    head: [to, { x: base.x - uy * half, y: base.y + ux * half }, { x: base.x + uy * half, y: base.y - ux * half }],
  }
}

export const ICON_SIZE = 12
const ICON_OFFSET = { x: 34, y: 20 }

/**
 * The stand-in for references on other sheets: a small sheet icon up and to the left of the cell
 * for precedents (the arrow runs from the icon to the cell), down and to the right for dependents
 * (the arrow runs from the cell to the icon). Kept inside the canvas when the cell is near an edge.
 */
export function offSheetMarker(box: Box, direction: 'precedents' | 'dependents', bounds: { width: number; height: number }): { icon: Box; arrow: ArrowShape | null } {
  const anchor = anchorOf(box)
  const sign = direction === 'precedents' ? -1 : 1
  let x = anchor.x + sign * ICON_OFFSET.x
  let y = anchor.y + sign * ICON_OFFSET.y
  // No room on that side (a cell in the first rows or columns): mirror the offset instead of leaving the canvas.
  if (x - ICON_SIZE / 2 < 0 || x + ICON_SIZE / 2 > bounds.width) x = anchor.x - sign * ICON_OFFSET.x
  if (y - ICON_SIZE / 2 < 0 || y + ICON_SIZE / 2 > bounds.height) y = anchor.y - sign * ICON_OFFSET.y
  const centre = { x, y }
  const icon = { left: x - ICON_SIZE / 2, top: y - ICON_SIZE / 2, right: x + ICON_SIZE / 2, bottom: y + ICON_SIZE / 2 }
  // The shaft stops at the icon's edge rather than running through it.
  const towards = (a: Point, b: Point, distance: number): Point => {
    const length = Math.hypot(b.x - a.x, b.y - a.y) || 1
    return { x: a.x + ((b.x - a.x) / length) * distance, y: a.y + ((b.y - a.y) / length) * distance }
  }
  const edge = towards(centre, anchor, ICON_SIZE / 2 + 1)
  return { icon, arrow: direction === 'precedents' ? arrowShape(edge, anchor) : arrowShape(anchor, edge) }
}

/** Whether a segment can be seen in a `width` x `height` viewport (Liang-Barsky clipping). */
export function segmentVisible(a: Point, b: Point, width: number, height: number, margin = 0): boolean {
  let t0 = 0
  let t1 = 1
  const dx = b.x - a.x
  const dy = b.y - a.y
  const edges: Array<[number, number]> = [
    [-dx, a.x + margin], [dx, width + margin - a.x],
    [-dy, a.y + margin], [dy, height + margin - a.y],
  ]
  for (const [p, q] of edges) {
    if (p === 0) {
      if (q < 0) return false
      continue
    }
    const t = q / p
    if (p < 0) {
      if (t > t1) return false
      t0 = Math.max(t0, t)
    } else {
      if (t < t0) return false
      t1 = Math.min(t1, t)
    }
  }
  return true
}

export function boxVisible(box: Box, width: number, height: number): boolean {
  return box.right >= 0 && box.bottom >= 0 && box.left <= width && box.top <= height
}

/** Distance from a point to a segment, for hit-testing a double-click on an arrow. */
export function distanceToSegment(p: Point, a: Point, b: Point): number {
  const dx = b.x - a.x
  const dy = b.y - a.y
  const lengthSquared = dx * dx + dy * dy
  const t = lengthSquared === 0 ? 0 : Math.max(0, Math.min(1, ((p.x - a.x) * dx + (p.y - a.y) * dy) / lengthSquared))
  return Math.hypot(p.x - (a.x + t * dx), p.y - (a.y + t * dy))
}
