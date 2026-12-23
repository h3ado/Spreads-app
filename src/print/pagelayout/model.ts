/**
 * The arithmetic of Page Layout view: which pages there are (the printed ones and the blank ones
 * around them), where they sit on the screen, which cell is under a point, and the ruler's marks.
 *
 * The view is a grid of pages: every page across starts at the same column in each page down, as
 * in Excel. The breaks are the printed pages' own (../paginate.ts), carried on past the printed
 * area, so a blank page that gets data becomes a printed page where it stands. Two settings need
 * a break of their own at the edge of the printed area: a print area (what is outside it does not
 * print), and centring (the printed cells are centred by themselves).
 *
 * Sizes on the paper are points; places on the screen are CSS pixels. Pure: no Univer, no DOM.
 */
import { type CellRange, POINTS_PER_INCH, type PrintSettings, printAreasOf, type Span } from '../model'
import { geometry, type Page, pageRooms, paginate, type Pagination, placePage, type Rect, segmentAxis, type SheetMetrics } from '../paginate'

/** Screen pixels to a point at 100%. */
export const PX = 96 / 72
/** Between two pages, and around them, whatever the zoom. */
export const GAP = 12

export interface ViewMetrics extends SheetMetrics {
  /** Points from the top of row 1 (left of column A), hidden rows and columns taking no room. */
  rowTop(row: number): number
  columnLeft(column: number): number
}

export interface ViewPage {
  page: Page
  printed: boolean
  /** Position among the sheet's printed pages (for "different first page"). */
  pageOfSheet: number
}

export interface PageGrid {
  /** Rows on each page down, columns on each page across. */
  rows: Span[]
  columns: Span[]
  scale: number
  paper: { width: number; height: number }
  body: Rect
  pagination: Pagination
  page(down: number, across: number): ViewPage
}

export interface Reach {
  /** A row and column the pages must take in (the active cell). */
  row: number
  column: number
  /** Blank pages past the last one needed. */
  extraDown: number
  extraAcross: number
}

function bands(size: (i: number) => number, count: number, room: (start: number) => number, starts: ReadonlySet<number>, need: number, extra: number): Span[] {
  for (let ahead = 200; ; ahead *= 4) {
    const end = Math.min(count - 1, need + ahead)
    const found = segmentAxis(0, end, size, room, starts)
    const last = found.findIndex((segment) => segment.end >= Math.min(need, count - 1))
    // Short of the sheet's end the last segment is cut off where the search stopped: do not use it.
    if (end === count - 1 || found.length - 1 > last + extra) return found.slice(0, last + 1 + extra).map(({ start, end }) => ({ start, end }))
  }
}

export function buildGrid(sheet: SheetMetrics, settings: PrintSettings, reach: Reach): PageGrid {
  const pagination = paginate(sheet, settings)
  const { areas, scale } = pagination
  const g = geometry(sheet, settings, {})
  const rooms = pageRooms(sheet, g, scale)
  const explicit = printAreasOf(settings).length > 0
  const starts = (axis: 'rows' | 'columns') => {
    const out = new Set<number>(settings.fitToPage ? [] : (axis === 'rows' ? settings.rowBreaks : settings.colBreaks) ?? [])
    for (const { area, [axis]: segments } of areas) {
      if (explicit) segments.forEach((segment) => out.add(segment.start))
      if (explicit || (axis === 'rows' ? settings.verticalCentered : settings.horizontalCentered)) out.add((axis === 'rows' ? area.endRow : area.endColumn) + 1)
    }
    return out
  }
  const rows = bands((r) => sheet.rowHeight(r), sheet.rowCount, rooms.down, starts('rows'), Math.max(reach.row, ...areas.map(({ area }) => area.endRow)), reach.extraDown)
  const columns = bands((c) => sheet.columnWidth(c), sheet.columnCount, rooms.across, starts('columns'), Math.max(reach.column, ...areas.map(({ area }) => area.endColumn)), reach.extraAcross)
  const cache = new Map<string, ViewPage>()
  const first = settings.firstPageNumber ?? 1
  return {
    rows,
    columns,
    scale,
    paper: g.paper,
    body: g.body,
    pagination,
    page(down, across) {
      const key = `${down}:${across}`
      const known = cache.get(key)
      if (known) return known
      const r = rows[down]
      const c = columns[across]
      const printed = pagination.pages.find((p) => p.rows.start <= r.start && r.start <= p.rows.end && p.columns.start <= c.start && c.start <= p.columns.end)
      const placed = placePage(sheet, settings, g, scale, r, c)
        // Every row or column of it is hidden.
        ?? { rows: r, columns: c, titleRows: null, titleColumns: null, scale, paper: g.paper, body: g.body, content: { x: g.body.x, y: g.body.y, width: 0, height: 0 }, headings: { width: 0, height: 0 } }
      const view: ViewPage = {
        page: { ...placed, index: printed?.index ?? -1, area: printed?.area ?? -1, number: printed?.number ?? first + pagination.pages.length },
        printed: !!printed,
        pageOfSheet: printed?.index ?? pagination.pages.length,
      }
      cache.set(key, view)
      return view
    },
  }
}

/** The page band (index into `rows` or `columns`) that holds a row or column; the nearest one past either end. */
export function bandOf(spans: Span[], index: number): number {
  let low = 0
  let high = spans.length - 1
  while (low < high) {
    const mid = (low + high + 1) >> 1
    if (spans[mid].start <= index) low = mid
    else high = mid - 1
  }
  return low
}

// ------------------------------------------------------------------ cells on a page (points)

export const columnX = (m: ViewMetrics, page: Page, column: number): number =>
  page.content.x + (page.headings.width + titleWidth(m, page) + m.columnLeft(column) - m.columnLeft(page.columns.start)) * page.scale
export const rowY = (m: ViewMetrics, page: Page, row: number): number =>
  page.content.y + (page.headings.height + titleHeight(m, page) + m.rowTop(row) - m.rowTop(page.rows.start)) * page.scale
const titleWidth = (m: ViewMetrics, page: Page) => (page.titleColumns ? m.columnLeft(page.titleColumns.end + 1) - m.columnLeft(page.titleColumns.start) : 0)
const titleHeight = (m: ViewMetrics, page: Page) => (page.titleRows ? m.rowTop(page.titleRows.end + 1) - m.rowTop(page.titleRows.start) : 0)

export interface PagePart extends Rect {
  /** The range goes on past this side of the page: no border there. */
  open: { top: boolean; right: boolean; bottom: boolean; left: boolean }
}

/** The part of a range on a page, in points, or null. */
export function rangeOnPage(m: ViewMetrics, page: Page, range: CellRange): PagePart | null {
  const startRow = Math.max(range.startRow, page.rows.start)
  const endRow = Math.min(range.endRow, page.rows.end)
  const startColumn = Math.max(range.startColumn, page.columns.start)
  const endColumn = Math.min(range.endColumn, page.columns.end)
  if (startRow > endRow || startColumn > endColumn) return null
  const x = columnX(m, page, startColumn)
  const y = rowY(m, page, startRow)
  return {
    x, y, width: columnX(m, page, endColumn + 1) - x, height: rowY(m, page, endRow + 1) - y,
    open: { top: range.startRow < startRow, bottom: range.endRow > endRow, left: range.startColumn < startColumn, right: range.endColumn > endColumn },
  }
}

/** The row or column of `span` at `offset` points from its start; outside it, null or (clamped) the nearest shown one. */
export function indexAt(edge: (i: number) => number, span: Span, offset: number, clamp: boolean): number | null {
  const base = edge(span.start)
  const target = base + offset
  if (!clamp && (offset < 0 || target >= edge(span.end + 1))) return null
  let low = span.start
  let high = span.end
  while (low < high) {
    const mid = (low + high) >> 1
    if (edge(mid + 1) > target) high = mid
    else low = mid + 1
  }
  // Past the end, the last ones may be hidden.
  while (low > span.start && edge(low + 1) <= edge(low)) low--
  return low
}

/** The cell at a point of a page (points). Repeated title rows and columns are a picture of cells that live elsewhere: null. */
export function cellAt(m: ViewMetrics, page: Page, x: number, y: number, clamp = false): { row: number; column: number } | null {
  const row = indexAt((i) => m.rowTop(i), page.rows, (y - rowY(m, page, page.rows.start)) / page.scale, clamp)
  const column = indexAt((i) => m.columnLeft(i), page.columns, (x - columnX(m, page, page.columns.start)) / page.scale, clamp)
  return row === null || column === null ? null : { row, column }
}

// ------------------------------------------------------------------ pages on the screen (pixels)

/** Where page `index` starts along one axis; `size` is the page's size on screen. */
export const pageStart = (index: number, size: number): number => GAP + index * (size + GAP)
export const extentOf = (count: number, size: number): number => GAP + count * (size + GAP)

/** The page at a place along one axis (the nearest one, over a gap). */
export function pageIndexAt(at: number, size: number, count: number): number {
  return Math.max(0, Math.min(count - 1, Math.floor((at - GAP / 2) / (size + GAP))))
}

/** First and last page in view, with one more each way so a scroll finds it drawn. */
export function pagesInView(scroll: number, view: number, size: number, count: number, over = 0): [number, number] {
  return [pageIndexAt(scroll - over, size, count), pageIndexAt(scroll + view + over, size, count)]
}

/** The same spot of the same page after a zoom: page sizes scale, gaps do not. */
export function zoomedPlace(at: number, before: number, after: number): number {
  const index = Math.max(0, Math.floor((at - GAP) / (before + GAP)))
  const within = at - pageStart(index, before)
  return pageStart(index, after) + (within <= before ? (within / before) * after : after + within - before)
}

// ------------------------------------------------------------------ rulers

export interface Tick {
  at: number
  size: 'whole' | 'half' | 'part'
  label?: string
}

/** Marks of a ruler `length` pixels long in inches from `zero` (the margin, as in Excel), thinned out when they would crowd. */
export function rulerTicks(length: number, zero: number, pixelsPerInch: number): Tick[] {
  const step = [1 / 8, 1 / 4, 1 / 2, 1, 2, 5, 10].find((s) => s * pixelsPerInch >= 5) ?? 20
  const every = [1, 2, 5, 10, 20].find((s) => s >= step && s * pixelsPerInch >= 20) ?? 50
  const out: Tick[] = []
  for (let i = Math.ceil(-zero / pixelsPerInch / step); ; i++) {
    const inches = i * step
    const at = zero + inches * pixelsPerInch
    if (at > length) return out
    const whole = Number.isInteger(inches)
    const tick: Tick = { at, size: whole ? 'whole' : Number.isInteger(inches * 2) ? 'half' : 'part' }
    if (whole && inches !== 0 && inches % every === 0) tick.label = String(Math.abs(inches))
    out.push(tick)
  }
}

export type MarginSide = 'left' | 'right' | 'top' | 'bottom'

/** A margin dragged to `at` points from the paper's left (top) edge, in inches: hundredths, never below 0, and leaving half an inch of page. */
export function draggedMargin(side: MarginSide, at: number, paper: { width: number; height: number }, opposite: number): number {
  const size = (side === 'left' || side === 'right' ? paper.width : paper.height) / POINTS_PER_INCH
  const inches = side === 'left' || side === 'top' ? at / POINTS_PER_INCH : size - at / POINTS_PER_INCH
  return Math.round(Math.max(0, Math.min(inches, size - opposite - 0.5)) * 100) / 100
}

// ------------------------------------------------------------------ ranges

/** A range grown until no merged cell is cut by its edge, as the grid selects. */
export function wholeMerges(range: CellRange, merges: readonly CellRange[]): CellRange {
  const out = { ...range }
  for (let grew = true; grew;) {
    grew = false
    for (const m of merges) {
      if (m.startRow > out.endRow || m.endRow < out.startRow || m.startColumn > out.endColumn || m.endColumn < out.startColumn) continue
      if (m.startRow >= out.startRow && m.endRow <= out.endRow && m.startColumn >= out.startColumn && m.endColumn <= out.endColumn) continue
      out.startRow = Math.min(out.startRow, m.startRow)
      out.endRow = Math.max(out.endRow, m.endRow)
      out.startColumn = Math.min(out.startColumn, m.startColumn)
      out.endColumn = Math.max(out.endColumn, m.endColumn)
      grew = true
    }
  }
  return out
}

export const union = (a: CellRange, b: CellRange): CellRange => ({
  startRow: Math.min(a.startRow, b.startRow), endRow: Math.max(a.endRow, b.endRow),
  startColumn: Math.min(a.startColumn, b.startColumn), endColumn: Math.max(a.endColumn, b.endColumn),
})

/** What dragging the fill handle to a cell would fill: the source and on in one direction, the one dragged further. Null inside the source. */
export function fillRange(source: CellRange, to: { row: number; column: number }): CellRange | null {
  const down = to.row > source.endRow ? to.row - source.endRow : Math.min(0, to.row - source.startRow)
  const across = to.column > source.endColumn ? to.column - source.endColumn : Math.min(0, to.column - source.startColumn)
  if (!down && !across) return null
  return Math.abs(down) >= Math.abs(across)
    ? { ...source, startRow: Math.min(source.startRow, to.row), endRow: Math.max(source.endRow, to.row) }
    : { ...source, startColumn: Math.min(source.startColumn, to.column), endColumn: Math.max(source.endColumn, to.column) }
}
