/**
 * Splits a sheet into printed pages, the way Excel does.
 *
 * - The print area (or, without one, the used range including pictures and
 *   charts) is cut into page-sized blocks of whole rows and columns: an
 *   automatic break never splits a row or a column. A row taller than a page
 *   gets a page of its own and is cut off.
 * - Manual breaks always start a new page, except under "Fit to", where Excel
 *   ignores them.
 * - "Fit to W x H pages" uses the largest whole percentage, at most 100% and at
 *   least 10%, at which the content needs no more than W pages across and H
 *   down (0 means "as many as needed" in that direction).
 * - Print titles repeat on every page that starts after them; headings add a
 *   band on the top and left; hidden rows and columns take no space.
 * - Several print areas each start on a new page, in order.
 * - Pages are numbered down-then-over (Excel's default) or over-then-down.
 *
 * Every size here is in points. Pure: no Univer, no DOM.
 */
import {
  type CellRange, clampScale, marginsOf, MAX_SCALE, MIN_SCALE, pageSize, parseColumnSpan, parseRowSpan, POINTS_PER_INCH, printAreasOf,
  type PrintSettings, type Span,
} from './model'

/** What pagination needs to know about a sheet. */
export interface SheetMetrics {
  rowCount: number
  columnCount: number
  /** Height in points; 0 for a hidden row. */
  rowHeight(row: number): number
  /** Width in points; 0 for a hidden column. */
  columnWidth(column: number): number
  /** Cells with content or formatting, merged cells, pictures and charts; null for a blank sheet. */
  usedRange: CellRange | null
}

export interface PaginateOptions {
  /** Print these ranges instead of the print area ("Print Selection"). */
  selection?: CellRange[] | null
  /** Print the whole used range even when the sheet has a print area ("Ignore print area"). */
  ignorePrintArea?: boolean
  /** Height of the header and footer text, in points: the body starts below the header when it is taller than the top margin allows. */
  headerHeight?: number
  footerHeight?: number
  /** Size of the row-number column and the column-letter row when headings print. Computed when left out. */
  headingSize?: { width: number; height: number }
  /** Number of the first page; defaults to the sheet's first page number or 1. */
  firstPageNumber?: number
}

export interface Segment extends Span {
  /** The segment starts at a manual break. */
  manual: boolean
}

export interface AreaLayout {
  area: CellRange
  rows: Segment[]
  columns: Segment[]
}

export interface Rect {
  x: number
  y: number
  width: number
  height: number
}

export interface Page {
  /** Position in the job, from 0. */
  index: number
  /** Printed page number (&P). */
  number: number
  /** Which print area this page belongs to. */
  area: number
  rows: Span
  columns: Span
  /** Title rows and columns repeated on this page, if any. */
  titleRows: Span | null
  titleColumns: Span | null
  /** 1 = 100%. */
  scale: number
  paper: { width: number; height: number }
  /** Area between the margins (and below/above the header/footer). */
  body: Rect
  /** Where the sheet content starts on the paper and how large it is there, after scaling and centring. */
  content: Rect
  /** Headings band size before scaling (0 when headings do not print). */
  headings: { width: number; height: number }
}

export interface Pagination {
  pages: Page[]
  /** Scale used, 1 = 100%. */
  scale: number
  /** Scale as a whole percentage (what Excel shows under "Adjust to"). */
  percent: number
  paper: { width: number; height: number }
  areas: AreaLayout[]
  body: Rect
}

const EPSILON = 1e-6

/** Width of the printed row numbers and height of the printed column letters, in points. */
export function headingSizeFor(lastRow: number): { width: number; height: number } {
  const digits = String(Math.max(1, lastRow + 1)).length
  return { width: Math.max(3, digits) * 6 + 8, height: 15 }
}

function sum(size: (index: number) => number, span: Span | null): number {
  if (!span) return 0
  let total = 0
  for (let i = span.start; i <= span.end; i++) total += size(i)
  return total
}

/**
 * Cuts `start..end` into page-sized segments. `room(segmentStart)` is the space
 * a segment starting there has (it shrinks when titles repeat). Manual breaks
 * are the indexes that start a new page.
 */
export function segmentAxis(start: number, end: number, size: (index: number) => number, room: (segmentStart: number) => number, manual: ReadonlySet<number>): Segment[] {
  const segments: Segment[] = []
  let s = start
  let startedByManual = false
  while (s <= end) {
    const limit = room(s)
    let used = 0
    let i = s
    let next = false
    while (i <= end) {
      if (i > s && manual.has(i)) {
        next = true
        break
      }
      const length = size(i)
      if (used > 0 && used + length > limit + EPSILON) break
      used += length
      i++
    }
    // A segment of hidden rows only prints nothing: fold it into the previous page.
    if (used <= EPSILON && segments.length) segments[segments.length - 1].end = i - 1
    else segments.push({ start: s, end: i - 1, manual: startedByManual })
    startedByManual = next
    s = i
  }
  return segments
}

/** Ranges to print, in order. Empty when there is nothing to print. */
export function printRanges(sheet: SheetMetrics, settings: PrintSettings, options: PaginateOptions = {}): CellRange[] {
  const clamp = (range: CellRange): CellRange | null => {
    const out = {
      startRow: Math.max(0, range.startRow),
      endRow: Math.min(sheet.rowCount - 1, range.endRow),
      startColumn: Math.max(0, range.startColumn),
      endColumn: Math.min(sheet.columnCount - 1, range.endColumn),
    }
    return out.startRow <= out.endRow && out.startColumn <= out.endColumn ? out : null
  }
  const wanted = options.selection?.length
    ? options.selection
    : !options.ignorePrintArea && printAreasOf(settings).length
      ? printAreasOf(settings)
      : sheet.usedRange ? [{ startRow: 0, startColumn: 0, endRow: sheet.usedRange.endRow, endColumn: sheet.usedRange.endColumn }] : []
  return wanted.map(clamp).filter((range): range is CellRange => range !== null)
}

export interface Geometry {
  paper: { width: number; height: number }
  body: Rect
  titleRows: Span | null
  titleColumns: Span | null
  headings: { width: number; height: number }
}

export function geometry(sheet: SheetMetrics, settings: PrintSettings, options: PaginateOptions): Geometry {
  const paper = pageSize(settings)
  const m = marginsOf(settings)
  const top = Math.max(m.top * POINTS_PER_INCH, options.headerHeight ? m.header * POINTS_PER_INCH + options.headerHeight : 0)
  const bottom = Math.max(m.bottom * POINTS_PER_INCH, options.footerHeight ? m.footer * POINTS_PER_INCH + options.footerHeight : 0)
  const left = m.left * POINTS_PER_INCH
  const right = m.right * POINTS_PER_INCH
  const body = { x: left, y: top, width: Math.max(1, paper.width - left - right), height: Math.max(1, paper.height - top - bottom) }
  const clampSpan = (span: Span | null, count: number) => (span && span.start < count ? { start: span.start, end: Math.min(span.end, count - 1) } : null)
  const titleRows = clampSpan(parseRowSpan(settings.printTitles?.rows), sheet.rowCount)
  const titleColumns = clampSpan(parseColumnSpan(settings.printTitles?.columns), sheet.columnCount)
  const lastRow = Math.max(sheet.usedRange?.endRow ?? 0, ...printAreasOf(settings).map((area) => area.endRow))
  const headings = settings.headings ? options.headingSize ?? headingSizeFor(lastRow) : { width: 0, height: 0 }
  return { paper, body, titleRows, titleColumns, headings }
}

/** The room a page has for rows (down) and columns (across), by the row or column it starts with. */
export function pageRooms(sheet: SheetMetrics, g: Geometry, scale: number): { down(start: number): number; across(start: number): number } {
  const titleHeight = sum((r) => sheet.rowHeight(r), g.titleRows)
  const titleWidth = sum((c) => sheet.columnWidth(c), g.titleColumns)
  return {
    down: (start) => g.body.height / scale - g.headings.height - (g.titleRows && g.titleRows.end < start ? titleHeight : 0),
    across: (start) => g.body.width / scale - g.headings.width - (g.titleColumns && g.titleColumns.end < start ? titleWidth : 0),
  }
}

function layoutAreas(sheet: SheetMetrics, ranges: CellRange[], g: Geometry, scale: number, settings: PrintSettings, manualBreaks: boolean): AreaLayout[] {
  const rowBreaks = new Set(manualBreaks ? settings.rowBreaks ?? [] : [])
  const colBreaks = new Set(manualBreaks ? settings.colBreaks ?? [] : [])
  const rooms = pageRooms(sheet, g, scale)
  return ranges.map((area) => ({
    area,
    rows: segmentAxis(area.startRow, area.endRow, (r) => sheet.rowHeight(r), rooms.down, rowBreaks),
    columns: segmentAxis(area.startColumn, area.endColumn, (c) => sheet.columnWidth(c), rooms.across, colBreaks),
  }))
}

/** The scale "Fit to" settles on, as a whole percentage. */
export function fitScale(sheet: SheetMetrics, ranges: CellRange[], g: Geometry, settings: PrintSettings): number {
  const wide = Math.max(0, settings.fitToWidth ?? 1)
  const tall = Math.max(0, settings.fitToHeight ?? 1)
  const fits = (percent: number) => {
    const areas = layoutAreas(sheet, ranges, g, percent / 100, settings, false)
    return areas.every((area) => (!wide || area.columns.length <= wide) && (!tall || area.rows.length <= tall))
  }
  if (!wide && !tall) return 100
  if (fits(100)) return 100
  // Fewer pages at a smaller scale: the largest percentage that fits, by bisection.
  let low = MIN_SCALE
  let high = 100
  if (!fits(low)) return MIN_SCALE
  while (high - low > 1) {
    const mid = (low + high) >> 1
    if (fits(mid)) low = mid
    else high = mid
  }
  return low
}

/** One page of these rows and columns: its titles and where its content sits on the paper. Null when every row or column is hidden. */
export function placePage(sheet: SheetMetrics, settings: PrintSettings, g: Geometry, scale: number, rows: Span, columns: Span): Omit<Page, 'index' | 'number' | 'area'> | null {
  const titleRows = g.titleRows && g.titleRows.end < rows.start ? g.titleRows : null
  const titleColumns = g.titleColumns && g.titleColumns.end < columns.start ? g.titleColumns : null
  const width = g.headings.width + sum((c) => sheet.columnWidth(c), titleColumns) + sum((c) => sheet.columnWidth(c), columns)
  const height = g.headings.height + sum((r) => sheet.rowHeight(r), titleRows) + sum((r) => sheet.rowHeight(r), rows)
  if (width - g.headings.width <= EPSILON || height - g.headings.height <= EPSILON) return null
  const scaledWidth = width * scale
  const scaledHeight = height * scale
  const x = g.body.x + (settings.horizontalCentered ? Math.max(0, (g.body.width - scaledWidth) / 2) : 0)
  const y = g.body.y + (settings.verticalCentered ? Math.max(0, (g.body.height - scaledHeight) / 2) : 0)
  return {
    rows: { start: rows.start, end: rows.end },
    columns: { start: columns.start, end: columns.end },
    titleRows,
    titleColumns,
    scale,
    paper: g.paper,
    body: g.body,
    content: { x, y, width: scaledWidth, height: scaledHeight },
    headings: g.headings,
  }
}

export function paginate(sheet: SheetMetrics, settings: PrintSettings, options: PaginateOptions = {}): Pagination {
  const g = geometry(sheet, settings, options)
  const ranges = printRanges(sheet, settings, options)
  const percent = settings.fitToPage ? fitScale(sheet, ranges, g, settings) : clampScale(settings.scale ?? 100)
  const scale = Math.max(MIN_SCALE, Math.min(MAX_SCALE, percent)) / 100
  const areas = layoutAreas(sheet, ranges, g, scale, settings, !settings.fitToPage)
  const first = options.firstPageNumber ?? settings.firstPageNumber ?? 1
  const pages: Page[] = []
  areas.forEach((layout, areaIndex) => {
    const cells: Array<[Segment, Segment]> = []
    if (settings.pageOrder === 'overThenDown') {
      for (const rows of layout.rows) for (const columns of layout.columns) cells.push([rows, columns])
    } else {
      for (const columns of layout.columns) for (const rows of layout.rows) cells.push([rows, columns])
    }
    for (const [rows, columns] of cells) {
      const page = placePage(sheet, settings, g, scale, rows, columns)
      // A page whose rows or columns are all hidden prints nothing; Excel skips it.
      if (page) pages.push({ ...page, index: pages.length, number: first + pages.length, area: areaIndex })
    }
  })
  return { pages, scale, percent, paper: g.paper, areas, body: g.body }
}

/** Every break between pages on one axis, for drawing: the index that starts a page, and whether a manual break put it there. */
export function breaksOf(pagination: Pagination, axis: 'rows' | 'columns'): Array<{ index: number; manual: boolean; area: number }> {
  const out: Array<{ index: number; manual: boolean; area: number }> = []
  pagination.areas.forEach((layout, area) => {
    layout[axis].forEach((segment, i) => {
      if (i > 0) out.push({ index: segment.start, manual: segment.manual, area })
    })
  })
  return out
}
