/**
 * Lays out one printed page as a flat list of drawing items (fills, lines,
 * text boxes, pictures) in points on the paper, top-left origin. The HTML
 * renderer (preview and browser print) and the PDF writer both draw from this
 * list, so the two always agree on what goes where.
 *
 * Text is placed as a box with alignment and wrapping rules rather than as
 * measured lines: the browser lays out its own text, and the PDF writer
 * measures with the PDF font. Text that does not wrap spills into empty
 * neighbouring cells, as on screen: the item's clip box covers them.
 *
 * Merged cells straddling a page break are drawn whole and clipped on each
 * page, as Excel prints them. Pure: no Univer, no DOM.
 */
import { columnName } from '../io/a1'
import { DEFAULT_HF_FONT, DEFAULT_HF_SIZE, type HFContext, type HFRun, headerFooterFor, parseHeaderFooter, sectionsHeight } from './headerfooter'
import { type CellRange, marginsOf, POINTS_PER_INCH, type PrintSettings, type Span } from './model'
import type { Page, Rect, SheetMetrics } from './paginate'

// ------------------------------------------------------------------ the sheet as printing sees it

export interface PrintFont {
  family: string
  /** Points. */
  size: number
  bold: boolean
  italic: boolean
  underline: boolean
  strike: boolean
}

/** Univer's border style numbers (BorderStyleTypes). */
export const BORDER = { NONE: 0, THIN: 1, HAIR: 2, DOTTED: 3, DASHED: 4, DASH_DOT: 5, DASH_DOT_DOT: 6, DOUBLE: 7, MEDIUM: 8, MEDIUM_DASHED: 9, MEDIUM_DASH_DOT: 10, MEDIUM_DASH_DOT_DOT: 11, SLANT_DASH_DOT: 12, THICK: 13 } as const

export interface BorderLine {
  style: number
  color: string
}

export interface PrintCellStyle {
  font: PrintFont
  color: string
  fill: string | null
  /** null: Excel's "General" (numbers right, text left, logical values centred). */
  hAlign: 'left' | 'center' | 'right' | null
  vAlign: 'top' | 'middle' | 'bottom'
  wrap: boolean
  /** Points. */
  indent: number
  borders: { top?: BorderLine; bottom?: BorderLine; left?: BorderLine; right?: BorderLine }
}

export interface PrintCell {
  text: string
  kind: 'number' | 'text' | 'boolean' | 'error'
  style: PrintCellStyle
  /** Conditional-format data bar: Univer's percentages (start of the axis, signed length). */
  dataBar?: { color: string; startPoint: number; value: number; gradient: boolean }
  /** Conditional-format icon, as an image URL. */
  icon?: string
  /** Conditional formatting hides the value (bars or icons only). */
  hideText?: boolean
}

export interface PrintDrawing {
  id: string
  kind: 'image' | 'chart'
  /** Position and size in sheet points from the top-left of A1 (hidden rows and columns take no space). */
  x: number
  y: number
  width: number
  height: number
  /** Data URL (or any URL the renderer can load). */
  src: string
}

export interface SparkShapesPt {
  lines: Array<Array<[number, number]>>
  lineColor: string
  lineWidth: number
  bars: Array<{ x: number; y: number; width: number; height: number; color: string }>
  markers: Array<{ x: number; y: number; color: string }>
  markerRadius: number
  axisY: number | null
  axisColor: string
}

export interface SheetSource extends SheetMetrics {
  name: string
  /** null for an empty, unformatted cell. */
  cell(row: number, column: number): PrintCell | null
  merges: CellRange[]
  drawings: PrintDrawing[]
  /** Sparkline in a cell box of the given size (points), in points relative to the cell's top-left. */
  sparkline?(row: number, column: number, width: number, height: number): SparkShapesPt | null
}

// ------------------------------------------------------------------ drawing items

export type Item =
  | { t: 'rect'; x: number; y: number; w: number; h: number; fill: string; clip?: Rect }
  | { t: 'line'; x1: number; y1: number; x2: number; y2: number; color: string; width: number; dash?: number[]; clip?: Rect }
  | {
    t: 'text'; box: Rect; clip: Rect; text: string; font: PrintFont; color: string
    hAlign: 'left' | 'center' | 'right'; vAlign: 'top' | 'middle' | 'bottom'; wrap: boolean
    /** Inner space on the left and right, points. */
    padding: number
    indent: number
  }
  | { t: 'image'; x: number; y: number; w: number; h: number; src: string; clip?: Rect }
  | { t: 'poly'; points: Array<[number, number]>; color: string; width: number; clip?: Rect }
  | { t: 'dot'; x: number; y: number; r: number; color: string; clip?: Rect }
  | { t: 'hf'; x: number; y: number; w: number; align: 'left' | 'center' | 'right'; anchor: 'top' | 'bottom'; runs: HFRun[]; scale: number }

export interface PageLayout {
  width: number
  height: number
  items: Item[]
  /** Sheet name and page number, for the preview's caption. */
  sheet: string
  number: number
}

export const CELL_PADDING = 2
const GRIDLINE_COLOR = '#a6a6a6'
const HEADING_FILL = '#f2f2f2'

function borderWidth(style: number): number {
  switch (style) {
    case BORDER.HAIR: return 0.25
    case BORDER.MEDIUM: case BORDER.MEDIUM_DASHED: case BORDER.MEDIUM_DASH_DOT: case BORDER.MEDIUM_DASH_DOT_DOT: case BORDER.SLANT_DASH_DOT: return 1.5
    case BORDER.THICK: return 2.25
    default: return 0.75
  }
}

function borderDash(style: number): number[] | undefined {
  switch (style) {
    case BORDER.DOTTED: return [1, 1.5]
    case BORDER.HAIR: return [0.5, 1]
    case BORDER.DASHED: case BORDER.MEDIUM_DASHED: return [3, 1.5]
    case BORDER.DASH_DOT: case BORDER.MEDIUM_DASH_DOT: case BORDER.SLANT_DASH_DOT: return [3, 1.5, 1, 1.5]
    case BORDER.DASH_DOT_DOT: case BORDER.MEDIUM_DASH_DOT_DOT: return [3, 1.5, 1, 1.5, 1, 1.5]
    default: return undefined
  }
}

/** Running totals of row heights or column widths, extended as far as asked. */
class Axis {
  private readonly totals: number[] = [0]
  constructor(private readonly size: (index: number) => number, private readonly count: number) {}

  /** Distance from index 0 to the start of `index`. */
  at(index: number): number {
    const i = Math.max(0, Math.min(this.count, index))
    while (this.totals.length <= i) {
      const n = this.totals.length - 1
      this.totals.push(this.totals[n] + this.size(n))
    }
    return this.totals[i]
  }

  between(from: number, to: number): number {
    return this.at(to) - this.at(from)
  }

  sizeOf(index: number): number {
    return this.size(index)
  }
}

interface Block {
  span: Span
  /** Offset of the block's first row/column from the content origin, unscaled. */
  offset: number
  kind: 'title' | 'body'
}

function intersect(a: Rect, b: Rect): Rect | null {
  const x = Math.max(a.x, b.x)
  const y = Math.max(a.y, b.y)
  const right = Math.min(a.x + a.width, b.x + b.width)
  const bottom = Math.min(a.y + a.height, b.y + b.height)
  return right > x + 1e-6 && bottom > y + 1e-6 ? { x, y, width: right - x, height: bottom - y } : null
}

export interface LayoutContext {
  hf: HFContext
  /** Index of this page among the sheet's pages (for "different first page"). */
  pageOfSheet: number
}

export interface SheetMetricsCache {
  rows: Axis
  columns: Axis
  mergeAt: Map<string, CellRange>
}

function mergeIndex(source: SheetSource): Map<string, CellRange> {
  const map = new Map<string, CellRange>()
  for (const merge of source.merges) {
    // Huge merges (whole rows or columns) are rare; index only their corner and edges lazily below.
    const cells = (merge.endRow - merge.startRow + 1) * (merge.endColumn - merge.startColumn + 1)
    if (cells > 20000) continue
    for (let r = merge.startRow; r <= merge.endRow; r++) for (let c = merge.startColumn; c <= merge.endColumn; c++) map.set(`${r}:${c}`, merge)
  }
  return map
}

export function layoutPage(source: SheetSource, settings: PrintSettings, page: Page, ctx: LayoutContext, cache?: SheetMetricsCache): PageLayout {
  const rows = cache?.rows ?? new Axis((r) => source.rowHeight(r), source.rowCount)
  const columns = cache?.columns ?? new Axis((c) => source.columnWidth(c), source.columnCount)
  const mergeAt = cache?.mergeAt ?? mergeIndex(source)
  const big = source.merges.filter((m) => (m.endRow - m.startRow + 1) * (m.endColumn - m.startColumn + 1) > 20000)
  const findMerge = (r: number, c: number): CellRange | undefined =>
    mergeAt.get(`${r}:${c}`) ?? big.find((m) => r >= m.startRow && r <= m.endRow && c >= m.startColumn && c <= m.endColumn)

  const s = page.scale
  const items: Item[] = []
  const ox = page.content.x
  const oy = page.content.y
  const head = page.headings

  const rowBlocks: Block[] = []
  let y0 = head.height
  if (page.titleRows) {
    rowBlocks.push({ span: page.titleRows, offset: y0, kind: 'title' })
    y0 += rows.between(page.titleRows.start, page.titleRows.end + 1)
  }
  rowBlocks.push({ span: page.rows, offset: y0, kind: 'body' })
  const colBlocks: Block[] = []
  let x0 = head.width
  if (page.titleColumns) {
    colBlocks.push({ span: page.titleColumns, offset: x0, kind: 'title' })
    x0 += columns.between(page.titleColumns.start, page.titleColumns.end + 1)
  }
  colBlocks.push({ span: page.columns, offset: x0, kind: 'body' })

  const xOf = (block: Block, column: number) => ox + (block.offset + columns.between(block.span.start, column)) * s
  const yOf = (block: Block, row: number) => oy + (block.offset + rows.between(block.span.start, row)) * s
  const regionOf = (rb: Block, cb: Block): Rect => ({
    x: xOf(cb, cb.span.start),
    y: yOf(rb, rb.span.start),
    width: columns.between(cb.span.start, cb.span.end + 1) * s,
    height: rows.between(rb.span.start, rb.span.end + 1) * s,
  })

  const fills: Item[] = []
  const bars: Item[] = []
  const grid: Item[] = []
  const borders: Item[] = []
  const texts: Item[] = []
  const extras: Item[] = []

  const cellCache = new Map<string, PrintCell | null>()
  const cellAt = (r: number, c: number) => {
    const key = `${r}:${c}`
    if (!cellCache.has(key)) cellCache.set(key, source.cell(r, c))
    return cellCache.get(key)!
  }
  const isEmpty = (r: number, c: number) => {
    if (findMerge(r, c)) return false
    const cell = cellAt(r, c)
    return !cell || (!cell.text && !cell.icon && !cell.dataBar)
  }

  for (const rb of rowBlocks) {
    for (const cb of colBlocks) {
      const region = regionOf(rb, cb)
      if (region.width <= 0 || region.height <= 0) continue
      const drawnMerges = new Set<CellRange>()
      for (let r = rb.span.start; r <= rb.span.end; r++) {
        const rh = rows.sizeOf(r)
        if (rh <= 0) continue
        for (let c = cb.span.start; c <= cb.span.end; c++) {
          const cw = columns.sizeOf(c)
          if (cw <= 0) continue
          const merge = findMerge(r, c)
          if (merge && drawnMerges.has(merge)) {
            gridEdges(r, c, merge)
            continue
          }
          // The whole merged block, measured from this page's blocks (it may start on an earlier page).
          const box: Rect = merge
            ? {
              x: xOf(cb, merge.startColumn),
              y: yOf(rb, merge.startRow),
              width: columns.between(merge.startColumn, merge.endColumn + 1) * s,
              height: rows.between(merge.startRow, merge.endRow + 1) * s,
            }
            : { x: xOf(cb, c), y: yOf(rb, r), width: cw * s, height: rh * s }
          if (merge) drawnMerges.add(merge)
          const cell = merge ? cellAt(merge.startRow, merge.startColumn) : cellAt(r, c)
          const clip = intersect(box, region)
          if (!clip) continue
          gridEdges(r, c, merge)
          // Sparklines are drawn by the cell they live in, which is often otherwise empty.
          if (source.sparkline && !merge) {
            const shapes = source.sparkline(r, c, cw, rh)
            if (shapes) sparkItems(shapes, box.x, box.y, clip)
          }
          if (!cell) continue
          if (cell.style.fill) fills.push({ t: 'rect', x: box.x, y: box.y, w: box.width, h: box.height, fill: cell.style.fill, clip })
          if (cell.dataBar) {
            const pad = CELL_PADDING * s
            const inner = box.width - pad * 2
            const { startPoint, value, color } = cell.dataBar
            const positive = value >= 0
            const length = Math.max(positive ? inner * (1 - startPoint / 100) * value / 100 : inner * (startPoint / 100) * Math.abs(value) / 100, 0.5)
            const bx = box.x + pad + (startPoint / 100) * inner - (positive ? 0 : length)
            bars.push({ t: 'rect', x: bx, y: box.y + pad, w: length, h: Math.max(0.5, box.height - pad * 2), fill: color, clip })
          }
          // Borders: the cell's own sides, except those inside a merged block.
          if (!merge) cellBorders(cell, box, clip)
          else mergeBorders(merge, rb, cb, region)
          let indent = cell.style.indent * s
          if (cell.icon) {
            const size = Math.min(box.height - 2 * s, 12 * s)
            if (size > 1) {
              extras.push({ t: 'image', x: box.x + CELL_PADDING * s, y: box.y + (box.height - size) / 2, w: size, h: size, src: cell.icon, clip })
              indent += size + CELL_PADDING * s
            }
          }
          if (cell.text && !cell.hideText) texts.push(textItem(cell, box, region, r, merge ? merge.endColumn : c, merge ? merge.startColumn : c, cb, merge !== undefined, indent))
        }
      }
      // Pictures and charts print once, over the page's own cells (not over repeated titles).
      if (rb.kind === 'body' && cb.kind === 'body') {
        for (const drawing of source.drawings) {
          const x = ox + (cb.offset + drawing.x - columns.at(cb.span.start)) * s
          const y = oy + (rb.offset + drawing.y - rows.at(rb.span.start)) * s
          const rect = { x, y, width: drawing.width * s, height: drawing.height * s }
          const clip = intersect(rect, region)
          if (clip) extras.push({ t: 'image', x, y, w: rect.width, h: rect.height, src: drawing.src, clip })
        }
      }

      function gridEdges(r: number, c: number, merge: CellRange | undefined) {
        if (!settings.gridLines) return
        const x = xOf(cb, c)
        const y = yOf(rb, r)
        const w = columns.sizeOf(c) * s
        const h = rows.sizeOf(r) * s
        const line = (x1: number, y1: number, x2: number, y2: number) =>
          grid.push({ t: 'line', x1, y1, x2, y2, color: GRIDLINE_COLOR, width: 0.5 })
        // Right and bottom edges, unless inside a merged block; the block's first row and column also get their top and left.
        if (!merge || c === merge.endColumn) line(x + w, y, x + w, y + h)
        if (!merge || r === merge.endRow) line(x, y + h, x + w, y + h)
        if (r === rb.span.start && (!merge || r === merge.startRow)) line(x, y, x + w, y)
        if (c === cb.span.start && (!merge || c === merge.startColumn)) line(x, y, x, y + h)
      }
    }
  }

  function addBorder(side: BorderLine | undefined, x1: number, y1: number, x2: number, y2: number, clip: Rect | undefined) {
    if (!side || side.style === BORDER.NONE) return
    const width = Math.max(0.25, borderWidth(side.style) * Math.min(1, Math.max(s, 0.5)))
    if (side.style === BORDER.DOUBLE) {
      const gap = 1 * Math.max(s, 0.5)
      const horizontal = y1 === y2
      borders.push({ t: 'line', x1: horizontal ? x1 : x1 - gap, y1: horizontal ? y1 - gap : y1, x2: horizontal ? x2 : x2 - gap, y2: horizontal ? y2 - gap : y2, color: side.color, width: 0.5, clip })
      borders.push({ t: 'line', x1: horizontal ? x1 : x1 + gap, y1: horizontal ? y1 + gap : y1, x2: horizontal ? x2 : x2 + gap, y2: horizontal ? y2 + gap : y2, color: side.color, width: 0.5, clip })
      return
    }
    borders.push({ t: 'line', x1, y1, x2, y2, color: side.color, width, dash: borderDash(side.style), clip })
  }

  /** Lines may stick out of the page region by half their width; they are clipped to the region grown a little. */
  function grow(rect: Rect): Rect {
    return { x: rect.x - 2, y: rect.y - 2, width: rect.width + 4, height: rect.height + 4 }
  }

  function cellBorders(cell: PrintCell, box: Rect, clip: Rect) {
    const b = cell.style.borders
    const area = grow(clip)
    addBorder(b.top, box.x, box.y, box.x + box.width, box.y, area)
    addBorder(b.bottom, box.x, box.y + box.height, box.x + box.width, box.y + box.height, area)
    addBorder(b.left, box.x, box.y, box.x, box.y + box.height, area)
    addBorder(b.right, box.x + box.width, box.y, box.x + box.width, box.y + box.height, area)
  }

  /** A merged block's outer edge, taken from the cells along it (that is where Univer keeps them). */
  function mergeBorders(merge: CellRange, rb: Block, cb: Block, region: Rect) {
    const area = grow(region)
    for (let c = merge.startColumn; c <= merge.endColumn; c++) {
      const w = columns.sizeOf(c) * s
      if (w <= 0) continue
      const x = xOf(cb, c)
      addBorder(cellAt(merge.startRow, c)?.style.borders.top, x, yOf(rb, merge.startRow), x + w, yOf(rb, merge.startRow), area)
      const bottom = yOf(rb, merge.endRow + 1)
      addBorder(cellAt(merge.endRow, c)?.style.borders.bottom, x, bottom, x + w, bottom, area)
    }
    for (let r = merge.startRow; r <= merge.endRow; r++) {
      const h = rows.sizeOf(r) * s
      if (h <= 0) continue
      const y = yOf(rb, r)
      addBorder(cellAt(r, merge.startColumn)?.style.borders.left, xOf(cb, merge.startColumn), y, xOf(cb, merge.startColumn), y + h, area)
      const right = xOf(cb, merge.endColumn + 1)
      addBorder(cellAt(r, merge.endColumn)?.style.borders.right, right, y, right, y + h, area)
    }
  }

  function textItem(cell: PrintCell, box: Rect, region: Rect, row: number, lastColumn: number, firstColumn: number, cb: Block, merged: boolean, indent: number): Item {
    const general = cell.kind === 'number' ? 'right' : cell.kind === 'boolean' || cell.kind === 'error' ? 'center' : 'left'
    const hAlign = cell.style.hAlign ?? general
    let clipBox = box
    // Text that does not wrap runs on into empty cells beside it (numbers never do).
    if (!cell.style.wrap && !merged && cell.kind === 'text') {
      let left = box.x
      let right = box.x + box.width
      if (hAlign === 'left' || hAlign === 'center') {
        for (let c = lastColumn + 1; c <= cb.span.end && isEmpty(row, c); c++) right += columns.sizeOf(c) * s
      }
      if (hAlign === 'right' || hAlign === 'center') {
        for (let c = firstColumn - 1; c >= cb.span.start && isEmpty(row, c); c--) left -= columns.sizeOf(c) * s
      }
      clipBox = { x: left, y: box.y, width: right - left, height: box.height }
    }
    const clip = intersect(clipBox, region) ?? { x: box.x, y: box.y, width: 0, height: 0 }
    return {
      t: 'text',
      box,
      clip,
      text: cell.text,
      font: { ...cell.style.font, size: cell.style.font.size * s },
      color: cell.style.color,
      hAlign,
      vAlign: cell.style.vAlign,
      wrap: cell.style.wrap,
      padding: CELL_PADDING * s,
      indent,
    }
  }

  function sparkItems(shapes: SparkShapesPt, x: number, y: number, clip: Rect) {
    const at = (px: number, py: number): [number, number] => [x + px * s, y + py * s]
    if (shapes.axisY !== null) {
      const [ax1, ay] = at(0, shapes.axisY)
      extras.push({ t: 'line', x1: ax1, y1: ay, x2: clip.x + clip.width, y2: ay, color: shapes.axisColor, width: 0.5 * s, clip })
    }
    for (const bar of shapes.bars) {
      const [bx, by] = at(bar.x, bar.y)
      extras.push({ t: 'rect', x: bx, y: by, w: bar.width * s, h: bar.height * s, fill: bar.color, clip })
    }
    for (const line of shapes.lines) {
      if (line.length === 1) {
        const [px, py] = at(line[0][0], line[0][1])
        extras.push({ t: 'dot', x: px, y: py, r: Math.max(0.5, shapes.lineWidth * s), color: shapes.lineColor, clip })
      } else {
        extras.push({ t: 'poly', points: line.map(([px, py]) => at(px, py)), color: shapes.lineColor, width: shapes.lineWidth * s, clip })
      }
    }
    for (const marker of shapes.markers) {
      const [px, py] = at(marker.x, marker.y)
      extras.push({ t: 'dot', x: px, y: py, r: shapes.markerRadius * s, color: marker.color, clip })
    }
  }

  items.push(...fills, ...bars, ...grid, ...borders, ...texts, ...extras)

  // Row numbers and column letters.
  if (head.width > 0 || head.height > 0) {
    const headFont: PrintFont = { family: 'Arial', size: 9 * s, bold: false, italic: false, underline: false, strike: false }
    const line = (x1: number, y1: number, x2: number, y2: number) => items.push({ t: 'line', x1, y1, x2, y2, color: '#808080', width: 0.5 })
    const top = oy
    const left = ox
    const hh = head.height * s
    const hw = head.width * s
    const bottomEdge = rowBlocks.length ? yOf(rowBlocks[rowBlocks.length - 1], rowBlocks[rowBlocks.length - 1].span.end + 1) : top + hh
    const rightEdge = colBlocks.length ? xOf(colBlocks[colBlocks.length - 1], colBlocks[colBlocks.length - 1].span.end + 1) : left + hw
    items.push({ t: 'rect', x: left, y: top, w: rightEdge - left, h: hh, fill: HEADING_FILL })
    items.push({ t: 'rect', x: left, y: top, w: hw, h: bottomEdge - top, fill: HEADING_FILL })
    const label = (text: string, box: Rect) => items.push({ t: 'text', box, clip: box, text, font: headFont, color: '#000000', hAlign: 'center', vAlign: 'middle', wrap: false, padding: 0, indent: 0 })
    for (const cb of colBlocks) {
      for (let c = cb.span.start; c <= cb.span.end; c++) {
        const w = columns.sizeOf(c) * s
        if (w <= 0) continue
        const x = xOf(cb, c)
        label(columnName(c), { x, y: top, width: w, height: hh })
        line(x + w, top, x + w, top + hh)
      }
    }
    for (const rb of rowBlocks) {
      for (let r = rb.span.start; r <= rb.span.end; r++) {
        const h = rows.sizeOf(r) * s
        if (h <= 0) continue
        const y = yOf(rb, r)
        label(String(r + 1), { x: left, y, width: hw, height: h })
        line(left, y + h, left + hw, y + h)
      }
    }
    line(left, top + hh, rightEdge, top + hh)
    line(left + hw, top, left + hw, bottomEdge)
    line(left, top, rightEdge, top)
    line(left, top, left, bottomEdge)
  }

  // Header and footer, in the top and bottom margins.
  const { header, footer } = headerFooterFor(settings.headerFooter, ctx.pageOfSheet, page.number)
  const m = marginsOf(settings)
  const align = settings.headerFooter?.alignWithMargins !== false
  const hfScale = settings.headerFooter?.scaleWithDoc === false ? 1 : s
  const hfX = align ? m.left * POINTS_PER_INCH : 0.3 * POINTS_PER_INCH
  const hfW = page.paper.width - hfX - (align ? m.right * POINTS_PER_INCH : 0.3 * POINTS_PER_INCH)
  for (const [code, anchor] of [[header, 'top'], [footer, 'bottom']] as const) {
    if (!code) continue
    const sections = parseHeaderFooter(code, ctx.hf)
    const y = anchor === 'top' ? m.header * POINTS_PER_INCH : page.paper.height - m.footer * POINTS_PER_INCH
    for (const [align, runs] of [['left', sections.left], ['center', sections.center], ['right', sections.right]] as const) {
      if (runs.length) items.push({ t: 'hf', x: hfX, y, w: hfW, align, anchor, runs, scale: hfScale })
    }
  }

  return { width: page.paper.width, height: page.paper.height, items, sheet: source.name, number: page.number }
}

/** Height a header or footer needs, in points, so the body can be kept clear of it. */
export function headerFooterHeights(settings: PrintSettings): { header: number; footer: number } {
  const hf = settings.headerFooter
  if (!hf) return { header: 0, footer: 0 }
  const tallest = (codes: Array<string | undefined>) => Math.max(0, ...codes.filter(Boolean).map((code) => sectionsHeight(parseHeaderFooter(code))))
  return { header: tallest([hf.oddHeader, hf.evenHeader, hf.firstHeader]), footer: tallest([hf.oddFooter, hf.evenFooter, hf.firstFooter]) }
}

/** Shared lookups for laying out many pages of one sheet. */
export function metricsCache(source: SheetSource): SheetMetricsCache {
  return {
    rows: new Axis((r) => source.rowHeight(r), source.rowCount),
    columns: new Axis((c) => source.columnWidth(c), source.columnCount),
    mergeAt: mergeIndex(source),
  }
}

export const HF_DEFAULTS = { font: DEFAULT_HF_FONT, size: DEFAULT_HF_SIZE }
