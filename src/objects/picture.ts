/**
 * Linked pictures (Excel's camera tool): a live image of a cell range. The
 * range is laid out by the print renderer (src/print/layout.ts) as one page
 * that is exactly the range, so the picture shows values and formatting the
 * same way printing does. Two outputs: HTML (on screen, the browser lays out
 * text) and SVG (printing/PDF, no HTML inside). Pure apart from `measure`.
 */
import { parseSourceRef } from '../charts/ranges'
import type { CellRange } from '../io/a1'
import { type Item, layoutPage, type PageLayout, type SheetSource } from '../print/layout'
import type { Page } from '../print/paginate'
import { PX_PER_PT } from './geometry'
import { escapeXml, type Measure, roughMeasure, wrapLines } from './svg'

export interface PictureSource {
  /** Sheet name from the formula, or null for the picture's own sheet. */
  sheet: string | null
  range: CellRange
}

/** `=Sheet1!$A$1:$C$5` -> sheet and range; null when it is not a plain range. */
export function parsePictureFormula(formula: string): PictureSource | null {
  const ref = parseSourceRef(formula)
  return ref ? { sheet: ref.sheet, range: ref.range } : null
}

/** Size of a range in points (hidden rows and columns take none). */
export function rangeSize(source: Pick<SheetSource, 'rowHeight' | 'columnWidth'>, range: CellRange): { width: number; height: number } {
  let width = 0
  let height = 0
  for (let c = range.startColumn; c <= range.endColumn; c++) width += source.columnWidth(c)
  for (let r = range.startRow; r <= range.endRow; r++) height += source.rowHeight(r)
  return { width, height }
}

/** The range laid out as a page of its own size, in points. */
export function layoutRange(source: SheetSource, range: CellRange, options: { gridlines?: boolean } = {}): PageLayout {
  const lastRow = Math.min(range.endRow, source.rowCount - 1)
  const lastColumn = Math.min(range.endColumn, source.columnCount - 1)
  const clamped = { ...range, endRow: Math.max(range.startRow, lastRow), endColumn: Math.max(range.startColumn, lastColumn) }
  const size = rangeSize(source, clamped)
  const rect = { x: 0, y: 0, width: size.width, height: size.height }
  const page: Page = {
    index: 0,
    number: 1,
    area: 0,
    rows: { start: clamped.startRow, end: clamped.endRow },
    columns: { start: clamped.startColumn, end: clamped.endColumn },
    titleRows: null,
    titleColumns: null,
    scale: 1,
    paper: { width: size.width, height: size.height },
    body: rect,
    content: rect,
    headings: { width: 0, height: 0 },
  }
  // A source without pictures: a linked picture of a range never shows the range's own floating objects.
  const plain: SheetSource = { ...source, drawings: [] }
  return layoutPage(plain, { gridLines: !!options.gridlines, headings: false }, page, { hf: { page: 1, pages: 1, date: new Date(0), file: '', sheet: source.name }, pageOfSheet: 0 })
}

const n = (value: number) => (Math.round(value * 100) / 100).toString()

function clipAttr(clip: { x: number; y: number; width: number; height: number } | undefined, defs: string[]): string {
  if (!clip) return ''
  const id = `c${defs.length}`
  defs.push(`<clipPath id="${id}"><rect x="${n(clip.x)}" y="${n(clip.y)}" width="${n(clip.width)}" height="${n(clip.height)}"/></clipPath>`)
  return ` clip-path="url(#${id})"`
}

function fontOf(item: Extract<Item, { t: 'text' }>): string {
  return `${item.font.italic ? 'italic ' : ''}${item.font.bold ? 'bold ' : ''}${n(item.font.size * PX_PER_PT)}px "${item.font.family}", Calibri, Arial, sans-serif`
}

/** One layout item as SVG (points as user units). */
function itemSvg(item: Item, defs: string[], measure: Measure): string {
  switch (item.t) {
    case 'rect':
      return `<rect x="${n(item.x)}" y="${n(item.y)}" width="${n(item.w)}" height="${n(item.h)}" fill="${escapeXml(item.fill)}"${clipAttr(item.clip, defs)}/>`
    case 'line':
      return `<line x1="${n(item.x1)}" y1="${n(item.y1)}" x2="${n(item.x2)}" y2="${n(item.y2)}" stroke="${escapeXml(item.color)}" stroke-width="${n(item.width)}"${item.dash ? ` stroke-dasharray="${item.dash.join(' ')}"` : ''}${clipAttr(item.clip, defs)}/>`
    case 'image':
      return `<image x="${n(item.x)}" y="${n(item.y)}" width="${n(item.w)}" height="${n(item.h)}" href="${escapeXml(item.src)}"${clipAttr(item.clip, defs)}/>`
    case 'poly':
      return `<polyline fill="none" stroke="${escapeXml(item.color)}" stroke-width="${n(item.width)}" points="${item.points.map((p) => `${n(p[0])},${n(p[1])}`).join(' ')}"${clipAttr(item.clip, defs)}/>`
    case 'dot':
      return `<circle cx="${n(item.x)}" cy="${n(item.y)}" r="${n(item.r)}" fill="${escapeXml(item.color)}"${clipAttr(item.clip, defs)}/>`
    case 'text': {
      // Measured in pixels (the canvas font size), laid out in points.
      const font = fontOf(item)
      const measurePt = (text: string) => measure(text, font) / PX_PER_PT
      const padLeft = item.padding + (item.hAlign === 'right' ? 0 : item.indent)
      const padRight = item.padding + (item.hAlign === 'right' ? item.indent : 0)
      const width = Math.max(1, item.box.width - padLeft - padRight)
      const lines = item.wrap ? wrapLines(item.text, width, font, (t) => measurePt(t)) : item.text.split(/\r?\n/)
      const lineHeight = item.font.size * 1.15
      const total = lines.length * lineHeight
      const top = item.vAlign === 'top' ? item.box.y : item.vAlign === 'middle' ? item.box.y + (item.box.height - total) / 2 : item.box.y + item.box.height - total
      const x = item.hAlign === 'left' ? item.box.x + padLeft : item.hAlign === 'right' ? item.box.x + item.box.width - padRight : item.box.x + padLeft + width / 2
      const anchor = item.hAlign === 'left' ? 'start' : item.hAlign === 'right' ? 'end' : 'middle'
      const deco = [item.font.underline ? 'underline' : '', item.font.strike ? 'line-through' : ''].filter(Boolean).join(' ')
      const spans = lines.map((line, i) => `<tspan x="${n(x)}" y="${n(top + i * lineHeight + item.font.size * 0.92)}">${escapeXml(line)}</tspan>`).join('')
      return `<text font-family="${escapeXml(`${item.font.family}, Calibri, Arial, sans-serif`)}" font-size="${n(item.font.size)}" fill="${escapeXml(item.color)}" text-anchor="${anchor}"${item.font.bold ? ' font-weight="bold"' : ''}${item.font.italic ? ' font-style="italic"' : ''}${deco ? ` text-decoration="${deco}"` : ''} xml:space="preserve"${clipAttr(item.clip, defs)}>${spans}</text>`
    }
    default:
      return ''
  }
}

/**
 * The laid-out range as an SVG document stretched to `widthPx` x `heightPx`
 * (Excel stretches a linked picture to its box). `scale` multiplies the
 * document's pixel size for sharper rasterising.
 */
export function layoutSvg(layout: PageLayout, widthPx: number, heightPx: number, options: { measure?: Measure; scale?: number; border?: string | null } = {}): string {
  const defs: string[] = []
  const body = layout.items.map((item) => itemSvg(item, defs, options.measure ?? roughMeasure)).join('')
  const scale = options.scale ?? 1
  const border = options.border ? `<rect x="0" y="0" width="${n(layout.width)}" height="${n(layout.height)}" fill="none" stroke="${escapeXml(options.border)}" stroke-width="1"/>` : ''
  return `<svg xmlns="http://www.w3.org/2000/svg" width="${n(widthPx * scale)}" height="${n(heightPx * scale)}" viewBox="0 0 ${n(Math.max(1, layout.width))} ${n(Math.max(1, layout.height))}" preserveAspectRatio="none">`
    + `<rect x="0" y="0" width="${n(layout.width)}" height="${n(layout.height)}" fill="#fff"/>`
    + (defs.length ? `<defs>${defs.join('')}</defs>` : '') + body + border + '</svg>'
}
