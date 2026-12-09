/**
 * Writes laid-out pages as a PDF with pdf-lib: cell text as real text in the
 * PDF's 14 standard fonts (Helvetica, Times or Courier, with bold and italic
 * variants picked from the cell's font), fills and borders as vector paths,
 * pictures and charts as embedded PNG/JPEG images.
 *
 * Known limit: the standard fonts only cover Windows-1252 ("WinAnsi") text.
 * A cell with other characters (CJK, Greek, emoji...) is drawn as a picture of
 * its text at 3x resolution when a rasteriser is given (the browser passes
 * one), otherwise those characters print as "?". No font files are loaded.
 *
 * pdf-lib is only imported here, and this module only from the lazily loaded
 * print runtime, so it never reaches the main bundle.
 */
import type { Color, PDFDocument, PDFFont, PDFImage, PDFPage } from 'pdf-lib'
import { DEFAULT_HF_SIZE, type HFRun } from './headerfooter'
import type { Item, PageLayout, PrintFont } from './layout'
import type { Rect } from './paginate'

type PdfLib = typeof import('pdf-lib')

export interface RasterRequest {
  text: string
  font: PrintFont
  color: string
  /** Box the text is aligned in and the visible part of it, in points. */
  box: Rect
  clip: Rect
  hAlign: 'left' | 'center' | 'right'
  vAlign: 'top' | 'middle' | 'bottom'
  wrap: boolean
  padding: number
  indent: number
  /** Device pixels per point. */
  resolution: number
}

export interface PdfOptions {
  title?: string
  author?: string
  /** Draws text the standard fonts cannot encode; PNG bytes of the clip box. */
  rasterize?: (request: RasterRequest) => Promise<Uint8Array | null>
  /** Turns an image URL into PNG or JPEG bytes. Data URLs of PNG and JPEG work without it. */
  loadImage?: (src: string) => Promise<{ bytes: Uint8Array; type: 'png' | 'jpg' } | null>
  /** Fixed creation date (tests). */
  date?: Date
}

export const RASTER_RESOLUTION = 3

/** Characters of Windows-1252 above 0x7F that are not Latin-1 (what the standard fonts can encode besides Latin-1). */
const WIN_ANSI_EXTRA = new Set('€‚ƒ„…†‡ˆ‰Š‹ŒŽ‘’“”•–—˜™š›œžŸ')

export function isWinAnsi(text: string): boolean {
  for (const ch of text) {
    const code = ch.codePointAt(0)!
    if (code === 10 || code === 9) continue
    if ((code >= 0x20 && code <= 0x7e) || (code >= 0xa0 && code <= 0xff)) continue
    if (WIN_ANSI_EXTRA.has(ch)) continue
    return false
  }
  return true
}

function toWinAnsi(text: string): string {
  let out = ''
  for (const ch of text) out += ch === '\t' ? ' ' : isWinAnsi(ch) ? ch : '?'
  return out
}

export type StandardFamily = 'Helvetica' | 'Times' | 'Courier'

export function standardFamily(family: string): StandardFamily {
  const lower = family.toLowerCase()
  if (/courier|mono|consol|lucida console/.test(lower)) return 'Courier'
  if (/times|georgia|garamond|cambria|book antiqua|palatino|serif/.test(lower) && !/sans/.test(lower)) return 'Times'
  return 'Helvetica'
}

export function standardFontName(family: string, bold: boolean, italic: boolean): string {
  const base = standardFamily(family)
  if (base === 'Times') return bold && italic ? 'Times-BoldItalic' : bold ? 'Times-Bold' : italic ? 'Times-Italic' : 'Times-Roman'
  // Helvetica and Courier slant as "Oblique".
  return bold && italic ? `${base}-BoldOblique` : bold ? `${base}-Bold` : italic ? `${base}-Oblique` : base
}

/** "#rrggbb", "#rgb", "rgb(…)" or "rgba(…)" -> components 0..1 and opacity. */
export function parseColor(input: string | undefined): { r: number; g: number; b: number; a: number } {
  const text = (input ?? '').trim().toLowerCase()
  let m = /^#([0-9a-f]{6})([0-9a-f]{2})?$/.exec(text)
  if (m) {
    const v = parseInt(m[1], 16)
    return { r: (v >> 16) / 255, g: ((v >> 8) & 255) / 255, b: (v & 255) / 255, a: m[2] ? parseInt(m[2], 16) / 255 : 1 }
  }
  m = /^#([0-9a-f])([0-9a-f])([0-9a-f])$/.exec(text)
  if (m) return { r: parseInt(m[1] + m[1], 16) / 255, g: parseInt(m[2] + m[2], 16) / 255, b: parseInt(m[3] + m[3], 16) / 255, a: 1 }
  m = /^rgba?\(([^)]+)\)$/.exec(text)
  if (m) {
    const [r, g, b, a = '1'] = m[1].split(/[,\s/]+/).filter(Boolean)
    return { r: Number(r) / 255, g: Number(g) / 255, b: Number(b) / 255, a: Number(a) }
  }
  if (text === 'white') return { r: 1, g: 1, b: 1, a: 1 }
  if (text === 'transparent') return { r: 0, g: 0, b: 0, a: 0 }
  return { r: 0, g: 0, b: 0, a: 1 }
}

function decodeDataUrl(src: string): { bytes: Uint8Array; type: 'png' | 'jpg' } | null {
  const m = /^data:image\/(png|jpe?g);base64,(.*)$/i.exec(src)
  if (!m) return null
  const binary = atob(m[2])
  const bytes = new Uint8Array(binary.length)
  for (let i = 0; i < binary.length; i++) bytes[i] = binary.charCodeAt(i)
  return { bytes, type: m[1].toLowerCase() === 'png' ? 'png' : 'jpg' }
}

/** Splits text into the lines it prints as: at line breaks, and at the box width when it wraps. */
export function breakLines(text: string, width: number, wrap: boolean, measure: (text: string) => number): string[] {
  const paragraphs = text.split(/\r?\n/)
  if (!wrap) return paragraphs
  const lines: string[] = []
  for (const paragraph of paragraphs) {
    if (!paragraph) {
      lines.push('')
      continue
    }
    const words = paragraph.split(/(\s+)/)
    let line = ''
    for (const word of words) {
      const candidate = line + word
      if (!line || measure(candidate) <= width) {
        line = candidate
        // A single word longer than the box is broken between characters.
        while (measure(line) > width && line.length > 1) {
          let cut = line.length - 1
          while (cut > 1 && measure(line.slice(0, cut)) > width) cut--
          lines.push(line.slice(0, cut))
          line = line.slice(cut)
        }
        continue
      }
      lines.push(line.trimEnd())
      line = word.trimStart()
    }
    lines.push(line.trimEnd())
  }
  return lines
}

export const LINE_HEIGHT = 1.2
/** Ascent of the standard fonts as a share of the font size (roughly; Helvetica 0.718, Times 0.683). */
const ASCENT = 0.75

export async function writePdf(layouts: PageLayout[], options: PdfOptions = {}): Promise<Uint8Array> {
  const lib: PdfLib = await import('pdf-lib')
  const doc: PDFDocument = await lib.PDFDocument.create()
  const date = options.date ?? new Date()
  if (options.title) doc.setTitle(options.title)
  if (options.author) doc.setAuthor(options.author)
  doc.setCreator('Spreadsheet')
  doc.setProducer('Spreadsheet (pdf-lib)')
  doc.setCreationDate(date)
  doc.setModificationDate(date)

  const fonts = new Map<string, PDFFont>()
  const fontFor = async (family: string, bold: boolean, italic: boolean): Promise<PDFFont> => {
    const name = standardFontName(family, bold, italic)
    let font = fonts.get(name)
    if (!font) {
      font = await doc.embedFont(name as never)
      fonts.set(name, font)
    }
    return font
  }
  const images = new Map<string, Promise<PDFImage | null>>()
  const imageFor = (src: string): Promise<PDFImage | null> => {
    let image = images.get(src)
    if (!image) {
      image = (async () => {
        try {
          const data = decodeDataUrl(src) ?? (await options.loadImage?.(src)) ?? null
          if (!data) return null
          return data.type === 'png' ? await doc.embedPng(data.bytes) : await doc.embedJpg(data.bytes)
        } catch {
          return null
        }
      })()
      images.set(src, image)
    }
    return image
  }

  for (const layout of layouts) {
    const page = doc.addPage([layout.width, layout.height])
    const H = layout.height
    for (const item of layout.items) await drawItem(lib, page, H, item, fontFor, imageFor, options)
  }
  return doc.save({ useObjectStreams: true })
}

function rgbOf(lib: PdfLib, color: string): { color: Color; opacity: number } {
  const c = parseColor(color)
  return { color: lib.rgb(Math.min(1, Math.max(0, c.r)), Math.min(1, Math.max(0, c.g)), Math.min(1, Math.max(0, c.b))), opacity: c.a }
}

function withClip(lib: PdfLib, page: PDFPage, H: number, clip: Rect | undefined, draw: () => void): void {
  if (!clip) {
    draw()
    return
  }
  page.pushOperators(lib.pushGraphicsState(), lib.rectangle(clip.x, H - clip.y - clip.height, clip.width, clip.height), lib.clip(), lib.endPath())
  draw()
  page.pushOperators(lib.popGraphicsState())
}

async function drawItem(
  lib: PdfLib, page: PDFPage, H: number, item: Item,
  fontFor: (family: string, bold: boolean, italic: boolean) => Promise<PDFFont>,
  imageFor: (src: string) => Promise<PDFImage | null>,
  options: PdfOptions,
): Promise<void> {
  switch (item.t) {
    case 'rect': {
      const { color, opacity } = rgbOf(lib, item.fill)
      if (opacity <= 0) return
      withClip(lib, page, H, item.clip, () => page.drawRectangle({ x: item.x, y: H - item.y - item.h, width: item.w, height: item.h, color, opacity }))
      return
    }
    case 'line': {
      const { color, opacity } = rgbOf(lib, item.color)
      withClip(lib, page, H, item.clip, () => page.drawLine({
        start: { x: item.x1, y: H - item.y1 }, end: { x: item.x2, y: H - item.y2 }, thickness: item.width, color, opacity,
        dashArray: item.dash, lineCap: item.dash ? lib.LineCapStyle.Butt : undefined,
      }))
      return
    }
    case 'image': {
      const image = await imageFor(item.src)
      if (!image) return
      withClip(lib, page, H, item.clip, () => page.drawImage(image, { x: item.x, y: H - item.y - item.h, width: item.w, height: item.h }))
      return
    }
    case 'poly': {
      if (item.points.length < 2) return
      const { color, opacity } = rgbOf(lib, item.color)
      const path = item.points.map(([x, y], i) => `${i ? 'L' : 'M'}${x} ${y}`).join(' ')
      withClip(lib, page, H, item.clip, () => page.drawSvgPath(path, { x: 0, y: H, borderColor: color, borderWidth: item.width, borderOpacity: opacity }))
      return
    }
    case 'dot': {
      const { color, opacity } = rgbOf(lib, item.color)
      withClip(lib, page, H, item.clip, () => page.drawCircle({ x: item.x, y: H - item.y, size: item.r, color, opacity }))
      return
    }
    case 'text':
      await drawText(lib, page, H, item, fontFor, options)
      return
    case 'hf':
      await drawHeaderFooter(lib, page, H, item, fontFor)
      return
  }
}

async function drawText(
  lib: PdfLib, page: PDFPage, H: number, item: Extract<Item, { t: 'text' }>,
  fontFor: (family: string, bold: boolean, italic: boolean) => Promise<PDFFont>, options: PdfOptions,
): Promise<void> {
  if (!item.clip.width || !item.clip.height) return
  if (!isWinAnsi(item.text) && options.rasterize) {
    const png = await options.rasterize({ ...item, resolution: RASTER_RESOLUTION }).catch(() => null)
    if (png) {
      const image = await page.doc.embedPng(png)
      page.drawImage(image, { x: item.clip.x, y: H - item.clip.y - item.clip.height, width: item.clip.width, height: item.clip.height })
      return
    }
  }
  const font = await fontFor(item.font.family, item.font.bold, item.font.italic)
  const size = item.font.size
  const text = toWinAnsi(item.text)
  const measure = (value: string) => font.widthOfTextAtSize(value, size)
  const inner = item.box.width - item.padding * 2 - item.indent
  const lines = breakLines(text, Math.max(1, inner), item.wrap, measure)
  const lineHeight = size * LINE_HEIGHT
  const total = lines.length * lineHeight
  const top = item.vAlign === 'top'
    ? item.box.y + 1
    : item.vAlign === 'middle'
      ? item.box.y + (item.box.height - total) / 2
      : item.box.y + item.box.height - total - 1
  const { color, opacity } = rgbOf(lib, item.color)
  withClip(lib, page, H, item.clip, () => {
    lines.forEach((line, i) => {
      if (!line) return
      const width = measure(line)
      const x = item.hAlign === 'left'
        ? item.box.x + item.padding + item.indent
        : item.hAlign === 'right'
          ? item.box.x + item.box.width - item.padding - item.indent - width
          : item.box.x + (item.box.width - width) / 2
      const baseline = top + i * lineHeight + (lineHeight - size) / 2 + size * ASCENT
      page.drawText(line, { x, y: H - baseline, size, font, color, opacity })
      const thickness = Math.max(0.4, size / 18)
      if (item.font.underline) page.drawLine({ start: { x, y: H - baseline - size * 0.12 }, end: { x: x + width, y: H - baseline - size * 0.12 }, thickness, color, opacity })
      if (item.font.strike) page.drawLine({ start: { x, y: H - baseline + size * 0.28 }, end: { x: x + width, y: H - baseline + size * 0.28 }, thickness, color, opacity })
    })
  })
}

async function drawHeaderFooter(
  lib: PdfLib, page: PDFPage, H: number, item: Extract<Item, { t: 'hf' }>,
  fontFor: (family: string, bold: boolean, italic: boolean) => Promise<PDFFont>,
): Promise<void> {
  // Split runs into lines at line breaks.
  const lines: HFRun[][] = [[]]
  for (const run of item.runs) {
    run.text.split('\n').forEach((part, i) => {
      if (i > 0) lines.push([])
      if (part) lines[lines.length - 1].push({ ...run, text: part })
    })
  }
  const sizeOf = (run: HFRun) => (run.size ?? DEFAULT_HF_SIZE) * item.scale * (run.superscript || run.subscript ? 0.7 : 1)
  const heights = lines.map((runs) => Math.max(DEFAULT_HF_SIZE * item.scale, ...runs.map(sizeOf)) * LINE_HEIGHT)
  const total = heights.reduce((a, b) => a + b, 0)
  let y = item.anchor === 'top' ? item.y : item.y - total
  for (const [index, runs] of lines.entries()) {
    const placed = await Promise.all(runs.map(async (run) => {
      const font = await fontFor(run.font ?? 'Calibri', !!run.bold, !!run.italic)
      const size = sizeOf(run)
      const text = toWinAnsi(run.text)
      return { run, font, size, text, width: font.widthOfTextAtSize(text, size) }
    }))
    const width = placed.reduce((sum, p) => sum + p.width, 0)
    let x = item.align === 'left' ? item.x : item.align === 'right' ? item.x + item.w - width : item.x + (item.w - width) / 2
    const lineHeight = heights[index]
    const fontSize = lineHeight / LINE_HEIGHT
    const baseline = y + (lineHeight - fontSize) / 2 + fontSize * ASCENT
    for (const p of placed) {
      const { color } = rgbOf(lib, p.run.color ?? '#000000')
      const rise = p.run.superscript ? p.size * 0.5 : p.run.subscript ? -p.size * 0.2 : 0
      page.drawText(p.text, { x, y: H - baseline + rise, size: p.size, font: p.font, color })
      if (p.run.underline) {
        const thickness = Math.max(0.4, p.size / 18)
        page.drawLine({ start: { x, y: H - baseline - p.size * 0.12 }, end: { x: x + p.width, y: H - baseline - p.size * 0.12 }, thickness, color })
        if (p.run.underline === 'double') page.drawLine({ start: { x, y: H - baseline - p.size * 0.24 }, end: { x: x + p.width, y: H - baseline - p.size * 0.24 }, thickness, color })
      }
      if (p.run.strike) page.drawLine({ start: { x, y: H - baseline + p.size * 0.28 }, end: { x: x + p.width, y: H - baseline + p.size * 0.28 }, thickness: Math.max(0.4, p.size / 18), color })
      x += p.width
    }
    y += lineHeight
  }
}
