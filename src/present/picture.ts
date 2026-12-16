/**
 * "Copy as › Picture" and the picture flavour of "Table for PowerPoint/Word": the
 * selected cells drawn as the print pipeline lays them out (src/print/layout.ts:
 * number formats, fonts, fills, borders, merges, conditional-format bars and
 * icons, charts and pictures over the cells), onto a canvas at 2× and saved as
 * PNG. No gridlines or headings, as Excel's "Copy as Picture › As shown when
 * printed". Browser only.
 */
import type { Injector, Workbook, Worksheet } from '@univerjs/presets'
import { layoutPage, type Item, type PageLayout } from '../print/layout'
import type { Page } from '../print/paginate'
import { canvasPng } from '../print/raster'
import { sheetSource } from '../print/source'
import { safeImageSrc } from '../print/html'
import { safeCssColor } from '../security/css-color'
import type { CellRect } from '../io/tables-live'

/** The range laid out as one page exactly its own size (points). */
export function rangeLayout(injector: Injector | null, workbook: Workbook, worksheet: Worksheet, rect: CellRect): PageLayout {
  const source = sheetSource(injector, workbook, worksheet)
  let width = 0
  let height = 0
  for (let c = rect.startColumn; c <= rect.endColumn; c++) width += source.columnWidth(c)
  for (let r = rect.startRow; r <= rect.endRow; r++) height += source.rowHeight(r)
  const box = { x: 0, y: 0, width, height }
  const page: Page = {
    index: 0, number: 1, area: 0,
    rows: { start: rect.startRow, end: rect.endRow },
    columns: { start: rect.startColumn, end: rect.endColumn },
    titleRows: null, titleColumns: null, scale: 1,
    paper: { width, height }, body: box, content: box, headings: { width: 0, height: 0 },
  }
  return layoutPage(source, {}, page, { hf: { page: 1, pages: 1, date: new Date(), file: '', sheet: worksheet.getName() }, pageOfSheet: 0 })
}

function loadImage(src: string): Promise<HTMLImageElement | null> {
  const safe = safeImageSrc(src)
  if (!safe) return Promise.resolve(null)
  return new Promise((resolve) => {
    const image = new Image()
    image.onload = () => resolve(image)
    image.onerror = () => resolve(null)
    image.src = safe
  })
}

function withClip(ctx: CanvasRenderingContext2D, clip: { x: number; y: number; width: number; height: number } | undefined, draw: () => void): void {
  ctx.save()
  if (clip) {
    ctx.beginPath()
    ctx.rect(clip.x, clip.y, clip.width, clip.height)
    ctx.clip()
  }
  draw()
  ctx.restore()
}

function drawText(ctx: CanvasRenderingContext2D, item: Extract<Item, { t: 'text' }>): void {
  const { font, box } = item
  ctx.font = `${font.italic ? 'italic ' : ''}${font.bold ? 'bold ' : ''}${font.size}px "${font.family.replace(/["\\]/g, '')}", Arial, sans-serif`
  ctx.fillStyle = safeCssColor(item.color, '#000000')
  ctx.textBaseline = 'alphabetic'
  const inner = box.width - item.padding * 2 - item.indent
  const lines: string[] = []
  for (const paragraph of item.text.split(/\r?\n/)) {
    if (!item.wrap) {
      lines.push(paragraph)
      continue
    }
    let line = ''
    for (const word of paragraph.split(/(\s+)/)) {
      if (line && ctx.measureText(line + word).width > inner) {
        lines.push(line.trimEnd())
        line = word.trimStart()
      } else line += word
    }
    lines.push(line)
  }
  const lineHeight = font.size * 1.2
  const total = lines.length * lineHeight
  const top = item.vAlign === 'top' ? box.y + 1 : item.vAlign === 'middle' ? box.y + (box.height - total) / 2 : box.y + box.height - total - 1
  lines.forEach((line, i) => {
    const w = ctx.measureText(line).width
    const x = item.hAlign === 'left' ? box.x + item.padding + item.indent : item.hAlign === 'right' ? box.x + box.width - item.padding - item.indent - w : box.x + (box.width - w) / 2
    const baseline = top + i * lineHeight + (lineHeight - font.size) / 2 + font.size * 0.8
    ctx.fillText(line, x, baseline)
    if (font.underline || font.strike) {
      ctx.fillRect(x, font.underline ? baseline + 1.5 : baseline - font.size * 0.3, w, Math.max(0.5, font.size / 14))
    }
  })
}

/** Draws a laid-out page (points) onto a canvas at `scale` device pixels per point; PNG bytes. */
export async function layoutPng(layout: PageLayout, scale = 2): Promise<Uint8Array | null> {
  const canvas = document.createElement('canvas')
  canvas.width = Math.max(1, Math.ceil(layout.width * scale))
  canvas.height = Math.max(1, Math.ceil(layout.height * scale))
  const ctx = canvas.getContext('2d')
  if (!ctx) return null
  ctx.scale(scale, scale)
  ctx.fillStyle = '#ffffff'
  ctx.fillRect(0, 0, layout.width, layout.height)
  const images = new Map<string, HTMLImageElement | null>()
  for (const item of layout.items) if (item.t === 'image' && !images.has(item.src)) images.set(item.src, await loadImage(item.src))
  for (const item of layout.items) {
    switch (item.t) {
      case 'rect':
        withClip(ctx, item.clip, () => {
          ctx.fillStyle = safeCssColor(item.fill, 'transparent')
          ctx.fillRect(item.x, item.y, item.w, item.h)
        })
        break
      case 'line':
        withClip(ctx, item.clip, () => {
          ctx.strokeStyle = safeCssColor(item.color, '#000000')
          ctx.lineWidth = item.width
          ctx.setLineDash(item.dash ?? [])
          ctx.beginPath()
          ctx.moveTo(item.x1, item.y1)
          ctx.lineTo(item.x2, item.y2)
          ctx.stroke()
        })
        break
      case 'text':
        withClip(ctx, item.clip, () => drawText(ctx, item))
        break
      case 'image': {
        const image = images.get(item.src)
        if (image) withClip(ctx, item.clip, () => ctx.drawImage(image, item.x, item.y, item.w, item.h))
        break
      }
      case 'poly':
        withClip(ctx, item.clip, () => {
          ctx.strokeStyle = safeCssColor(item.color, '#000000')
          ctx.lineWidth = item.width
          ctx.lineJoin = 'round'
          ctx.beginPath()
          item.points.forEach(([x, y], i) => (i ? ctx.lineTo(x, y) : ctx.moveTo(x, y)))
          ctx.stroke()
        })
        break
      case 'dot':
        withClip(ctx, item.clip, () => {
          ctx.fillStyle = safeCssColor(item.color, '#000000')
          ctx.beginPath()
          ctx.arc(item.x, item.y, item.r, 0, Math.PI * 2)
          ctx.fill()
        })
        break
      case 'hf':
        break
    }
  }
  try {
    return await canvasPng(canvas)
  } catch {
    // A picture from another site without CORS taints the canvas.
    return null
  }
}
