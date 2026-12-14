/**
 * Browser helpers for the PDF writer (src/print/pdf.ts): text the standard PDF
 * fonts cannot encode drawn as a picture, and image URLs turned into PNG bytes.
 * Shared by printing (runtime.ts) and notebook export (src/notebook).
 */
import type { RasterRequest } from './pdf'

export function canvasPng(canvas: HTMLCanvasElement): Promise<Uint8Array | null> {
  return new Promise((resolve) => {
    canvas.toBlob((blob) => {
      if (!blob) resolve(null)
      else void blob.arrayBuffer().then((buffer) => resolve(new Uint8Array(buffer)))
    }, 'image/png')
  })
}

/** Text the PDF's standard fonts cannot encode, drawn as a picture at 3x. */
export async function rasterizeText(request: RasterRequest): Promise<Uint8Array | null> {
  const { clip, box, font, resolution } = request
  const canvas = document.createElement('canvas')
  canvas.width = Math.max(1, Math.ceil(clip.width * resolution))
  canvas.height = Math.max(1, Math.ceil(clip.height * resolution))
  const ctx = canvas.getContext('2d')
  if (!ctx) return null
  ctx.scale(resolution, resolution)
  ctx.translate(-clip.x, -clip.y)
  // Canvas units here are points; a font size in pt must be drawn in the same units.
  ctx.font = `${font.italic ? 'italic ' : ''}${font.bold ? 'bold ' : ''}${font.size}px "${font.family}", sans-serif`
  ctx.fillStyle = request.color
  ctx.textBaseline = 'alphabetic'
  const inner = box.width - request.padding * 2 - request.indent
  const words = request.text.split(/\r?\n/)
  const lines: string[] = []
  for (const paragraph of words) {
    if (!request.wrap) {
      lines.push(paragraph)
      continue
    }
    let line = ''
    for (const ch of paragraph) {
      if (line && ctx.measureText(line + ch).width > inner) {
        lines.push(line)
        line = ch
      } else line += ch
    }
    lines.push(line)
  }
  const lineHeight = font.size * 1.2
  const total = lines.length * lineHeight
  const top = request.vAlign === 'top' ? box.y + 1 : request.vAlign === 'middle' ? box.y + (box.height - total) / 2 : box.y + box.height - total - 1
  lines.forEach((line, i) => {
    const width = ctx.measureText(line).width
    const x = request.hAlign === 'left' ? box.x + request.padding + request.indent : request.hAlign === 'right' ? box.x + box.width - request.padding - request.indent - width : box.x + (box.width - width) / 2
    ctx.fillText(line, x, top + i * lineHeight + (lineHeight - font.size) / 2 + font.size * 0.8)
  })
  return canvasPng(canvas)
}

/** Any image URL (SVG icons, GIF, WebP, remote pictures) as PNG bytes. */
export async function loadImageBytes(src: string): Promise<{ bytes: Uint8Array; type: 'png' } | null> {
  const image = new Image()
  image.crossOrigin = 'anonymous'
  const loaded = new Promise<boolean>((resolve) => {
    image.onload = () => resolve(true)
    image.onerror = () => resolve(false)
  })
  image.src = src
  if (!(await loaded)) return null
  const width = image.naturalWidth || 64
  const height = image.naturalHeight || 64
  // Vector icons are small; draw them large enough to stay sharp.
  const factor = /^data:image\/svg/.test(src) ? Math.max(1, Math.ceil(96 / Math.max(width, height))) : 1
  const canvas = document.createElement('canvas')
  canvas.width = width * factor
  canvas.height = height * factor
  const ctx = canvas.getContext('2d')
  if (!ctx) return null
  ctx.drawImage(image, 0, 0, canvas.width, canvas.height)
  try {
    const bytes = await canvasPng(canvas)
    return bytes ? { bytes, type: 'png' } : null
  } catch {
    // A picture from another site without CORS taints the canvas.
    return null
  }
}
