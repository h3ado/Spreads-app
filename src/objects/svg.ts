/**
 * Shapes and form controls as standalone SVG documents: used for printing and
 * PDF, and for the shape body on screen. Text is laid out here (wrapped lines
 * as <text> elements) so the result needs no HTML inside SVG, which canvases
 * refuse to export. Pure: text width comes from the `measure` passed in.
 */
import { safeCssColor } from '../security/css-color'
import { arrowHeadPath, dashArray, PX_PER_PT, shapeGeometry } from './geometry'
import { type ControlSpec, LINE_KINDS, type ShapeSpec, type ShapeText } from './model'

export type Measure = (text: string, font: string) => number

/** Rough width when no canvas is around (tests, workers): average glyph is ~0.52 em. */
export const roughMeasure: Measure = (text, font) => {
  const size = Number(/(\d+(?:\.\d+)?)px/.exec(font)?.[1] ?? 14)
  return text.length * size * (/bold/.test(font) ? 0.56 : 0.52)
}

let canvasMeasure: Measure | null = null
/** Canvas text measuring when a DOM is present, otherwise the rough estimate. */
export function defaultMeasure(): Measure {
  if (canvasMeasure) return canvasMeasure
  if (typeof document === 'undefined') return roughMeasure
  const ctx = document.createElement('canvas').getContext('2d')
  if (!ctx) return roughMeasure
  canvasMeasure = (text, font) => {
    ctx.font = font
    return ctx.measureText(text).width
  }
  return canvasMeasure
}

export function escapeXml(text: string): string {
  return text.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;')
}

const f = (n: number) => (Math.round(n * 100) / 100).toString()

export function cssFont(text: Pick<ShapeText, 'font' | 'size' | 'bold' | 'italic'>, scale = 1): string {
  return `${text.italic ? 'italic ' : ''}${text.bold ? 'bold ' : ''}${f(text.size * PX_PER_PT * scale)}px ${JSON.stringify(text.font)}, Calibri, Arial, sans-serif`
}

/** Breaks text into lines that fit `width`, keeping explicit line breaks. */
export function wrapLines(text: string, width: number, font: string, measure: Measure): string[] {
  const out: string[] = []
  for (const paragraph of text.split(/\r?\n/)) {
    const words = paragraph.split(/(\s+)/).filter((w) => w !== '')
    let line = ''
    for (const word of words) {
      const next = line + word
      if (line && measure(next.trimEnd(), font) > width) {
        out.push(line.trimEnd())
        line = word.trimStart()
      } else {
        line = next
      }
      // A single word wider than the box is broken by characters.
      while (line.trim() && measure(line.trimEnd(), font) > width && line.trimEnd().length > 1) {
        line = line.trimEnd()
        let cut = line.length - 1
        while (cut > 1 && measure(line.slice(0, cut), font) > width) cut--
        out.push(line.slice(0, cut))
        line = line.slice(cut)
      }
    }
    out.push(line.trimEnd())
  }
  return out
}

/** SVG text lines for a box: alignment, vertical alignment, wrapping. */
export function textSvg(t: ShapeText, box: { x: number; y: number; width: number; height: number }, measure: Measure, inset = 7): string {
  if (!t.text) return ''
  const font = cssFont(t)
  const sizePx = t.size * PX_PER_PT
  const lineHeight = sizePx * 1.2
  const inner = { x: box.x + inset, y: box.y + inset * 0.5, width: Math.max(1, box.width - inset * 2), height: Math.max(1, box.height - inset) }
  const lines = wrapLines(t.text, inner.width, font, measure)
  const total = lines.length * lineHeight
  const top = t.vAlign === 'top' ? inner.y : t.vAlign === 'bottom' ? inner.y + inner.height - total : inner.y + (inner.height - total) / 2
  const x = t.align === 'left' ? inner.x : t.align === 'right' ? inner.x + inner.width : inner.x + inner.width / 2
  const anchor = t.align === 'left' ? 'start' : t.align === 'right' ? 'end' : 'middle'
  const attrs = [
    `font-family="${escapeXml(`${t.font}, Calibri, Arial, sans-serif`)}"`,
    `font-size="${f(sizePx)}"`,
    `fill="${escapeXml(safeCssColor(t.color, '#000000'))}"`,
    `text-anchor="${anchor}"`,
    t.bold ? 'font-weight="bold"' : '',
    t.italic ? 'font-style="italic"' : '',
    t.underline ? 'text-decoration="underline"' : '',
  ].filter(Boolean).join(' ')
  const spans = lines.map((line, i) => `<tspan x="${f(x)}" y="${f(top + i * lineHeight + sizePx * 0.93)}">${escapeXml(line) || ' '}</tspan>`).join('')
  return `<text ${attrs} xml:space="preserve">${spans}</text>`
}

/** The shape's drawing (outline, fill, arrow heads, shadow, text) as SVG elements in its unrotated w x h box. */
export function shapeBody(spec: ShapeSpec, w: number, h: number, measure: Measure = roughMeasure): string {
  const g = shapeGeometry(spec, w, h)
  const lineWidth = spec.lineWidth * PX_PER_PT
  // Colours from the drawing's data: plain colour syntax only (src/security/css-color.ts).
  const stroke = spec.line && lineWidth > 0 ? safeCssColor(spec.line, '#000000') : null
  const dash = stroke ? dashArray(spec.dash, lineWidth) : null
  const fill = g.open || LINE_KINDS.has(spec.kind) ? null : safeCssColor(spec.fill, null)
  const opacity = fill && spec.fillTransparency ? ` fill-opacity="${f(1 - spec.fillTransparency)}"` : ''
  const strokeAttrs = stroke ? ` stroke="${escapeXml(stroke)}" stroke-width="${f(lineWidth)}" stroke-linejoin="round"${dash ? ` stroke-dasharray="${dash}"` : ''}` : ''
  const parts: string[] = []
  if (spec.shadow) {
    parts.push(`<path d="${g.path}" transform="translate(3 3)" fill="${g.open ? 'none' : 'rgba(0,0,0,0.28)'}"${g.open ? ` stroke="rgba(0,0,0,0.28)" stroke-width="${f(lineWidth)}"` : ''}/>`)
  }
  parts.push(`<path d="${g.path}" fill="${fill ? escapeXml(fill) : 'none'}"${opacity}${strokeAttrs}/>`)
  if (g.ends && stroke) {
    for (const [type, end] of [[spec.headEnd ?? 'none', g.ends.head], [spec.tailEnd ?? 'none', g.ends.tail]] as const) {
      const head = arrowHeadPath(type, end, lineWidth)
      if (!head) continue
      parts.push(head.filled
        ? `<path d="${head.path}" fill="${escapeXml(stroke)}" stroke="${escapeXml(stroke)}" stroke-width="${f(Math.min(lineWidth, 1))}"/>`
        : `<path d="${head.path}" fill="none" stroke="${escapeXml(stroke)}" stroke-width="${f(lineWidth)}" stroke-linecap="round" stroke-linejoin="round"/>`)
    }
  }
  if (spec.text?.text && !g.open) parts.push(textSvg(spec.text, g.textBox, measure))
  return parts.join('')
}

/** Rotation and flips around the box centre, as an SVG transform (empty when none). */
export function shapeTransform(spec: Pick<ShapeSpec, 'flipH' | 'flipV'>, w: number, h: number, rotation = 0): string {
  const parts: string[] = []
  if (rotation) parts.push(`rotate(${f(rotation)} ${f(w / 2)} ${f(h / 2)})`)
  if (spec.flipH || spec.flipV) parts.push(`translate(${spec.flipH ? f(w) : 0} ${spec.flipV ? f(h) : 0}) scale(${spec.flipH ? -1 : 1} ${spec.flipV ? -1 : 1})`)
  return parts.join(' ')
}

/** Room around the box so outlines, arrow heads, shadows and rotated corners are not cut off. */
export function bleedOf(spec: ShapeSpec, w: number, h: number, rotation = 0): number {
  const stroke = spec.lineWidth * PX_PER_PT
  let bleed = stroke * 4 + (spec.shadow ? 4 : 0) + 2
  if (rotation) bleed += Math.max(0, Math.hypot(w, h) / 2 - Math.min(w, h) / 2)
  if (spec.kind === 'callout') {
    // The tail usually points outside the box.
    const tx = w / 2 + (w * (spec.adjust?.adj1 ?? -20833)) / 100000
    const ty = h / 2 + (h * (spec.adjust?.adj2 ?? 62500)) / 100000
    bleed += Math.max(0, -tx, tx - w, -ty, ty - h)
  }
  return Math.ceil(bleed)
}

/**
 * A whole SVG document for a shape, sized `w` x `h` (pixels) plus `bleed` on
 * every side. `rotation` (degrees clockwise) is for printing: on screen Univer
 * turns the whole box.
 */
export function shapeSvg(spec: ShapeSpec, w: number, h: number, options: { measure?: Measure; scale?: number; rotation?: number } = {}): { svg: string; bleed: number } {
  const rotation = options.rotation ?? 0
  const bleed = bleedOf(spec, w, h, rotation)
  const scale = options.scale ?? 1
  const W = w + bleed * 2
  const H = h + bleed * 2
  const transform = shapeTransform(spec, w, h, rotation)
  // Text keeps reading left to right when a shape is flipped: Excel flips the outline only.
  const body = shapeBody({ ...spec, text: null }, w, h, options.measure)
  const text = spec.text?.text && !LINE_KINDS.has(spec.kind) ? textSvg(spec.text, shapeGeometry(spec, w, h).textBox, options.measure ?? roughMeasure) : ''
  const rotateText = rotation ? ` transform="rotate(${f(rotation)} ${f(w / 2)} ${f(h / 2)})"` : ''
  const svg = `<svg xmlns="http://www.w3.org/2000/svg" width="${f(W * scale)}" height="${f(H * scale)}" viewBox="${f(-bleed)} ${f(-bleed)} ${f(W)} ${f(H)}">`
    + `<g${transform ? ` transform="${transform}"` : ''}>${body}</g>${text ? `<g${rotateText}>${text}</g>` : ''}</svg>`
  return { svg, bleed }
}

// ------------------------------------------------------------------ controls

export interface ControlState {
  checked: 'checked' | 'unchecked' | 'mixed'
  /** Scroll bar / spin button value, or 1-based selection of a combo/list box (0 none). */
  value: number
  items: string[]
}

const UI_FONT = '"Segoe UI", Tahoma, Arial, sans-serif'

/** A control's look in its current state, as SVG (printing and PDF). */
export function controlSvg(spec: ControlSpec, state: ControlState, w: number, h: number, scale = 1): string {
  const parts: string[] = []
  const text = (x: number, y: number, value: string, anchor = 'start', size = 11) =>
    `<text x="${f(x)}" y="${f(y)}" font-family='${UI_FONT}' font-size="${f(size)}" fill="#000" text-anchor="${anchor}">${escapeXml(value)}</text>`
  const box = (x: number, y: number, bw: number, bh: number, fill = '#fff', stroke = '#7a7a7a') => `<rect x="${f(x)}" y="${f(y)}" width="${f(bw)}" height="${f(bh)}" fill="${fill}" stroke="${stroke}" stroke-width="1"/>`
  const mid = h / 2
  switch (spec.kind) {
    case 'button':
      parts.push(`<rect x="0.5" y="0.5" width="${f(w - 1)}" height="${f(h - 1)}" rx="2" fill="#f0f0f0" stroke="#8a8a8a"/>`, text(w / 2, mid + 4, spec.label, 'middle'))
      break
    case 'checkbox': {
      const s = Math.min(13, h - 2)
      parts.push(box(2.5, mid - s / 2, s, s))
      if (state.checked === 'checked') parts.push(`<path d="M${f(4.5)} ${f(mid)}l${f(s * 0.25)} ${f(s * 0.28)}l${f(s * 0.45)} ${f(-s * 0.55)}" fill="none" stroke="#000" stroke-width="1.6"/>`)
      if (state.checked === 'mixed') parts.push(`<rect x="${f(5)}" y="${f(mid - s / 2 + 2.5)}" width="${f(s - 5)}" height="${f(s - 5)}" fill="#777"/>`)
      parts.push(text(s + 7, mid + 4, spec.label))
      break
    }
    case 'option': {
      const r = Math.min(6.5, h / 2 - 1)
      parts.push(`<circle cx="${f(2.5 + r)}" cy="${f(mid)}" r="${f(r)}" fill="#fff" stroke="#7a7a7a"/>`)
      if (state.checked === 'checked') parts.push(`<circle cx="${f(2.5 + r)}" cy="${f(mid)}" r="${f(r * 0.45)}" fill="#000"/>`)
      parts.push(text(r * 2 + 7, mid + 4, spec.label))
      break
    }
    case 'groupbox':
      parts.push(`<rect x="0.5" y="7.5" width="${f(w - 1)}" height="${f(h - 8)}" fill="none" stroke="#a0a0a0"/>`)
      if (spec.label) parts.push(`<rect x="6" y="0" width="${f(Math.min(w - 12, spec.label.length * 6 + 6))}" height="14" fill="#fff"/>`, text(9, 11, spec.label))
      break
    case 'label':
      parts.push(text(2, mid + 4, spec.label))
      break
    case 'dropdown': {
      const item = state.value > 0 ? state.items[state.value - 1] ?? '' : ''
      parts.push(box(0.5, 0.5, w - 1, h - 1), box(w - 17.5, 0.5, 17, h - 1, '#f0f0f0'), `<path d="M${f(w - 13)} ${f(mid - 2)}l4 4l4 -4" fill="none" stroke="#333" stroke-width="1.3"/>`, text(4, mid + 4, item))
      break
    }
    case 'listbox': {
      parts.push(box(0.5, 0.5, w - 1, h - 1))
      const row = 16
      state.items.slice(0, Math.max(0, Math.floor((h - 2) / row))).forEach((item, i) => {
        if (i + 1 === state.value) parts.push(`<rect x="1" y="${f(1 + i * row)}" width="${f(w - 2)}" height="${row}" fill="#0078d7"/>`)
        parts.push(text(4, 13 + i * row, item).replace('fill="#000"', `fill="${i + 1 === state.value ? '#fff' : '#000'}"`))
      })
      break
    }
    case 'scrollbar':
    case 'spinner': {
      const horizontal = spec.kind === 'scrollbar' && (spec.horizontal ?? w > h)
      parts.push(box(0.5, 0.5, w - 1, h - 1, '#f0f0f0', '#a0a0a0'))
      const along = horizontal ? w : h
      const across = horizontal ? h : w
      const button = spec.kind === 'spinner' ? along / 2 : Math.min(across, along / 3)
      const arrow = (cx: number, cy: number, dir: 'up' | 'down' | 'left' | 'right') => {
        const d = { up: `M${f(cx - 4)} ${f(cy + 2)}l4 -4l4 4`, down: `M${f(cx - 4)} ${f(cy - 2)}l4 4l4 -4`, left: `M${f(cx + 2)} ${f(cy - 4)}l-4 4l4 4`, right: `M${f(cx - 2)} ${f(cy - 4)}l4 4l-4 4` }[dir]
        return `<path d="${d}" fill="none" stroke="#333" stroke-width="1.3"/>`
      }
      if (horizontal) {
        parts.push(box(0.5, 0.5, button, h - 1, '#e6e6e6', '#a0a0a0'), box(w - button - 0.5, 0.5, button, h - 1, '#e6e6e6', '#a0a0a0'), arrow(button / 2, mid, 'left'), arrow(w - button / 2, mid, 'right'))
      } else {
        parts.push(box(0.5, 0.5, w - 1, button, '#e6e6e6', '#a0a0a0'), box(0.5, h - button - 0.5, w - 1, button, '#e6e6e6', '#a0a0a0'), arrow(w / 2, button / 2, 'up'), arrow(w / 2, h - button / 2, 'down'))
      }
      if (spec.kind === 'scrollbar') {
        const min = Math.min(spec.min ?? 0, spec.max ?? 100)
        const max = Math.max(spec.min ?? 0, spec.max ?? 100)
        const track = along - button * 2
        const thumb = Math.max(8, Math.min(track, track / 8))
        const t = max > min ? (Math.max(min, Math.min(max, state.value)) - min) / (max - min) : 0
        const at = button + t * (track - thumb)
        parts.push(horizontal ? box(at, 2.5, thumb, h - 5, '#cdcdcd', '#a0a0a0') : box(2.5, at, w - 5, thumb, '#cdcdcd', '#a0a0a0'))
      }
      break
    }
  }
  return `<svg xmlns="http://www.w3.org/2000/svg" width="${f(w * scale)}" height="${f(h * scale)}" viewBox="0 0 ${f(w)} ${f(h)}">${parts.join('')}</svg>`
}

export function svgDataUrl(svg: string): string {
  return `data:image/svg+xml;charset=utf-8,${encodeURIComponent(svg)}`
}
