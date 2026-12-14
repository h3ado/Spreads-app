/**
 * Draws laid-out pages as HTML: absolutely positioned boxes in points, so the
 * same markup serves the on-screen preview (scaled with a CSS transform) and
 * the browser's print dialog (one page per sheet of paper, sized by `@page`).
 * Pure string building: no DOM needed.
 */
import { DEFAULT_HF_FONT, DEFAULT_HF_SIZE, type HFRun } from './headerfooter'
import type { Item, PageLayout, PrintFont } from './layout'
import type { Rect } from './paginate'
import { safeCssColor } from '../security/css-color'

/**
 * Everything in the markup that comes from the workbook (text, colours, fonts,
 * picture sources) is untrusted: colours pass `safeCssColor`, font names lose
 * anything but name characters, numbers go through `n`, and every attribute
 * value is escaped with `attr` as a last line. The result is inserted as HTML
 * by the print preview and linked pictures (camera), which render on open.
 */
const n = (value: number) => {
  const rounded = Math.round(Number(value) * 100) / 100
  return Number.isFinite(rounded) ? rounded.toString() : '0'
}

/** A colour for CSS: plain colour syntax only, else `fallback`. */
const color = (value: unknown, fallback = '#000000') => safeCssColor(value, fallback)

/** An attribute value, escaped for a double-quoted attribute. */
export function attr(value: string): string {
  return escapeHtml(value)
}

/** A picture source the page may load: embedded data, a blob, or a path on the app's own origin. */
export function safeImageSrc(src: string): string {
  const text = String(src ?? '').trim()
  if (/^data:image\/(?:png|jpe?g|gif|webp|bmp|svg\+xml)[;,]/i.test(text) || /^blob:/i.test(text)) return text
  // A relative path (not protocol-relative) stays on the app's origin.
  if (/^\/(?!\/)/.test(text) || /^\.\.?\//.test(text)) return text
  if (typeof location !== 'undefined') {
    try {
      const url = new URL(text, location.href)
      if (url.origin === location.origin) return url.href
    } catch {
      // Not a URL.
    }
  }
  return ''
}

export function escapeHtml(text: string): string {
  return text.replace(/[&<>"']/g, (ch) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' })[ch]!)
}

/** A CSS font-family list that falls back sensibly when the named font is missing. */
export function cssFontFamily(family: string): string {
  // Only characters font names use: no quotes, semicolons, braces or markup can reach the style.
  const name = String(family ?? '').replace(/[^\p{L}\p{N} _.,-]/gu, '').trim().slice(0, 64) || 'Arial'
  const lower = name.toLowerCase()
  const generic = /courier|mono|consol/.test(lower) ? 'monospace' : /times|georgia|garamond|serif|cambria|book/.test(lower) && !/sans/.test(lower) ? 'serif' : 'sans-serif'
  return `"${name}", ${generic}`
}

function fontCss(font: PrintFont): string {
  const decorations = [font.underline ? 'underline' : '', font.strike ? 'line-through' : ''].filter(Boolean).join(' ')
  return `font-family:${cssFontFamily(font.family)};font-size:${n(font.size)}pt;${font.bold ? 'font-weight:bold;' : ''}${font.italic ? 'font-style:italic;' : ''}${decorations ? `text-decoration:${decorations};` : ''}`
}

const box = (r: Rect) => `left:${n(r.x)}pt;top:${n(r.y)}pt;width:${n(r.width)}pt;height:${n(r.height)}pt`

function clipped(clip: Rect | undefined, inner: (dx: number, dy: number) => string): string {
  if (!clip) return inner(0, 0)
  return `<div class="pp-clip" style="${attr(box(clip))}">${inner(clip.x, clip.y)}</div>`
}

function runHtml(run: HFRun, scale: number): string {
  const styles = [
    run.font ? `font-family:${cssFontFamily(run.font)}` : '',
    run.size ? `font-size:${n(run.size * scale)}pt` : '',
    run.bold ? 'font-weight:bold' : '',
    run.italic ? 'font-style:italic' : '',
    run.underline === 'double' ? 'text-decoration:underline double' : run.underline ? 'text-decoration:underline' : '',
    run.strike ? 'text-decoration:line-through' : '',
    run.superscript ? 'vertical-align:super;font-size:smaller' : run.subscript ? 'vertical-align:sub;font-size:smaller' : '',
    run.color ? `color:${color(run.color)}` : '',
  ].filter(Boolean).join(';')
  return `<span${styles ? ` style="${attr(styles)}"` : ''}>${escapeHtml(run.text)}</span>`
}

function itemHtml(item: Item): string {
  switch (item.t) {
    case 'rect':
      return clipped(item.clip, (dx, dy) => `<div class="pp-abs" style="${attr(`${box({ x: item.x - dx, y: item.y - dy, width: item.w, height: item.h })};background:${color(item.fill, 'transparent')}`)}"></div>`)
    case 'line': {
      // A line is a thin box: horizontal or vertical, the only kinds a sheet has.
      const horizontal = Math.abs(item.y1 - item.y2) < 0.01
      const style = item.dash ? (item.dash.length > 2 || item.dash[0] <= 1 ? 'dotted' : 'dashed') : 'solid'
      const stroke = color(item.color)
      return clipped(item.clip, (dx, dy) => {
        if (horizontal) {
          const x = Math.min(item.x1, item.x2) - dx
          return `<div class="pp-abs" style="${attr(`left:${n(x)}pt;top:${n(item.y1 - dy - item.width / 2)}pt;width:${n(Math.abs(item.x2 - item.x1))}pt;height:0;border-top:${n(item.width)}pt ${style} ${stroke}`)}"></div>`
        }
        const y = Math.min(item.y1, item.y2) - dy
        return `<div class="pp-abs" style="${attr(`left:${n(item.x1 - dx - item.width / 2)}pt;top:${n(y)}pt;width:0;height:${n(Math.abs(item.y2 - item.y1))}pt;border-left:${n(item.width)}pt ${style} ${stroke}`)}"></div>`
      })
    }
    case 'text': {
      const textAlign = item.hAlign === 'left' || item.hAlign === 'right' ? item.hAlign : 'center'
      const justify = item.hAlign === 'left' ? 'flex-start' : item.hAlign === 'right' ? 'flex-end' : 'center'
      const alignItems = item.vAlign === 'top' ? 'flex-start' : item.vAlign === 'middle' ? 'center' : 'flex-end'
      const padLeft = item.padding + (item.hAlign === 'right' ? 0 : item.indent)
      const padRight = item.padding + (item.hAlign === 'right' ? item.indent : 0)
      const inner = { x: item.box.x - item.clip.x, y: item.box.y - item.clip.y, width: item.box.width, height: item.box.height }
      return `<div class="pp-clip" style="${attr(box(item.clip))}"><div class="pp-text${item.wrap ? ' pp-wrap' : ''}" style="${attr(`${box(inner)};justify-content:${justify};align-items:${alignItems};text-align:${textAlign};padding:0 ${n(padRight)}pt 0 ${n(padLeft)}pt;color:${color(item.color)};${fontCss(item.font)}`)}"><span>${escapeHtml(item.text)}</span></div></div>`
    }
    case 'image':
      return clipped(item.clip, (dx, dy) => `<img class="pp-abs" alt="" src="${attr(safeImageSrc(item.src))}" style="${attr(box({ x: item.x - dx, y: item.y - dy, width: item.w, height: item.h }))}">`)
    case 'poly':
      return clipped(item.clip, (dx, dy) => {
        const xs = item.points.map((p) => p[0] - dx)
        const ys = item.points.map((p) => p[1] - dy)
        const w = Math.max(...xs) + item.width + 1
        const h = Math.max(...ys) + item.width + 1
        return `<svg class="pp-abs" style="left:0;top:0;width:${n(w)}pt;height:${n(h)}pt;overflow:visible" viewBox="0 0 ${n(w)} ${n(h)}"><polyline fill="none" stroke="${attr(color(item.color))}" stroke-width="${n(item.width)}" stroke-linejoin="round" stroke-linecap="round" points="${item.points.map((p) => `${n(p[0] - dx)},${n(p[1] - dy)}`).join(' ')}"/></svg>`
      })
    case 'dot':
      return clipped(item.clip, (dx, dy) => `<div class="pp-abs" style="left:${n(item.x - dx - item.r)}pt;top:${n(item.y - dy - item.r)}pt;width:${n(item.r * 2)}pt;height:${n(item.r * 2)}pt;border-radius:50%;background:${attr(color(item.color))}"></div>`)
    case 'hf': {
      const position = item.anchor === 'top' ? `top:${n(item.y)}pt` : `bottom:calc(100% - ${n(item.y)}pt)`
      const align = item.align === 'left' || item.align === 'right' ? item.align : 'center'
      return `<div class="pp-hf" style="${attr(`left:${n(item.x)}pt;width:${n(item.w)}pt;${position};text-align:${align};font-family:${cssFontFamily(DEFAULT_HF_FONT)};font-size:${n(DEFAULT_HF_SIZE * item.scale)}pt`)}">${item.runs.map((run) => runHtml(run, item.scale)).join('')}</div>`
    }
  }
}

/** One page as an HTML fragment, `width` x `height` points. */
export function renderPageHtml(layout: PageLayout): string {
  return `<div class="pp-page" style="width:${n(layout.width)}pt;height:${n(layout.height)}pt">${layout.items.map(itemHtml).join('')}</div>`
}

/** Styles the page markup needs; included once in the preview and in the print document. */
export const PAGE_CSS = `
.pp-page{position:relative;overflow:hidden;background:#fff;color:#000;box-sizing:border-box}
.pp-page *{box-sizing:border-box}
.pp-abs{position:absolute;display:block;margin:0}
.pp-clip{position:absolute;overflow:hidden}
.pp-text{position:absolute;display:flex;white-space:pre;line-height:1.15;overflow:visible}
.pp-text.pp-wrap{white-space:pre-wrap;overflow-wrap:anywhere}
.pp-text.pp-wrap>span{max-width:100%}
.pp-hf{position:absolute;white-space:pre;line-height:1.2;color:#000}
`

/** A complete document for the browser's print dialog: one sheet of paper per page, no browser margins. */
export function printDocumentHtml(layouts: PageLayout[], title: string): string {
  const first = layouts[0]
  const size = first ? `${n(first.width)}pt ${n(first.height)}pt` : 'auto'
  // Pages of different sizes (sheets with different setups) get named page rules.
  const sizes = [...new Set(layouts.map((layout) => `${n(layout.width)}x${n(layout.height)}`))]
  const named = sizes.map((key, i) => {
    const [w, h] = key.split('x')
    return `@page s${i}{size:${w}pt ${h}pt;margin:0}.pp-size-${i}{page:s${i}}`
  }).join('\n')
  const pages = layouts.map((layout, i) => {
    const index = sizes.indexOf(`${n(layout.width)}x${n(layout.height)}`)
    return `<div class="pp-sheet pp-size-${index}${i < layouts.length - 1 ? ' pp-break' : ''}">${renderPageHtml(layout)}</div>`
  }).join('\n')
  return `<!DOCTYPE html><html><head><meta charset="utf-8"><title>${escapeHtml(title)}</title><style>
@page{size:${size};margin:0}
${named}
html,body{margin:0;padding:0;background:#fff}
*{-webkit-print-color-adjust:exact;print-color-adjust:exact}
.pp-break{break-after:page;page-break-after:always}
${PAGE_CSS}
</style></head><body>${pages}</body></html>`
}
