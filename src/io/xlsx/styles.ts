import { indentOf, indentPadding } from '../../xl/indent'
import type { IStyleData } from '@univerjs/presets'
import type ExcelJS from 'exceljs'

/**
 * Cell formatting: fonts, fills, borders, alignment and number formats, in both
 * directions, plus colours (RGB, theme slot + tint, legacy indexed palette).
 */

export const H_ALIGN_IN: Record<string, number> = { left: 1, center: 2, right: 3, justify: 4, distributed: 6 }
export const H_ALIGN_OUT: Record<number, ExcelJS.Alignment['horizontal']> = { 1: 'left', 2: 'center', 3: 'right', 4: 'justify', 5: 'justify', 6: 'distributed' }
export const V_ALIGN_IN: Record<string, number> = { top: 1, middle: 2, center: 2, bottom: 3 }
export const V_ALIGN_OUT: Record<number, ExcelJS.Alignment['vertical']> = { 1: 'top', 2: 'middle', 3: 'bottom' }

export const BORDER_IN: Record<string, number> = {
  thin: 1, hair: 2, dotted: 3, dashed: 4, dashDot: 5, dashDotDot: 6, double: 7,
  medium: 8, mediumDashed: 9, mediumDashDot: 10, mediumDashDotDot: 11, slantDashDot: 12, thick: 13,
}
export const BORDER_OUT: Record<number, ExcelJS.BorderStyle> = Object.fromEntries(
  Object.entries(BORDER_IN).map(([name, id]) => [id, name as ExcelJS.BorderStyle]),
)
export const BORDER_SIDES = [['t', 'top'], ['b', 'bottom'], ['l', 'left'], ['r', 'right']] as const

/**
 * Default Office theme palette, in theme slot order (lt1, dk1, lt2, dk2, accent1-6,
 * hlink, folHlink). Used when a file has no theme part. Note the file's slot order
 * is dk1, lt1, dk2, lt2; Excel swaps the first two pairs when a colour refers to
 * a theme index, which this table already reflects.
 */
export const DEFAULT_THEME_COLORS = ['FFFFFF', '000000', 'E7E6E6', '44546A', '4472C4', 'ED7D31', 'A5A5A5', 'FFC000', '5B9BD5', '70AD47', '0563C1', '954F72']

/** Excel's legacy 64-colour palette, for colours given as `indexed`. */
export const INDEXED_COLORS = [
  '000000', 'FFFFFF', 'FF0000', '00FF00', '0000FF', 'FFFF00', 'FF00FF', '00FFFF',
  '000000', 'FFFFFF', 'FF0000', '00FF00', '0000FF', 'FFFF00', 'FF00FF', '00FFFF',
  '800000', '008000', '000080', '808000', '800080', '008080', 'C0C0C0', '808080',
  '9999FF', '993366', 'FFFFCC', 'CCFFFF', '660066', 'FF8080', '0066CC', 'CCCCFF',
  '000080', 'FF00FF', 'FFFF00', '00FFFF', '800080', '800000', '008080', '0000FF',
  '00CCFF', 'CCFFFF', 'CCFFCC', 'FFFF99', '99CCFF', 'FF99CC', 'CC99FF', 'FFCC99',
  '3366FF', '33CCCC', '99CC00', 'FFCC00', 'FF9900', 'FF6600', '666699', '969696',
  '003366', '339966', '003300', '333300', '993300', '993366', '333399', '333333',
]

export const EXCEL_DEFAULT_FONTS = new Set(['Calibri', 'Aptos Narrow'])

export type XlsxColor = Partial<ExcelJS.Color> & { tint?: number; indexed?: number; auto?: boolean }

/**
 * Lightens (tint > 0) or darkens (tint < 0) a colour the way Excel does: in HLS space,
 * on the luminance only (ECMA-376 Part 1, 18.8.19).
 */
export function applyTint(hex: string, tint: number): string {
  const r = Number.parseInt(hex.slice(0, 2), 16) / 255
  const g = Number.parseInt(hex.slice(2, 4), 16) / 255
  const b = Number.parseInt(hex.slice(4, 6), 16) / 255
  const max = Math.max(r, g, b)
  const min = Math.min(r, g, b)
  let h = 0
  let s = 0
  let l = (max + min) / 2
  if (max !== min) {
    const d = max - min
    s = l > 0.5 ? d / (2 - max - min) : d / (max + min)
    if (max === r) h = (g - b) / d + (g < b ? 6 : 0)
    else if (max === g) h = (b - r) / d + 2
    else h = (r - g) / d + 4
    h /= 6
  }
  l = tint < 0 ? l * (1 + tint) : l * (1 - tint) + tint
  const hue = (p: number, q: number, t: number) => {
    if (t < 0) t += 1
    if (t > 1) t -= 1
    if (t < 1 / 6) return p + (q - p) * 6 * t
    if (t < 1 / 2) return q
    if (t < 2 / 3) return p + (q - p) * (2 / 3 - t) * 6
    return p
  }
  let rgb: number[]
  if (s === 0) rgb = [l, l, l]
  else {
    const q = l < 0.5 ? l * (1 + s) : l + s - l * s
    const p = 2 * l - q
    rgb = [hue(p, q, h + 1 / 3), hue(p, q, h), hue(p, q, h - 1 / 3)]
  }
  return rgb.map((v) => Math.round(Math.min(1, Math.max(0, v)) * 255).toString(16).padStart(2, '0')).join('').toUpperCase()
}

/** A colour from the file as #RRGGBB, resolving theme slots against the file's own theme. */
export function colorIn(color: XlsxColor | undefined, theme: readonly string[] = DEFAULT_THEME_COLORS): string | undefined {
  if (!color) return undefined
  let hex: string | undefined
  if (color.argb) hex = color.argb.length === 8 ? color.argb.slice(2) : color.argb
  else if (typeof color.theme === 'number' && theme[color.theme]) hex = theme[color.theme]
  else if (typeof color.indexed === 'number' && INDEXED_COLORS[color.indexed]) hex = INDEXED_COLORS[color.indexed]
  if (!hex || !/^[0-9a-f]{6}$/i.test(hex)) return undefined
  if (color.tint) hex = applyTint(hex, color.tint)
  return `#${hex.toUpperCase()}`
}

/** The same, for a raw XML colour element (<color rgb=".." theme=".." tint=".."/>). */
export function colorOfElement(el: Element | null | undefined, theme: readonly string[] = DEFAULT_THEME_COLORS): string | undefined {
  if (!el) return undefined
  const get = (name: string) => (el.hasAttribute(name) ? el.getAttribute(name) : null)
  const theme_ = get('theme')
  const indexed = get('indexed')
  const tint = get('tint')
  return colorIn({
    argb: get('rgb') ?? undefined,
    theme: theme_ !== null ? Number(theme_) : undefined,
    indexed: indexed !== null ? Number(indexed) : undefined,
    tint: tint !== null ? Number(tint) : undefined,
  }, theme)
}

/** #RGB, #RRGGBB or rgb(r,g,b) as Excel's AARRGGBB. */
export function colorOut(rgb: string | null | undefined | void): { argb: string } | undefined {
  if (!rgb) return undefined
  const short = /^#?([0-9a-f])([0-9a-f])([0-9a-f])$/i.exec(rgb)
  if (short) return { argb: `FF${short[1]}${short[1]}${short[2]}${short[2]}${short[3]}${short[3]}`.toUpperCase() }
  const hex = /^#?([0-9a-f]{6})$/i.exec(rgb)
  if (hex) return { argb: `FF${hex[1].toUpperCase()}` }
  const fn = /^rgba?\((\d+)[,\s]+(\d+)[,\s]+(\d+)/i.exec(rgb)
  if (fn) return { argb: `FF${[fn[1], fn[2], fn[3]].map((n) => Number(n).toString(16).padStart(2, '0')).join('')}`.toUpperCase() }
  return undefined
}

/** #RRGGBB (upper case) from any colour this app stores, or undefined. */
export function hexOf(rgb: string | null | undefined): string | undefined {
  const out = colorOut(rgb)
  return out ? `#${out.argb.slice(2)}` : undefined
}

export function styleIn(cell: ExcelJS.Cell, theme: readonly string[]): IStyleData | null {
  const s: IStyleData = {}
  const font = cell.font
  if (font) Object.assign(s, fontIn(font, theme))
  const fill = cell.fill
  if (fill && fill.type === 'pattern' && fill.pattern === 'solid') {
    const rgb = colorIn(fill.fgColor as XlsxColor, theme)
    if (rgb) s.bg = { rgb }
  } else if (fill && fill.type === 'pattern' && fill.pattern && fill.pattern !== 'none') {
    // Pattern fills (hatching) have no equivalent; the foreground colour is the closest look.
    const rgb = colorIn(fill.fgColor as XlsxColor, theme)
    if (rgb) s.bg = { rgb }
  } else if (fill && fill.type === 'gradient' && fill.stops?.length) {
    const rgb = colorIn(fill.stops[0].color as XlsxColor, theme)
    if (rgb) s.bg = { rgb }
  }
  const align = cell.alignment
  if (align) {
    if (align.horizontal && H_ALIGN_IN[align.horizontal]) s.ht = H_ALIGN_IN[align.horizontal]
    if (align.vertical && V_ALIGN_IN[align.vertical]) s.vt = V_ALIGN_IN[align.vertical]
    if (align.wrapText) s.tb = 3
    if (align.textRotation === 'vertical') s.tr = { a: 0, v: 1 }
    else if (typeof align.textRotation === 'number' && align.textRotation !== 0) s.tr = { a: align.textRotation }
    // Indent has no field in Univer: it is padding on the side the text is aligned to (src/xl/indent.ts).
    const pd = align.indent ? indentPadding(align.indent, s.ht) : null
    if (pd) s.pd = pd
  }
  if (cell.numFmt && cell.numFmt !== 'General') s.n = { pattern: cell.numFmt }
  const border = cell.border
  if (border) {
    const bd: NonNullable<IStyleData['bd']> = {}
    for (const [key, side] of BORDER_SIDES) {
      const edge = border[side]
      if (edge?.style && BORDER_IN[edge.style]) {
        bd[key] = { s: BORDER_IN[edge.style], cl: { rgb: colorIn(edge.color as XlsxColor, theme) ?? '#000000' } }
      }
    }
    if (Object.keys(bd).length) s.bd = bd
  }
  return Object.keys(s).length ? s : null
}

/** Excel's underline kinds (single has none written) and Univer's TextDecoration for them. */
const UNDERLINES: ReadonlyArray<[string, number]> = [['double', 10], ['singleAccounting', 18], ['doubleAccounting', 19]]

/** Excel's underline value as a cell style's underline; null when there is none. */
export function underlineIn(value: unknown): IStyleData['ul'] | null {
  if (!value || value === 'none') return null
  const kind = UNDERLINES.find(([name]) => name === value)
  return kind ? { s: 1, t: kind[1] } : { s: 1 }
}

/** The `val` Excel writes for an underline: undefined for a single one, null for none. */
export function underlineOut(ul: IStyleData['ul']): string | undefined | null {
  return ul?.s ? UNDERLINES.find(([, t]) => t === ul.t)?.[0] : null
}

/** Font settings shared by cell styles and rich-text runs. */
export function fontIn(font: Partial<ExcelJS.Font>, theme: readonly string[]): IStyleData {
  const s: IStyleData = {}
  // Excel stamps its default font on every styled cell. Treat it as "no font chosen"
  // so those cells use this app's default instead of a font that may not be installed.
  const isDefaultFont = !font.name || EXCEL_DEFAULT_FONTS.has(font.name)
  if (!isDefaultFont) s.ff = font.name
  if (font.size && !(isDefaultFont && font.size === 11)) s.fs = font.size
  if (font.bold) s.bl = 1
  if (font.italic) s.it = 1
  const underline = underlineIn(font.underline)
  if (underline) s.ul = underline
  if (font.strike) s.st = { s: 1 }
  if (font.vertAlign === 'superscript') s.va = 3
  else if (font.vertAlign === 'subscript') s.va = 2
  const rgb = colorIn(font.color as XlsxColor, theme)
  if (rgb && rgb !== '#000000') s.cl = { rgb }
  return s
}

export function fontOut(style: IStyleData): Partial<ExcelJS.Font> {
  const font: Partial<ExcelJS.Font> = {}
  if (style.ff) font.name = style.ff
  if (style.fs) font.size = style.fs
  if (style.bl) font.bold = true
  if (style.it) font.italic = true
  if (style.ul?.s) font.underline = (underlineOut(style.ul) ?? true) as ExcelJS.Font['underline']
  if (style.st?.s) font.strike = true
  if (style.va === 3) font.vertAlign = 'superscript'
  else if (style.va === 2) font.vertAlign = 'subscript'
  const fontColor = colorOut(style.cl?.rgb)
  if (fontColor) font.color = fontColor
  return font
}

export function styleOut(style: IStyleData): Partial<ExcelJS.Style> {
  const out: Partial<ExcelJS.Style> = {}
  const font = fontOut(style)
  if (Object.keys(font).length) out.font = font as ExcelJS.Font

  const fillColor = colorOut(style.bg?.rgb)
  if (fillColor) out.fill = { type: 'pattern', pattern: 'solid', fgColor: fillColor }

  const alignment: Partial<ExcelJS.Alignment> = {}
  if (style.ht && H_ALIGN_OUT[style.ht]) alignment.horizontal = H_ALIGN_OUT[style.ht]
  if (style.vt && V_ALIGN_OUT[style.vt]) alignment.vertical = V_ALIGN_OUT[style.vt]
  if (style.tb === 3) alignment.wrapText = true
  if (style.tr?.v) alignment.textRotation = 'vertical'
  else if (style.tr?.a) alignment.textRotation = style.tr.a
  const indent = indentOf(style)
  if (indent) alignment.indent = indent
  if (Object.keys(alignment).length) out.alignment = alignment

  if (style.n?.pattern) out.numFmt = style.n.pattern

  if (style.bd) {
    const border: Partial<ExcelJS.Borders> = {}
    for (const [key, side] of BORDER_SIDES) {
      const edge = style.bd[key]
      if (edge?.s && BORDER_OUT[edge.s]) border[side] = { style: BORDER_OUT[edge.s], color: colorOut(edge.cl?.rgb) }
    }
    if (Object.keys(border).length) out.border = border
  }
  return out
}

/** Interns styles into the workbook's style table so equal styles share one id. */
export class StyleTable {
  readonly styles: Record<string, IStyleData> = {}
  private readonly ids = new Map<string, string>()

  intern(style: IStyleData): string {
    const key = JSON.stringify(style)
    let id = this.ids.get(key)
    if (!id) {
      id = `s${this.ids.size + 1}`
      this.ids.set(key, id)
      this.styles[id] = style
    }
    return id
  }
}
