/**
 * Cell, column and row styles between OpenDocument and Univer.
 *
 * ODS: `<style:style style:family="table-cell">` with text, paragraph and cell
 * properties, inheriting from a parent (named) style in styles.xml, and a number
 * format by data-style name. Univer: `IStyleData` (`bl`, `it`, `ul`, `fs`, `cl`,
 * `bg`, `bd`, `ht`, `vt`, `tb`, `n`).
 */
import type { IStyleData } from '@univerjs/presets'
import { attrNS, children } from '../xlsx/xml'

export const NS = {
  office: 'urn:oasis:names:tc:opendocument:xmlns:office:1.0',
  table: 'urn:oasis:names:tc:opendocument:xmlns:table:1.0',
  text: 'urn:oasis:names:tc:opendocument:xmlns:text:1.0',
  style: 'urn:oasis:names:tc:opendocument:xmlns:style:1.0',
  fo: 'urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0',
  number: 'urn:oasis:names:tc:opendocument:xmlns:datastyle:1.0',
  svg: 'urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0',
  dc: 'http://purl.org/dc/elements/1.1/',
  meta: 'urn:oasis:names:tc:opendocument:xmlns:meta:1.0',
  of: 'urn:oasis:names:tc:opendocument:xmlns:of:1.2',
  manifest: 'urn:oasis:names:tc:opendocument:xmlns:manifest:1.0',
  tableooo: 'http://openoffice.org/2009/table',
} as const

const BORDER = { NONE: 0, THIN: 1, HAIR: 2, DOTTED: 3, DASHED: 4, DOUBLE: 7, MEDIUM: 8, MEDIUM_DASHED: 9, THICK: 13 } as const

/** A length ("2.258cm", "0.1in", "12pt", "64px") in CSS pixels at 96 dpi, or null. */
export function lengthToPx(value: string | null | undefined): number | null {
  if (!value) return null
  const m = /^(-?[\d.]+)\s*(cm|mm|in|pt|pc|px)?$/.exec(value.trim())
  if (!m) return null
  const number = Number(m[1])
  if (!Number.isFinite(number)) return null
  switch (m[2]) {
    case 'cm': return (number * 96) / 2.54
    case 'mm': return (number * 96) / 25.4
    case 'in': return number * 96
    case 'pt': return (number * 96) / 72
    case 'pc': return number * 16
    default: return number
  }
}

/** Pixels as an ODS length in centimetres. */
export function pxToCm(px: number): string {
  return `${(Math.round((px * 2.54 * 1000) / 96) / 1000).toString()}cm`
}

export function pxToPt(px: number): number {
  return Math.round(((px * 72) / 96) * 100) / 100
}

/** Font size in points from "12pt" / "16px" / "0.5cm". */
function fontSize(value: string | null): number | null {
  const px = lengthToPx(value)
  return px === null ? null : Math.round(((px * 72) / 96) * 10) / 10
}

function hexColor(value: string | null): string | null {
  if (!value || value === 'transparent') return null
  return /^#[0-9a-f]{6}$/i.test(value) ? value.toLowerCase() : null
}

/** "0.74pt solid #000000" -> a Univer border, or undefined for none. */
export function parseBorder(value: string | null): { s: number; cl: { rgb: string } } | undefined {
  if (!value || value === 'none' || value === 'hidden') return undefined
  const parts = value.trim().split(/\s+/)
  let width = 0.75
  let style = 'solid'
  let color = '#000000'
  for (const part of parts) {
    const px = lengthToPx(part)
    if (px !== null) width = (px * 72) / 96
    else if (/^#[0-9a-f]{6}$/i.test(part)) color = part.toLowerCase()
    else style = part
  }
  if (style === 'none' || style === 'hidden') return undefined
  let s: number = BORDER.THIN
  if (style === 'double') s = BORDER.DOUBLE
  else if (style === 'dotted') s = width < 0.6 ? BORDER.HAIR : BORDER.DOTTED
  else if (style === 'dashed') s = width >= 1.5 ? BORDER.MEDIUM_DASHED : BORDER.DASHED
  else if (width >= 2.5) s = BORDER.THICK
  else if (width >= 1.5) s = BORDER.MEDIUM
  return { s, cl: { rgb: color } }
}

/** A Univer border as an ODS border value. */
export function borderValue(border: { s?: number; cl?: { rgb?: string | null } | null } | null | undefined): string | null {
  if (!border?.s) return null
  const color = border.cl?.rgb && /^#[0-9a-f]{6}$/i.test(border.cl.rgb) ? border.cl.rgb : '#000000'
  switch (border.s) {
    case BORDER.DOUBLE: return `2.01pt double ${color}`
    case BORDER.HAIR: return `0.5pt dotted ${color}`
    case BORDER.DOTTED: return `0.74pt dotted ${color}`
    case BORDER.DASHED: return `0.74pt dashed ${color}`
    case BORDER.MEDIUM_DASHED: return `1.76pt dashed ${color}`
    case BORDER.MEDIUM: return `1.76pt solid ${color}`
    case BORDER.THICK: return `2.49pt solid ${color}`
    default: return `0.74pt solid ${color}`
  }
}

/** The properties of one ODS cell style, before inheritance is resolved. */
export interface OdsCellStyle {
  parent: string | null
  dataStyle: string | null
  style: IStyleData
}

const fo = (el: Element | undefined, name: string) => (el ? attrNS(el, NS.fo, name) : null)
const st = (el: Element | undefined, name: string) => (el ? attrNS(el, NS.style, name) : null)

/** Reads a `style:style` of family table-cell into Univer style fields. */
export function readCellStyle(el: Element): OdsCellStyle {
  const style: IStyleData = {}
  const textProps = children(el, 'text-properties')[0]
  const cellProps = children(el, 'table-cell-properties')[0]
  const paraProps = children(el, 'paragraph-properties')[0]
  if (textProps) {
    const weight = fo(textProps, 'font-weight')
    if (weight) style.bl = weight === 'bold' || Number(weight) >= 600 ? 1 : 0
    const italic = fo(textProps, 'font-style')
    if (italic) style.it = italic === 'italic' || italic === 'oblique' ? 1 : 0
    const underline = st(textProps, 'text-underline-style')
    if (underline) style.ul = { s: underline !== 'none' ? 1 : 0 }
    const strike = st(textProps, 'text-line-through-style')
    if (strike) style.st = { s: strike !== 'none' ? 1 : 0 }
    const size = fontSize(fo(textProps, 'font-size'))
    if (size) style.fs = size
    const color = hexColor(fo(textProps, 'color'))
    if (color) style.cl = { rgb: color }
    const family = st(textProps, 'font-name') ?? fo(textProps, 'font-family')
    if (family) style.ff = family.replace(/^['"]|['"]$/g, '')
  }
  if (cellProps) {
    const fill = hexColor(fo(cellProps, 'background-color'))
    if (fill) style.bg = { rgb: fill }
    const all = fo(cellProps, 'border')
    const sides = {
      t: parseBorder(fo(cellProps, 'border-top') ?? all),
      b: parseBorder(fo(cellProps, 'border-bottom') ?? all),
      l: parseBorder(fo(cellProps, 'border-left') ?? all),
      r: parseBorder(fo(cellProps, 'border-right') ?? all),
    }
    const bd = Object.fromEntries(Object.entries(sides).filter(([, side]) => side))
    if (Object.keys(bd).length) style.bd = bd
    const wrap = fo(cellProps, 'wrap-option')
    if (wrap === 'wrap') style.tb = 3
    const valign = st(cellProps, 'vertical-align')
    if (valign === 'top') style.vt = 1
    else if (valign === 'middle') style.vt = 2
    else if (valign === 'bottom') style.vt = 3
    const rotation = st(cellProps, 'rotation-angle')
    if (rotation && Number(rotation)) style.tr = { a: Number(rotation) > 180 ? Number(rotation) - 360 : Number(rotation) }
  }
  if (paraProps) {
    const align = fo(paraProps, 'text-align')
    if (align === 'start' || align === 'left') style.ht = 1
    else if (align === 'center') style.ht = 2
    else if (align === 'end' || align === 'right') style.ht = 3
    else if (align === 'justify') style.ht = 4
  }
  return { parent: st(el, 'parent-style-name'), dataStyle: st(el, 'data-style-name'), style }
}

/** Merges a parent style under a child: the child's fields win, borders per side. */
export function mergeStyles(parent: IStyleData, child: IStyleData): IStyleData {
  const merged: IStyleData = { ...parent, ...child }
  if (parent.bd || child.bd) merged.bd = { ...(parent.bd ?? {}), ...(child.bd ?? {}) }
  return merged
}

/** Escapes text for an XML attribute or element. */
export function esc(value: string): string {
  return value
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    // eslint-disable-next-line no-control-regex
    .replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F]/g, '')
}

/**
 * The ODS properties of a Univer cell style (without the number format, which is
 * a separate data style), as the inner XML of a `style:style` element.
 */
export function cellStylePropertiesXml(style: IStyleData): string {
  const text: string[] = []
  if (style.bl === 1) text.push('fo:font-weight="bold" style:font-weight-asian="bold" style:font-weight-complex="bold"')
  if (style.it === 1) text.push('fo:font-style="italic" style:font-style-asian="italic" style:font-style-complex="italic"')
  if (style.ul?.s === 1) text.push('style:text-underline-style="solid" style:text-underline-width="auto" style:text-underline-color="font-color"')
  if (style.st?.s === 1) text.push('style:text-line-through-style="solid" style:text-line-through-type="single"')
  if (style.fs) text.push(`fo:font-size="${style.fs}pt" style:font-size-asian="${style.fs}pt" style:font-size-complex="${style.fs}pt"`)
  if (style.cl?.rgb && /^#[0-9a-f]{6}$/i.test(style.cl.rgb)) text.push(`fo:color="${style.cl.rgb}"`)
  if (style.ff) text.push(`style:font-name="${esc(style.ff)}" fo:font-family="${esc(style.ff)}"`)
  const cell: string[] = []
  if (style.bg?.rgb && /^#[0-9a-f]{6}$/i.test(style.bg.rgb)) cell.push(`fo:background-color="${style.bg.rgb}"`)
  const bd = style.bd ?? {}
  const sides: Array<[string, unknown]> = [['top', bd.t], ['bottom', bd.b], ['left', bd.l], ['right', bd.r]]
  for (const [side, border] of sides) {
    const value = borderValue(border as never)
    if (value) cell.push(`fo:border-${side}="${value}"`)
  }
  if (style.tb === 3) cell.push('fo:wrap-option="wrap"')
  if (style.vt === 1) cell.push('style:vertical-align="top"')
  else if (style.vt === 2) cell.push('style:vertical-align="middle"')
  else if (style.vt === 3) cell.push('style:vertical-align="bottom"')
  const angle = style.tr?.a
  if (angle) cell.push(`style:rotation-angle="${angle < 0 ? 360 + angle : angle}"`)
  const para: string[] = []
  if (style.ht === 1) para.push('fo:text-align="start"')
  else if (style.ht === 2) para.push('fo:text-align="center"')
  else if (style.ht === 3) para.push('fo:text-align="end"')
  else if (style.ht === 4) para.push('fo:text-align="justify"')
  if (style.ht) cell.push('style:text-align-source="fix"')
  return [
    cell.length ? `<style:table-cell-properties ${cell.join(' ')}/>` : '',
    para.length ? `<style:paragraph-properties ${para.join(' ')}/>` : '',
    text.length ? `<style:text-properties ${text.join(' ')}/>` : '',
  ].join('')
}
