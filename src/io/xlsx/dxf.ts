import type { IStyleData } from '@univerjs/presets'
import type { ExportContext, ImportContext } from './context'
import { BORDER_IN, BORDER_OUT, colorOfElement, colorOut } from './styles'
import { attr, boolAttr, child, children, fragment, path, val, xml } from './xml'

/**
 * Differential formats (<dxf> in styles.xml): the partial styles conditional
 * formatting rules and table styles apply on top of a cell's own style.
 */

const cache = new WeakMap<ImportContext, Promise<IStyleData[]>>()

/** The workbook's dxfs as Univer styles, by index. */
export function importDxfs(ctx: ImportContext): Promise<IStyleData[]> {
  let found = cache.get(ctx)
  if (!found) {
    found = (async () => {
      const rel = (await ctx.pkg.rels(ctx.workbookPath)).find((candidate) => candidate.type.endsWith('/styles'))
      const doc = rel ? await ctx.pkg.xml(rel.target) : null
      return children(path(doc?.documentElement, 'dxfs'), 'dxf').map((el) => dxfIn(el, ctx.theme))
    })()
    cache.set(ctx, found)
  }
  return found
}

/** Reads one <dxf> (or any element holding font/fill/border/numFmt children). */
export function dxfIn(el: Element, theme: readonly string[]): IStyleData {
  const s: IStyleData = {}
  const font = child(el, 'font')
  if (font) {
    const on = (name: string) => {
      const flag = child(font, name)
      return flag ? val(flag) === null || boolAttr(flag, 'val', true) : false
    }
    if (on('b')) s.bl = 1
    if (on('i')) s.it = 1
    if (on('strike')) s.st = { s: 1 }
    const underline = child(font, 'u')
    if (underline && val(underline) !== 'none') s.ul = { s: 1 }
    const color = colorOfElement(child(font, 'color'), theme)
    if (color) s.cl = { rgb: color }
    const name = val(child(font, 'name'))
    if (name) s.ff = name
    const size = val(child(font, 'sz'))
    if (size) s.fs = Number(size)
  }
  const pattern = path(el, 'fill', 'patternFill')
  if (pattern && attr(pattern, 'patternType') !== 'none') {
    // In a dxf the visible colour of a solid fill is bgColor (fgColor in some writers).
    const color = colorOfElement(child(pattern, 'bgColor'), theme) ?? colorOfElement(child(pattern, 'fgColor'), theme)
    if (color) s.bg = { rgb: color }
  }
  const numFmt = child(el, 'numFmt')
  if (numFmt && attr(numFmt, 'formatCode')) s.n = { pattern: attr(numFmt, 'formatCode')! }
  const border = child(el, 'border')
  if (border) {
    const bd: NonNullable<IStyleData['bd']> = {}
    for (const [key, side] of [['t', 'top'], ['b', 'bottom'], ['l', 'left'], ['r', 'right']] as const) {
      const edge = child(border, side)
      const style = attr(edge, 'style')
      if (style && BORDER_IN[style]) bd[key] = { s: BORDER_IN[style], cl: { rgb: colorOfElement(child(edge, 'color'), theme) ?? '#000000' } }
    }
    if (Object.keys(bd).length) s.bd = bd
  }
  return s
}

/** A Univer style as <dxf> markup (main namespace, no prefix). */
export function dxfOut(style: IStyleData): string {
  const fontParts: string[] = []
  if (style.bl) fontParts.push(xml('b'))
  if (style.it) fontParts.push(xml('i'))
  if (style.st?.s) fontParts.push(xml('strike'))
  if (style.ul?.s) fontParts.push(xml('u'))
  const color = colorOut(style.cl?.rgb)
  if (color) fontParts.push(xml('color', { rgb: color.argb }))
  const parts: string[] = []
  if (fontParts.length) parts.push(xml('font', {}, ...fontParts))
  if (style.n?.pattern) parts.push(xml('numFmt', { numFmtId: 200, formatCode: style.n.pattern }))
  const fill = colorOut(style.bg?.rgb)
  if (fill) parts.push(xml('fill', {}, xml('patternFill', { patternType: 'solid' }, xml('fgColor', { rgb: fill.argb }), xml('bgColor', { rgb: fill.argb }))))
  if (style.bd) {
    const sides = (['l', 'r', 't', 'b'] as const).map((key) => {
      const name = { l: 'left', r: 'right', t: 'top', b: 'bottom' }[key]
      const edge = style.bd?.[key]
      if (!edge?.s || !BORDER_OUT[edge.s]) return ''
      const edgeColor = colorOut(edge.cl?.rgb)
      return xml(name, { style: BORDER_OUT[edge.s] }, edgeColor ? xml('color', { rgb: edgeColor.argb }) : '')
    }).filter(Boolean)
    if (sides.length) parts.push(xml('border', {}, ...sides))
  }
  return xml('dxf', {}, ...parts)
}

const STYLES_ORDER = ['numFmts', 'fonts', 'fills', 'borders', 'cellStyleXfs', 'cellXfs', 'cellStyles', 'dxfs', 'tableStyles', 'colors', 'extLst']

/** Appends a dxf to the exported styles part and returns its index. Equal styles share one. */
export async function addDxf(ctx: ExportContext, style: IStyleData): Promise<number> {
  const rel = (await ctx.pkg.rels(ctx.workbookPath)).find((candidate) => candidate.type.endsWith('/styles'))
  const doc = rel ? await ctx.pkg.xml(rel.target) : null
  if (!doc) throw new Error('The exported workbook has no styles part.')
  const root = doc.documentElement
  let dxfs = child(root, 'dxfs')
  if (!dxfs) {
    ;[dxfs] = fragment(doc, xml('dxfs', { count: 0 }))
    const next = children(root).find((el) => STYLES_ORDER.indexOf(el.localName) > STYLES_ORDER.indexOf('dxfs'))
    if (next) root.insertBefore(dxfs, next)
    else root.appendChild(dxfs)
  }
  const markup = dxfOut(style)
  const existing = children(dxfs, 'dxf')
  const known = dxfKeys.get(doc) ?? new Map<string, number>()
  dxfKeys.set(doc, known)
  const hit = known.get(markup)
  if (hit !== undefined) return hit
  const [el] = fragment(doc, markup)
  dxfs.appendChild(el)
  dxfs.setAttribute('count', String(existing.length + 1))
  known.set(markup, existing.length)
  return existing.length
}

const dxfKeys = new WeakMap<Document, Map<string, number>>()
