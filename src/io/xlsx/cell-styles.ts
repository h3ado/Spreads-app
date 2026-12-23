import type { ICellData, IStyleData } from '@univerjs/presets'
import { builtinStyles, type CustomStyle, type NamedStyle, readCustomStyles, styleMatches, type StyleIncludes } from '../../workbook/styles/catalog'
import { parseCell } from '../a1'
import type { ExportContext, ImportContext } from './context'
import { REL } from './package'
import { BORDER_IN, BORDER_OUT, colorOfElement, colorOut, H_ALIGN_IN, H_ALIGN_OUT, V_ALIGN_IN, V_ALIGN_OUT, underlineIn, underlineOut } from './styles'
import { readTheme } from './theme'
import { attr, child, children, escapeXml, fragment, numAttr, val } from './xml'

/**
 * Named cell styles (Home > Cell Styles): <cellStyleXfs> and <cellStyles> in
 * styles.xml, in both directions.
 *
 * The app keeps custom styles and the names of the built-in styles it applied
 * in SHEET_CELL_STYLES_PLUGIN (src/workbook/styles/feature.ts). On export each
 * becomes a style entry, and a cell whose formatting is exactly that style's
 * (in the categories the style includes) is linked to it, so Excel's gallery
 * shows it as applied. Cell formatting itself is written by ExcelJS as always.
 * On import, custom styles come back as custom styles, and built-in styles that
 * cells use are listed as used.
 */

export const CELL_STYLES_RESOURCE = 'SHEET_CELL_STYLES_PLUGIN'
const BUILTIN_NUMFMTS: Record<string, number> = { General: 0, '0': 1, '0.00': 2, '#,##0': 3, '#,##0.00': 4, '0%': 9, '0.00%': 10, '0.00E+00': 11 }

interface StylesState {
  custom?: unknown
  used?: string[]
}

// ------------------------------------------------------------------ export

const argb = (rgb: unknown) => colorOut(typeof rgb === "string" ? rgb : undefined)?.argb

function fontXml(style: IStyleData, defaultName: string): string {
  const parts: string[] = []
  if (style.bl) parts.push('<b/>')
  if (style.it) parts.push('<i/>')
  if (style.st?.s) parts.push('<strike/>')
  const underline = underlineOut(style.ul)
  if (underline !== null) parts.push(underline ? `<u val="${underline}"/>` : '<u/>')
  if (style.va === 3) parts.push('<vertAlign val="superscript"/>')
  else if (style.va === 2) parts.push('<vertAlign val="subscript"/>')
  parts.push(`<sz val="${style.fs ?? 11}"/>`)
  const color = argb(style.cl?.rgb)
  parts.push(color ? `<color rgb="${color}"/>` : '<color theme="1"/>')
  parts.push(`<name val="${escapeXml(style.ff ?? defaultName)}"/>`, '<family val="2"/>')
  return `<font>${parts.join('')}</font>`
}

function fillXml(style: IStyleData): string | null {
  const color = argb(style.bg?.rgb)
  return color ? `<fill><patternFill patternType="solid"><fgColor rgb="${color}"/><bgColor indexed="64"/></patternFill></fill>` : null
}

function borderXml(style: IStyleData): string | null {
  const bd = style.bd
  if (!bd) return null
  const side = (tag: string, key: 't' | 'b' | 'l' | 'r') => {
    const edge = bd[key]
    const name = edge?.s ? BORDER_OUT[edge.s] : undefined
    if (!name) return `<${tag}/>`
    const color = argb(edge?.cl?.rgb) ?? 'FF000000'
    return `<${tag} style="${name}"><color rgb="${color}"/></${tag}>`
  }
  return `<border>${side('left', 'l')}${side('right', 'r')}${side('top', 't')}${side('bottom', 'b')}<diagonal/></border>`
}

function alignmentXml(style: IStyleData): string {
  const attrs: string[] = []
  if (style.ht && H_ALIGN_OUT[style.ht]) attrs.push(`horizontal="${H_ALIGN_OUT[style.ht]}"`)
  if (style.vt && V_ALIGN_OUT[style.vt]) attrs.push(`vertical="${V_ALIGN_OUT[style.vt] === 'middle' ? 'center' : V_ALIGN_OUT[style.vt]}"`)
  if (style.tb === 3) attrs.push('wrapText="1"')
  return attrs.length ? `<alignment ${attrs.join(' ')}/>` : ''
}

/** Appends `markup` to a list element (fonts, fills, …) unless an equal entry exists; returns its index. */
function intern(doc: Document, list: Element, markup: string, compare: (el: Element) => string): number {
  const existing = children(list)
  const probe = fragment(doc, markup)[0]
  const key = compare(probe)
  const found = existing.findIndex((el) => compare(el) === key)
  if (found >= 0) return found
  list.appendChild(probe)
  list.setAttribute('count', String(existing.length + 1))
  return existing.length
}

const canonical = (el: Element): string => {
  const attrs = [...Array.from(el.attributes)].filter((a) => !a.name.startsWith('xmlns')).map((a) => `${a.name}=${a.value}`).sort().join(',')
  return `${el.localName}[${attrs}](${children(el).map(canonical).sort().join(';')})`
}

function ensureList(doc: Document, root: Element, name: string, before: string[]): Element {
  let el = child(root, name)
  if (el) return el
  ;[el] = fragment(doc, `<${name} count="0"/>`)
  const next = children(root).find((c) => before.includes(c.localName))
  root.insertBefore(el, next ?? null)
  return el
}

export async function exportCellStyles(ctx: ExportContext): Promise<void> {
  const state = ctx.resources[CELL_STYLES_RESOURCE] as StylesState | undefined
  const custom = readCustomStyles(state)
  const used = new Set(state?.used ?? [])
  if (!custom.length && !used.size) return
  const theme = await readTheme(ctx.pkg, ctx.workbookPath)
  const named: NamedStyle[] = [
    ...custom.map((style): NamedStyle => ({ ...style, category: 'custom' })),
    ...builtinStyles(theme.palette, theme.majorFont).filter((style) => used.has(style.name) && style.name !== 'Normal' && !custom.some((c) => c.name === style.name)),
  ]
  const rel = (await ctx.pkg.relsOfType(ctx.workbookPath, REL.styles))[0]
  const doc = rel ? await ctx.pkg.xml(rel.target) : null
  const root = doc?.documentElement
  if (!doc || !root) return

  const fonts = ensureList(doc, root, 'fonts', ['fills', 'borders', 'cellStyleXfs', 'cellXfs'])
  const fills = ensureList(doc, root, 'fills', ['borders', 'cellStyleXfs', 'cellXfs'])
  const borders = ensureList(doc, root, 'borders', ['cellStyleXfs', 'cellXfs'])
  const styleXfs = ensureList(doc, root, 'cellStyleXfs', ['cellXfs'])
  const cellXfs = child(root, 'cellXfs')
  const cellStyles = ensureList(doc, root, 'cellStyles', ['dxfs', 'tableStyles', 'colors', 'extLst'])
  const defaultFont = val(child(child(fonts, 'font'), 'name')) ?? theme.minorFont ?? 'Calibri'
  // Style 0 is Normal; a styles part without one gets it first.
  if (!children(styleXfs, 'xf').length) {
    styleXfs.appendChild(fragment(doc, '<xf numFmtId="0" fontId="0" fillId="0" borderId="0"/>')[0])
    styleXfs.setAttribute('count', '1')
  }
  if (!children(cellStyles, 'cellStyle').some((el) => attr(el, 'builtinId') === '0')) {
    cellStyles.insertBefore(fragment(doc, '<cellStyle name="Normal" xfId="0" builtinId="0"/>')[0], cellStyles.firstChild)
    cellStyles.setAttribute('count', String(children(cellStyles, 'cellStyle').length))
  }

  const numFmtId = (pattern: string | undefined): number => {
    if (!pattern) return 0
    if (BUILTIN_NUMFMTS[pattern] !== undefined) return BUILTIN_NUMFMTS[pattern]
    const list = ensureList(doc, root, 'numFmts', ['fonts', 'fills', 'borders', 'cellStyleXfs', 'cellXfs'])
    const existing = children(list, 'numFmt')
    const found = existing.find((el) => attr(el, 'formatCode') === pattern)
    if (found) return Number(attr(found, 'numFmtId'))
    const id = Math.max(163, ...existing.map((el) => Number(attr(el, 'numFmtId')) || 0)) + 1
    list.appendChild(fragment(doc, `<numFmt numFmtId="${id}" formatCode="${escapeXml(pattern)}"/>`)[0])
    list.setAttribute('count', String(existing.length + 1))
    return id
  }

  const styleIndex = new Map<string, number>()
  const existingNames = new Set(children(cellStyles, 'cellStyle').map((el) => attr(el, 'name')))
  for (const style of named) {
    if (existingNames.has(style.name)) continue
    const inc = style.includes
    const s = style.style
    const fontId = inc.font ? intern(doc, fonts, fontXml(s, defaultFont), canonical) : 0
    const fillXmlText = inc.fill ? fillXml(s) : null
    const fillId = fillXmlText ? intern(doc, fills, fillXmlText, canonical) : 0
    const borderXmlText = inc.border ? borderXml(s) : null
    const borderId = borderXmlText ? intern(doc, borders, borderXmlText, canonical) : 0
    const fmtId = inc.number ? numFmtId(s.n?.pattern) : 0
    const flag = (on: boolean) => (on ? '1' : '0')
    const xfCount = children(styleXfs, 'xf').length
    styleXfs.appendChild(fragment(doc, `<xf numFmtId="${fmtId}" fontId="${fontId}" fillId="${fillId}" borderId="${borderId}" applyNumberFormat="${flag(inc.number)}" applyFont="${flag(inc.font)}" applyFill="${flag(inc.fill)}" applyBorder="${flag(inc.border)}" applyAlignment="${flag(inc.alignment)}" applyProtection="0">${inc.alignment ? alignmentXml(s) : ''}</xf>`)[0])
    styleXfs.setAttribute('count', String(xfCount + 1))
    const count = children(cellStyles, 'cellStyle').length
    cellStyles.appendChild(fragment(doc, `<cellStyle name="${escapeXml(style.name)}" xfId="${xfCount}"${style.builtinId !== undefined ? ` builtinId="${style.builtinId}"` : ''}/>`)[0])
    cellStyles.setAttribute('count', String(count + 1))
    styleIndex.set(style.name, xfCount)
  }
  if (!cellXfs || !styleIndex.size) return

  // Link cell formats to the styles their cells match.
  const candidates = named.filter((style) => styleIndex.has(style.name))
  const linkOf = new Map<number, number | null>()
  const styleOfCell = (cell: ICellData | undefined): IStyleData | null => {
    if (!cell?.s) return null
    return (typeof cell.s === 'string' ? ctx.data.styles?.[cell.s] : cell.s) ?? null
  }
  for (const sheet of ctx.sheets) {
    for (const c of Array.from(sheet.doc.getElementsByTagNameNS('*', 'c'))) {
      const xf = numAttr(c, 's')
      const ref = attr(c, 'r')
      if (xf === null || !ref || linkOf.get(xf) === null) continue
      const at = parseCell(ref)
      const style = at ? styleOfCell(sheet.data.cellData?.[at.row]?.[at.column] as ICellData | undefined) : null
      const match = style ? candidates.find((named) => styleMatches(style, named)) : undefined
      const target = match ? styleIndex.get(match.name)! : null
      const known = linkOf.get(xf)
      if (known === undefined) linkOf.set(xf, target)
      else if (known !== target) linkOf.set(xf, null)
    }
  }
  const xfs = children(cellXfs, 'xf')
  for (const [index, target] of linkOf) if (target !== null && xfs[index]) xfs[index].setAttribute('xfId', String(target))
}

// ------------------------------------------------------------------ import

function fontIn(font: Element | null | undefined, palette: readonly string[], defaultName: string | null): IStyleData {
  const s: IStyleData = {}
  if (!font) return s
  const on = (name: string) => {
    const el = child(font, name)
    return !!el && attr(el, 'val') !== '0' && attr(el, 'val') !== 'false'
  }
  if (on('b')) s.bl = 1
  if (on('i')) s.it = 1
  if (on('strike')) s.st = { s: 1 }
  const u = child(font, 'u')
  const underline = u && underlineIn(attr(u, 'val') ?? 'single')
  if (underline) s.ul = underline
  const vert = attr(child(font, 'vertAlign'), 'val')
  if (vert === 'superscript') s.va = 3
  else if (vert === 'subscript') s.va = 2
  const size = Number(attr(child(font, 'sz'), 'val'))
  if (size && size !== 11) s.fs = size
  const name = attr(child(font, 'name'), 'val')
  if (name && name !== defaultName) s.ff = name
  const color = colorOfElement(child(font, 'color'), palette)
  if (color && color !== '#000000') s.cl = { rgb: color }
  return s
}

function xfToStyle(xf: Element, lists: { fonts: Element[]; fills: Element[]; borders: Element[]; numFmts: Map<number, string> }, palette: readonly string[], defaultFont: string | null): { style: IStyleData; includes: StyleIncludes } {
  const flag = (name: string) => attr(xf, name) !== '0' && attr(xf, name) !== 'false'
  const includes: StyleIncludes = { number: flag('applyNumberFormat'), alignment: flag('applyAlignment'), font: flag('applyFont'), border: flag('applyBorder'), fill: flag('applyFill') }
  const style: IStyleData = {}
  if (includes.font) Object.assign(style, fontIn(lists.fonts[numAttr(xf, 'fontId') ?? 0], palette, defaultFont))
  if (includes.fill) {
    const pattern = child(lists.fills[numAttr(xf, 'fillId') ?? 0], 'patternFill')
    const color = attr(pattern, 'patternType') && attr(pattern, 'patternType') !== 'none' ? colorOfElement(child(pattern, 'fgColor'), palette) : undefined
    if (color) style.bg = { rgb: color }
  }
  if (includes.border) {
    const border = lists.borders[numAttr(xf, 'borderId') ?? 0]
    const bd: NonNullable<IStyleData['bd']> = {}
    for (const [key, tag] of [['l', 'left'], ['r', 'right'], ['t', 'top'], ['b', 'bottom']] as const) {
      const edge = child(border, tag)
      const kind = attr(edge, 'style')
      if (kind && BORDER_IN[kind]) bd[key] = { s: BORDER_IN[kind], cl: { rgb: colorOfElement(child(edge, 'color'), palette) ?? '#000000' } }
    }
    if (Object.keys(bd).length) style.bd = bd
  }
  if (includes.number) {
    const id = numAttr(xf, 'numFmtId') ?? 0
    const pattern = lists.numFmts.get(id) ?? Object.entries(BUILTIN_NUMFMTS).find(([, n]) => n === id)?.[0]
    if (pattern && pattern !== 'General') style.n = { pattern }
  }
  if (includes.alignment) {
    const alignment = child(xf, 'alignment')
    const h = attr(alignment, 'horizontal')
    const v = attr(alignment, 'vertical')
    if (h && H_ALIGN_IN[h]) style.ht = H_ALIGN_IN[h]
    if (v && V_ALIGN_IN[v]) style.vt = V_ALIGN_IN[v]
    if (attr(alignment, 'wrapText') === '1') style.tb = 3
  }
  return { style, includes }
}

export async function importCellStyles(ctx: ImportContext): Promise<void> {
  const rel = (await ctx.pkg.relsOfType(ctx.workbookPath, REL.styles))[0]
  const root = rel ? (await ctx.pkg.xml(rel.target))?.documentElement : null
  const cellStyles = children(child(root, 'cellStyles'), 'cellStyle')
  if (!root || cellStyles.length <= 1) return
  const styleXfs = children(child(root, 'cellStyleXfs'), 'xf')
  const usedXfIds = new Set(children(child(root, 'cellXfs'), 'xf').map((xf) => numAttr(xf, 'xfId') ?? 0))
  const lists = {
    fonts: children(child(root, 'fonts'), 'font'),
    fills: children(child(root, 'fills'), 'fill'),
    borders: children(child(root, 'borders'), 'border'),
    numFmts: new Map(children(child(root, 'numFmts'), 'numFmt').map((el) => [Number(attr(el, 'numFmtId')), attr(el, 'formatCode') ?? ''])),
  }
  const defaultFont = attr(child(lists.fonts[0], 'name'), 'val')
  const custom: CustomStyle[] = []
  const used: string[] = []
  for (const entry of cellStyles) {
    const name = attr(entry, 'name')
    const xfId = numAttr(entry, 'xfId') ?? 0
    if (!name || attr(entry, 'hidden') === '1') continue
    if (attr(entry, 'builtinId') !== null) {
      if (name !== 'Normal' && usedXfIds.has(xfId)) used.push(name)
      continue
    }
    const xf = styleXfs[xfId]
    if (xf) custom.push({ name, ...xfToStyle(xf, lists, ctx.theme, defaultFont) })
  }
  if (custom.length || used.length) ctx.resources[CELL_STYLES_RESOURCE] = { version: 1, custom, used }
}
