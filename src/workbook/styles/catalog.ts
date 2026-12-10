/**
 * Excel's built-in cell styles (Home > Cell Styles), resolved against the
 * workbook theme, and how applying a named style changes a cell. Pure.
 *
 * Definitions follow Excel 2013+ (styles.xml of a new workbook). Colours that
 * Excel stores as theme slots are theme references here, so the gallery and
 * the applied formatting follow the active theme.
 */
import type { IStyleData } from '@univerjs/presets'
import { resolveThemeColor, type ThemeColorRef } from '../themes/catalog'

export type StyleCategory = 'good' | 'data' | 'titles' | 'themed' | 'number' | 'custom'

export const CATEGORY_TITLES: Record<StyleCategory, string> = {
  custom: 'Custom',
  good: 'Good, Bad and Neutral',
  data: 'Data and Model',
  titles: 'Titles and Headings',
  themed: 'Themed Cell Styles',
  number: 'Number Format',
}

/** What a style sets when applied (Excel's "Style includes" boxes); the cell keeps the rest. */
export interface StyleIncludes {
  number: boolean
  alignment: boolean
  font: boolean
  border: boolean
  fill: boolean
}

export const ALL_INCLUDES: StyleIncludes = { number: true, alignment: true, font: true, border: true, fill: true }

/** Univer style keys per "Style includes" category. */
export const CATEGORY_KEYS: Record<keyof StyleIncludes, Array<keyof IStyleData>> = {
  number: ['n'],
  alignment: ['ht', 'vt', 'tb', 'tr', 'td', 'pd'],
  font: ['ff', 'fs', 'it', 'bl', 'ul', 'st', 'ol', 'cl', 'va', 'bbl'],
  border: ['bd'],
  fill: ['bg'],
}

type ColorSpec = string | ThemeColorRef
type Edge = { style: number; color: ColorSpec }

interface BuiltinDef {
  name: string
  builtinId: number
  category: Exclude<StyleCategory, 'custom'>
  includes: StyleIncludes
  font?: { bold?: boolean; italic?: boolean; size?: number; color?: ColorSpec; heading?: boolean }
  fill?: ColorSpec
  border?: Partial<Record<'t' | 'b' | 'l' | 'r', Edge>>
  numFmt?: string
}

/** A named style ready to apply: Univer formatting plus what it includes. */
export interface NamedStyle {
  name: string
  category: StyleCategory
  /** Excel's builtinId for <cellStyle>, when built in. */
  builtinId?: number
  style: IStyleData
  includes: StyleIncludes
}

/** Univer border styles (see BORDER_IN in src/io/xlsx/styles.ts). */
const THIN = 1
const DOUBLE = 7
const MEDIUM = 8
const THICK = 13

const inc = (parts: Array<keyof StyleIncludes>): StyleIncludes => ({
  number: parts.includes('number'),
  alignment: parts.includes('alignment'),
  font: parts.includes('font'),
  border: parts.includes('border'),
  fill: parts.includes('fill'),
})
const box = (style: number, color: ColorSpec) => ({ t: { style, color }, b: { style, color }, l: { style, color }, r: { style, color } })
const dk1: ThemeColorRef = { theme: 'dk1' }
const lt1: ThemeColorRef = { theme: 'lt1' }
const dk2: ThemeColorRef = { theme: 'dk2' }
const accent = (n: number, tint?: number): ThemeColorRef => ({ theme: `accent${n}` as ThemeColorRef['theme'], ...(tint ? { tint } : {}) })

const COMMA = '_(* #,##0.00_);_(* \\(#,##0.00\\);_(* "-"??_);_(@_)'
const COMMA0 = '_(* #,##0_);_(* \\(#,##0\\);_(* "-"??_);_(@_)'
const CURRENCY = '_("$"* #,##0.00_);_("$"* \\(#,##0.00\\);_("$"* "-"??_);_(@_)'
const CURRENCY0 = '_("$"* #,##0_);_("$"* \\(#,##0\\);_("$"* "-"??_);_(@_)'

const BUILTINS: BuiltinDef[] = [
  { name: 'Normal', builtinId: 0, category: 'good', includes: inc(['number', 'alignment', 'font', 'border', 'fill']) },
  { name: 'Bad', builtinId: 27, category: 'good', includes: inc(['font', 'fill']), font: { color: '#9C0006' }, fill: '#FFC7CE' },
  { name: 'Good', builtinId: 26, category: 'good', includes: inc(['font', 'fill']), font: { color: '#006100' }, fill: '#C6EFCE' },
  { name: 'Neutral', builtinId: 28, category: 'good', includes: inc(['font', 'fill']), font: { color: '#9C5700' }, fill: '#FFEB9C' },

  { name: 'Calculation', builtinId: 22, category: 'data', includes: inc(['font', 'border', 'fill']), font: { bold: true, color: '#FA7D00' }, fill: '#F2F2F2', border: box(THIN, '#7F7F7F') },
  { name: 'Check Cell', builtinId: 23, category: 'data', includes: inc(['font', 'border', 'fill']), font: { bold: true, color: lt1 }, fill: '#A5A5A5', border: box(DOUBLE, '#3F3F3F') },
  { name: 'Explanatory Text', builtinId: 53, category: 'data', includes: inc(['font']), font: { italic: true, color: '#7F7F7F' } },
  { name: 'Input', builtinId: 20, category: 'data', includes: inc(['font', 'border', 'fill']), font: { color: '#3F3F76' }, fill: '#FFCC99', border: box(THIN, '#7F7F7F') },
  { name: 'Linked Cell', builtinId: 24, category: 'data', includes: inc(['font', 'border']), font: { color: '#FA7D00' }, border: { b: { style: DOUBLE, color: '#FF8001' } } },
  { name: 'Note', builtinId: 10, category: 'data', includes: inc(['border', 'fill']), fill: '#FFFFCC', border: box(THIN, '#B2B2B2') },
  { name: 'Output', builtinId: 21, category: 'data', includes: inc(['font', 'border', 'fill']), font: { bold: true, color: '#3F3F3F' }, fill: '#F2F2F2', border: box(THIN, '#3F3F3F') },
  { name: 'Warning Text', builtinId: 11, category: 'data', includes: inc(['font']), font: { color: '#FF0000' } },

  { name: 'Heading 1', builtinId: 16, category: 'titles', includes: inc(['font', 'border']), font: { bold: true, size: 15, color: dk2 }, border: { b: { style: THICK, color: accent(1) } } },
  { name: 'Heading 2', builtinId: 17, category: 'titles', includes: inc(['font', 'border']), font: { bold: true, size: 13, color: dk2 }, border: { b: { style: THICK, color: accent(1, 0.5) } } },
  { name: 'Heading 3', builtinId: 18, category: 'titles', includes: inc(['font', 'border']), font: { bold: true, color: dk2 }, border: { b: { style: MEDIUM, color: accent(1, 0.4) } } },
  { name: 'Heading 4', builtinId: 19, category: 'titles', includes: inc(['font']), font: { bold: true, color: dk2 } },
  { name: 'Title', builtinId: 15, category: 'titles', includes: inc(['font']), font: { size: 18, color: dk2, heading: true } },
  { name: 'Total', builtinId: 25, category: 'titles', includes: inc(['font', 'border']), font: { bold: true, color: dk1 }, border: { t: { style: THIN, color: accent(1) }, b: { style: DOUBLE, color: accent(1) } } },

  ...[1, 2, 3, 4, 5, 6].flatMap((n): BuiltinDef[] => [
    { name: `20% - Accent${n}`, builtinId: 30 + (n - 1) * 4, category: 'themed', includes: inc(['font', 'fill']), font: { color: dk1 }, fill: accent(n, 0.8) },
    { name: `40% - Accent${n}`, builtinId: 31 + (n - 1) * 4, category: 'themed', includes: inc(['font', 'fill']), font: { color: dk1 }, fill: accent(n, 0.6) },
    { name: `60% - Accent${n}`, builtinId: 32 + (n - 1) * 4, category: 'themed', includes: inc(['font', 'fill']), font: { color: lt1 }, fill: accent(n, 0.4) },
    { name: `Accent${n}`, builtinId: 29 + (n - 1) * 4, category: 'themed', includes: inc(['font', 'fill']), font: { color: lt1 }, fill: accent(n) },
  ]),

  { name: 'Comma', builtinId: 3, category: 'number', includes: inc(['number']), numFmt: COMMA },
  { name: 'Comma [0]', builtinId: 6, category: 'number', includes: inc(['number']), numFmt: COMMA0 },
  { name: 'Currency', builtinId: 4, category: 'number', includes: inc(['number']), numFmt: CURRENCY },
  { name: 'Currency [0]', builtinId: 7, category: 'number', includes: inc(['number']), numFmt: CURRENCY0 },
  { name: 'Percent', builtinId: 5, category: 'number', includes: inc(['number']), numFmt: '0%' },
]

export const BUILTIN_STYLE_NAMES: readonly string[] = BUILTINS.map((def) => def.name)

const color = (spec: ColorSpec, palette: readonly string[]) => (typeof spec === 'string' ? spec : resolveThemeColor(palette, spec))

function resolve(def: BuiltinDef, palette: readonly string[], headingFont: string | null): NamedStyle {
  const style: IStyleData = {}
  if (def.font?.bold) style.bl = 1
  if (def.font?.italic) style.it = 1
  if (def.font?.size) style.fs = def.font.size
  if (def.font?.heading && headingFont) style.ff = headingFont
  if (def.font?.color) {
    const rgb = color(def.font.color, palette)
    // Black body text is the default; leaving it out keeps cells plain.
    if (rgb !== '#000000') style.cl = { rgb }
  }
  if (def.fill) style.bg = { rgb: color(def.fill, palette) }
  if (def.border) {
    const bd: NonNullable<IStyleData['bd']> = {}
    for (const [side, edge] of Object.entries(def.border)) bd[side as 't'] = { s: edge.style, cl: { rgb: color(edge.color, palette) } }
    style.bd = bd
  }
  if (def.numFmt) style.n = { pattern: def.numFmt }
  return { name: def.name, category: def.category, builtinId: def.builtinId, style, includes: def.includes }
}

/** All built-in styles for a theme. */
export function builtinStyles(palette: readonly string[], headingFont: string | null = null): NamedStyle[] {
  return BUILTINS.map((def) => resolve(def, palette, headingFont))
}

/** Saved custom style (the workbook resource holds these). */
export interface CustomStyle {
  name: string
  style: IStyleData
  includes: StyleIncludes
}

/** The keys of `style` that a style with these includes sets. */
export function pickIncluded(style: IStyleData | null | undefined, includes: StyleIncludes): IStyleData {
  const out: Record<string, unknown> = {}
  for (const [part, keys] of Object.entries(CATEGORY_KEYS) as Array<[keyof StyleIncludes, Array<keyof IStyleData>]>) {
    if (!includes[part]) continue
    for (const key of keys) if (style?.[key] !== undefined && style?.[key] !== null) out[key] = style[key]
  }
  return out as IStyleData
}

/**
 * A cell's formatting after a named style is applied: the categories the style
 * includes are replaced (cleared first, so "Normal" resets everything), the rest
 * of the cell's formatting stays. Null means no formatting at all.
 */
export function applyNamedStyle(current: IStyleData | null | undefined, named: Pick<NamedStyle, 'style' | 'includes'>): IStyleData | null {
  const out: Record<string, unknown> = { ...(current ?? {}) }
  for (const [part, keys] of Object.entries(CATEGORY_KEYS) as Array<[keyof StyleIncludes, string[]]>) {
    if (named.includes[part]) for (const key of keys) delete out[key]
  }
  Object.assign(out, pickIncluded(named.style, named.includes))
  for (const key of Object.keys(out)) if (out[key] === undefined || out[key] === null) delete out[key]
  return Object.keys(out).length ? (out as IStyleData) : null
}

/** True when the cell's formatting is exactly what the style sets in its categories. */
export function styleMatches(current: IStyleData | null | undefined, named: Pick<NamedStyle, 'style' | 'includes'>): boolean {
  const mine = pickIncluded(current, named.includes)
  const theirs = pickIncluded(named.style, named.includes)
  return JSON.stringify(sortKeys(mine)) === JSON.stringify(sortKeys(theirs))
}

function sortKeys(value: unknown): unknown {
  if (Array.isArray(value)) return value.map(sortKeys)
  if (value && typeof value === 'object') return Object.fromEntries(Object.keys(value).sort().map((key) => [key, sortKeys((value as Record<string, unknown>)[key])]))
  return value
}

/** CSS for a gallery preview of a style. */
export function previewCss(style: IStyleData): Record<string, string> {
  const css: Record<string, string> = {}
  if (style.bl) css.fontWeight = '700'
  if (style.it) css.fontStyle = 'italic'
  if (style.fs) css.fontSize = `${Math.min(15, Math.max(10, style.fs * 0.85))}px`
  if (style.ff) css.fontFamily = style.ff
  if (style.cl?.rgb) css.color = style.cl.rgb
  if (style.bg?.rgb) css.background = style.bg.rgb
  const edge = (side: 't' | 'b' | 'l' | 'r') => {
    const b = style.bd?.[side]
    if (!b?.s) return undefined
    const width = b.s === THICK ? 3 : b.s === MEDIUM ? 2 : b.s === DOUBLE ? 3 : 1
    return `${width}px ${b.s === DOUBLE ? 'double' : 'solid'} ${b.cl?.rgb ?? '#000'}`
  }
  const sides = { t: 'borderTop', b: 'borderBottom', l: 'borderLeft', r: 'borderRight' } as const
  for (const [key, prop] of Object.entries(sides)) {
    const value = edge(key as 't')
    if (value) css[prop] = value
  }
  return css
}

/** Reads saved custom styles defensively. */
export function readCustomStyles(raw: unknown): CustomStyle[] {
  const list = (raw as { custom?: unknown } | null)?.custom
  if (!Array.isArray(list)) return []
  const out: CustomStyle[] = []
  for (const entry of list) {
    if (!entry || typeof entry !== 'object') continue
    const { name, style, includes } = entry as Partial<CustomStyle>
    if (typeof name !== 'string' || !name.trim() || !style || typeof style !== 'object') continue
    out.push({ name: name.trim(), style, includes: { ...ALL_INCLUDES, ...(includes ?? {}) } })
  }
  return out
}
