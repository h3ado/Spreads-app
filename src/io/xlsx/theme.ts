import { REL, type XlsxPackage } from './package'
import { attr, child, children, path } from './xml'
import { DEFAULT_THEME_COLORS } from './styles'

/**
 * The workbook theme (xl/theme/theme1.xml). Cells coloured "Accent 1, lighter 40%"
 * store a theme slot and a tint, not a colour, so the import needs the file's own
 * palette to show the colours the author saw.
 */

export interface ThemeInfo {
  /** In theme-index order: lt1, dk1, lt2, dk2, accent1-6, hlink, folHlink. */
  palette: string[]
  /** Raw theme part, kept so an export writes the same theme back. */
  xml: string | null
  minorFont: string | null
  majorFont: string | null
}

/** <a:srgbClr val=".."/> or <a:sysClr lastClr=".."/> inside a scheme colour. */
function schemeColor(el: Element | null): string | null {
  const srgb = child(el, 'srgbClr')
  if (srgb) return attr(srgb, 'val')
  const sys = child(el, 'sysClr')
  if (sys) return attr(sys, 'lastClr') ?? (attr(sys, 'val') === 'window' ? 'FFFFFF' : '000000')
  return null
}

export async function readTheme(pkg: XlsxPackage, workbookPath: string): Promise<ThemeInfo> {
  const rel = (await pkg.relsOfType(workbookPath, REL.theme))[0]
  const source = rel ? await pkg.text(rel.target) : null
  const doc = rel ? await pkg.xml(rel.target) : null
  const scheme = path(doc?.documentElement, 'themeElements', 'clrScheme')
  const palette = [...DEFAULT_THEME_COLORS]
  if (scheme) {
    const get = (name: string) => schemeColor(child(scheme, name))
    // The file lists dk1, lt1, dk2, lt2; cells refer to them as 0=lt1, 1=dk1, 2=lt2, 3=dk2.
    const order = ['lt1', 'dk1', 'lt2', 'dk2', 'accent1', 'accent2', 'accent3', 'accent4', 'accent5', 'accent6', 'hlink', 'folHlink']
    order.forEach((name, i) => {
      const hex = get(name)
      if (hex && /^[0-9a-f]{6}$/i.test(hex)) palette[i] = hex.toUpperCase()
    })
  }
  const fonts = path(doc?.documentElement, 'themeElements', 'fontScheme')
  const latin = (name: string) => attr(child(child(fonts, name), 'latin'), 'typeface')
  return { palette, xml: source, minorFont: latin('minorFont'), majorFont: latin('majorFont') }
}

/** Theme colour slots by their scheme names, for DrawingML <a:schemeClr val="accent1"/>. */
export function schemeColorHex(palette: readonly string[], name: string): string | null {
  const index: Record<string, number> = {
    bg1: 0, lt1: 0, tx1: 1, dk1: 1, bg2: 2, lt2: 2, tx2: 3, dk2: 3,
    accent1: 4, accent2: 5, accent3: 6, accent4: 7, accent5: 8, accent6: 9, hlink: 10, folHlink: 11,
  }
  const i = index[name]
  return i === undefined ? null : palette[i] ?? null
}

export function themeChildren(doc: Document | null): Element[] {
  return children(doc?.documentElement)
}

/** The app's workbook theme (src/workbook/themes/feature.ts), when the user chose one. */
export const THEME_RESOURCE = 'SHEET_WORKBOOK_THEME_PLUGIN'

interface AppTheme {
  name?: string
  /** Twelve colours in theme-index order (lt1, dk1, lt2, dk2, accent1-6, hlink, folHlink). */
  palette?: string[]
  majorFont?: string
  minorFont?: string
}

/**
 * Writes the theme chosen in the app into the theme part (colour scheme and
 * fonts; the effect scheme of the part already there is kept), and the body
 * font as the Normal style's font. Runs after exportView, which writes an
 * imported file's own theme part back first.
 */
export async function exportTheme(ctx: { pkg: XlsxPackage; workbookPath: string; resources: Record<string, unknown> }): Promise<void> {
  const theme = (ctx.resources[THEME_RESOURCE] as { theme?: AppTheme | null } | undefined)?.theme
  const palette = theme?.palette
  if (!theme || !palette || palette.length !== 12 || !palette.every((hex) => /^[0-9A-F]{6}$/i.test(hex))) return
  const rel = (await ctx.pkg.relsOfType(ctx.workbookPath, REL.theme))[0]
  const doc = rel ? await ctx.pkg.xml(rel.target) : null
  const root = doc?.documentElement
  const elements = path(root, 'themeElements')
  const scheme = child(elements, 'clrScheme')
  if (!doc || !root || !scheme) return
  if (theme.name) {
    root.setAttribute('name', theme.name)
    scheme.setAttribute('name', theme.name)
  }
  // The file lists dk1, lt1, dk2, lt2; the palette is in theme-index order (lt1, dk1, lt2, dk2).
  const order: Array<[string, number]> = [['dk1', 1], ['lt1', 0], ['dk2', 3], ['lt2', 2], ['accent1', 4], ['accent2', 5], ['accent3', 6], ['accent4', 7], ['accent5', 8], ['accent6', 9], ['hlink', 10], ['folHlink', 11]]
  const ns = scheme.namespaceURI
  const qualified = (name: string) => `${scheme.prefix ? `${scheme.prefix}:` : ''}${name}`
  for (const [name, index] of order) {
    let slot = child(scheme, name)
    if (!slot) {
      slot = doc.createElementNS(ns, qualified(name))
      scheme.appendChild(slot)
    }
    while (slot.firstChild) slot.removeChild(slot.firstChild)
    const color = doc.createElementNS(ns, qualified('srgbClr'))
    color.setAttribute('val', palette[index].toUpperCase())
    slot.appendChild(color)
  }
  const fonts = child(elements, 'fontScheme')
  if (fonts && theme.name) fonts.setAttribute('name', theme.name)
  const setLatin = (which: string, face: string | undefined) => {
    const latin = child(child(fonts, which), 'latin')
    if (latin && face) latin.setAttribute('typeface', face)
  }
  setLatin('majorFont', theme.majorFont)
  setLatin('minorFont', theme.minorFont)
  // The Normal style's font (the first font) is the theme's body font.
  if (theme.minorFont) {
    const stylesRel = (await ctx.pkg.relsOfType(ctx.workbookPath, REL.styles))[0]
    const styles = stylesRel ? await ctx.pkg.xml(stylesRel.target) : null
    const first = child(child(styles?.documentElement, 'fonts'), 'font')
    child(first, 'name')?.setAttribute('val', theme.minorFont)
  }
}
