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
