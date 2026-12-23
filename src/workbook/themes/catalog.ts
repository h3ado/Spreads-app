/**
 * Workbook themes: a colour set (Excel's twelve theme slots) and a font pair.
 * Pure data. Palettes are in theme-index order, as cells refer to them:
 * lt1, dk1, lt2, dk2, accent1-6, hlink, folHlink (see src/io/xlsx/theme.ts).
 */
import { applyTint, DEFAULT_THEME_COLORS } from '../../io/xlsx/styles'

export interface WorkbookTheme {
  id: string
  name: string
  /** Twelve RRGGBB colours in theme-index order. */
  palette: string[]
  /** Headings font (Excel's major font). */
  majorFont: string
  /** Body font (Excel's minor font). */
  minorFont: string
}

export const THEME_SLOTS = ['lt1', 'dk1', 'lt2', 'dk2', 'accent1', 'accent2', 'accent3', 'accent4', 'accent5', 'accent6', 'hlink', 'folHlink'] as const
export type ThemeSlot = (typeof THEME_SLOTS)[number]

const p = (lt2: string, dk2: string, accents: string[], hlink: string, folHlink: string) => ['FFFFFF', '000000', lt2, dk2, ...accents, hlink, folHlink]

export const THEMES: WorkbookTheme[] = [
  { id: 'office', name: 'Office', palette: p('E8E8E8', '0E2841', ['156082', 'E97132', '196B24', '0F9ED5', 'A02B93', '4EA72E'], '467886', '96607D'), majorFont: 'Aptos Display', minorFont: 'Aptos Narrow' },
  { id: 'office-2013', name: 'Office 2013 - 2022', palette: [...DEFAULT_THEME_COLORS], majorFont: 'Calibri Light', minorFont: 'Calibri' },
  { id: 'office-2007', name: 'Office 2007 - 2010', palette: p('EEECE1', '1F497D', ['4F81BD', 'C0504D', '9BBB59', '8064A2', '4BACC6', 'F79646'], '0000FF', '800080'), majorFont: 'Cambria', minorFont: 'Calibri' },
  { id: 'blue', name: 'Blue', palette: p('DBEFF9', '17406D', ['0F6FC6', '009DD9', '0BD0D9', '10CF9B', '7CCA62', 'A5C249'], 'F49100', '85DFD0'), majorFont: 'Calibri Light', minorFont: 'Calibri' },
  { id: 'green', name: 'Green', palette: p('E3DED1', '455F51', ['549E39', '8AB833', 'C0CF3A', '029676', '4AB5C4', '0989B1'], '6B9F25', 'BA6906'), majorFont: 'Calibri Light', minorFont: 'Calibri' },
  { id: 'orange', name: 'Orange', palette: p('FBEEC9', '637052', ['E48312', 'BD582C', '865640', '9B8357', 'C2BC80', '94A088'], '2998E3', '8C8C8C'), majorFont: 'Calibri Light', minorFont: 'Calibri' },
  { id: 'violet', name: 'Violet', palette: p('DCD8DC', '373545', ['AD84C6', '8784C7', '5D739A', '6997AF', '84ACB6', '6F8183'], '69A020', '8C8C8C'), majorFont: 'Calibri Light', minorFont: 'Calibri' },
  { id: 'grayscale', name: 'Grayscale', palette: p('F8F8F8', '000000', ['DDDDDD', 'B2B2B2', '969696', '808080', '5F5F5F', '4D4D4D'], '5F5F5F', '919191'), majorFont: 'Arial', minorFont: 'Arial' },
]

/** Page Layout › Fonts: heading and body font pairs (those of the themes, then a few common ones). */
export const THEME_FONTS: ReadonlyArray<{ id: string; name: string; majorFont: string; minorFont: string }> = [
  { id: 'office', name: 'Office (Aptos Display, Aptos Narrow)', majorFont: 'Aptos Display', minorFont: 'Aptos Narrow' },
  { id: 'office-2013', name: 'Office 2013 - 2022 (Calibri Light, Calibri)', majorFont: 'Calibri Light', minorFont: 'Calibri' },
  { id: 'office-2007', name: 'Office 2007 - 2010 (Cambria, Calibri)', majorFont: 'Cambria', minorFont: 'Calibri' },
  { id: 'arial', name: 'Arial (Arial, Arial)', majorFont: 'Arial', minorFont: 'Arial' },
  { id: 'georgia', name: 'Georgia (Georgia, Verdana)', majorFont: 'Georgia', minorFont: 'Verdana' },
  { id: 'times', name: 'Times New Roman (Times New Roman, Arial)', majorFont: 'Times New Roman', minorFont: 'Arial' },
  { id: 'trebuchet', name: 'Trebuchet (Trebuchet MS, Trebuchet MS)', majorFont: 'Trebuchet MS', minorFont: 'Trebuchet MS' },
  { id: 'courier', name: 'Courier (Courier New, Courier New)', majorFont: 'Courier New', minorFont: 'Courier New' },
]

export const DEFAULT_THEME_ID = 'office-2013'

export function themeById(id: string | null | undefined): WorkbookTheme {
  return THEMES.find((theme) => theme.id === id) ?? THEMES.find((theme) => theme.id === DEFAULT_THEME_ID)!
}

/** A theme colour reference: slot plus Excel tint (-1..1). */
export interface ThemeColorRef {
  theme: ThemeSlot
  tint?: number
}

/** #RRGGBB of a theme colour in `palette`. */
export function resolveThemeColor(palette: readonly string[], ref: ThemeColorRef): string {
  const hex = palette[THEME_SLOTS.indexOf(ref.theme)] ?? '000000'
  return `#${ref.tint ? applyTint(hex, ref.tint) : hex.toUpperCase()}`
}

/** The tints Excel's colour picker offers under each theme colour (light slots darken, dark ones lighten). */
export const PICKER_TINTS: Record<'light' | 'dark' | 'accent', number[]> = {
  light: [0, -0.05, -0.15, -0.25, -0.35, -0.5],
  dark: [0, 0.5, 0.35, 0.25, 0.15, 0.05],
  accent: [0, 0.8, 0.6, 0.4, -0.25, -0.5],
}

/** Every colour a theme produces through Excel's picker and built-in styles, keyed by slot+tint. */
export function themeColorSet(palette: readonly string[]): Map<string, string> {
  const out = new Map<string, string>()
  THEME_SLOTS.forEach((slot, i) => {
    const kind = i === 0 || i === 2 ? 'light' : i === 1 || i === 3 ? 'dark' : 'accent'
    const tints = new Set([...PICKER_TINTS[kind], ...(kind === 'accent' ? [0.5] : [])])
    for (const tint of i >= 10 ? [0] : tints) out.set(`${slot}:${tint}`, resolveThemeColor(palette, { theme: slot, tint }))
  })
  return out
}
