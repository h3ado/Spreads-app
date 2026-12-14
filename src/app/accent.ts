/**
 * The accent colour the user picked in Customise (ui-settings `accent`, a #rrggbb or null for
 * the theme's own). Pure colour maths: the app's CSS variables for it, and a 50–900 scale
 * for Univer's `primary` palette (selection, active tab, buttons). Applied by theme.ts
 * (page) and src/workbook/darkmode.ts (Univer).
 */

type Rgb = [number, number, number]

export const ACCENT_PATTERN = /^#[0-9a-f]{6}$/

export function normaliseAccent(value: unknown): string | null {
  return typeof value === 'string' && ACCENT_PATTERN.test(value.toLowerCase()) ? value.toLowerCase() : null
}

const toRgb = (hex: string): Rgb => [1, 3, 5].map((i) => parseInt(hex.slice(i, i + 2), 16)) as Rgb
const toHex = (rgb: Rgb): string => `#${rgb.map((c) => Math.round(Math.min(255, Math.max(0, c))).toString(16).padStart(2, '0')).join('')}`

/** `amount` of `other` mixed into `hex` (0 = hex, 1 = other). */
export function mix(hex: string, other: string, amount: number): string {
  const a = toRgb(hex)
  const b = toRgb(other)
  return toHex(a.map((c, i) => c + (b[i] - c) * amount) as Rgb)
}

/** WCAG relative luminance. */
export function luminance(hex: string): number {
  const [r, g, b] = toRgb(hex).map((c) => {
    const s = c / 255
    return s <= 0.03928 ? s / 12.92 : ((s + 0.055) / 1.055) ** 2.4
  })
  return 0.2126 * r + 0.7152 * g + 0.0722 * b
}

export function contrast(a: string, b: string): number {
  const [hi, lo] = [luminance(a), luminance(b)].sort((x, y) => y - x)
  return (hi + 0.05) / (lo + 0.05)
}

/** The colour actually used: on dark schemes a dark pick is lifted so it still stands out. */
export function accentFor(hex: string, scheme: 'light' | 'dark'): string {
  if (scheme === 'dark' && luminance(hex) < 0.18) return mix(hex, '#ffffff', 0.3)
  return hex
}

/** The app's CSS variables for an accent (set on <html>; removed again for the theme default). */
export function accentCssVars(hex: string, scheme: 'light' | 'dark'): Record<string, string> {
  const accent = accentFor(hex, scheme)
  const text = contrast(accent, '#ffffff') >= contrast(accent, '#111111') ? '#ffffff' : '#111111'
  return {
    '--sa-accent': accent,
    '--sa-accent-text': text,
    '--sa-selected': `color-mix(in srgb, ${accent} ${scheme === 'dark' ? 28 : 14}%, var(--sa-bg))`,
    '--sa-focus': scheme === 'dark' ? mix(accent, '#ffffff', 0.25) : mix(accent, '#000000', 0.15),
  }
}

export const ACCENT_VARS = ['--sa-accent', '--sa-accent-text', '--sa-selected', '--sa-focus'] as const

/** A 50–900 scale around the accent (500), the shape of Univer's palette colours. */
export function accentScale(hex: string): Record<number, string> {
  return {
    50: mix(hex, '#ffffff', 0.92),
    100: mix(hex, '#ffffff', 0.82),
    200: mix(hex, '#ffffff', 0.64),
    300: mix(hex, '#ffffff', 0.44),
    400: mix(hex, '#ffffff', 0.22),
    500: hex,
    600: mix(hex, '#000000', 0.14),
    700: mix(hex, '#000000', 0.28),
    800: mix(hex, '#000000', 0.42),
    900: mix(hex, '#000000', 0.56),
  }
}

/** The picks offered in Customise (the free colour picker covers the rest). */
export const ACCENT_PRESETS: Array<{ name: string; hex: string }> = [
  { name: 'Blue', hex: '#3370ff' },
  { name: 'Purple', hex: '#7c3aed' },
  { name: 'Pink', hex: '#db2777' },
  { name: 'Red', hex: '#dc2626' },
  { name: 'Orange', hex: '#ea580c' },
  { name: 'Green', hex: '#16a34a' },
  { name: 'Teal', hex: '#0d9488' },
  { name: 'Graphite', hex: '#4b5563' },
]
