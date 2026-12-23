/**
 * The app's colour scheme: light, dark, following the operating system, or one of two
 * variants: Blackout (true black, a dark scheme) and Paper (warm e-ink paper, a light
 * scheme). Stored with the other UI preferences (src/app/ui-settings.ts).
 *
 * Applied to the page as `data-theme` (always 'light' or 'dark', so everything keyed on
 * dark mode keeps working) plus `data-variant` ('blackout' | 'paper' | 'stealth', absent otherwise) on
 * <html>; the app's CSS variables switch on them. Univer and the charts are switched by
 * the workbook feature (src/workbook/darkmode.ts), and the chart chunk reads the resolved
 * scheme when it loads.
 */
import { ACCENT_VARS, accentCssVars, effectiveAccent } from './accent'
import { type ColorSchemeSetting, getUiSettings, onUiSettings, setUiSettings } from './ui-settings'

export type { ColorSchemeSetting } from './ui-settings'
export type ThemeVariant = 'blackout' | 'paper' | 'stealth' | 'terminal'

export function colorSchemeSetting(): ColorSchemeSetting {
  return getUiSettings().theme
}

export function systemPrefersDark(): boolean {
  return typeof window !== 'undefined' && typeof window.matchMedia === 'function' && window.matchMedia('(prefers-color-scheme: dark)').matches
}

/** The scheme in effect now: always light or dark (Blackout is dark, Paper is light). */
export function resolvedColorScheme(setting = colorSchemeSetting()): 'light' | 'dark' {
  if (setting === 'system') return systemPrefersDark() ? 'dark' : 'light'
  if (setting === 'blackout' || setting === 'stealth' || setting === 'terminal') return 'dark'
  if (setting === 'paper') return 'light'
  return setting
}

/** The variant on top of the resolved scheme, or null for the standard light/dark look. */
export function themeVariant(setting = colorSchemeSetting()): ThemeVariant | null {
  return setting === 'blackout' || setting === 'paper' || setting === 'stealth' || setting === 'terminal' ? setting : null
}

/** What the cells are drawn on: Excel's dark mode keeps them white, so plain Dark does too unless Settings asks for a dark sheet. */
export function sheetColorScheme(): 'light' | 'dark' {
  return resolvedColorScheme() === 'dark' && (themeVariant() !== null || getUiSettings().darkSheet) ? 'dark' : 'light'
}

export function setColorSchemeSetting(setting: ColorSchemeSetting): void {
  setUiSettings({ theme: setting })
}

/**
 * A Dark mode switch: on turns to the dark look used last (Dark, Blackout, Stealth or
 * Terminal), off to the light one (Light or Paper), so the switch never loses a chosen theme.
 */
export function setDarkMode(on: boolean): void {
  const settings = getUiSettings()
  setUiSettings({ theme: on ? settings.darkTheme : settings.lightTheme })
}

/** Puts the resolved scheme and variant on <html> so CSS can follow them. */
export function applyDocumentScheme(): 'light' | 'dark' {
  const scheme = resolvedColorScheme()
  const variant = themeVariant()
  if (typeof document !== 'undefined') {
    const root = document.documentElement
    root.dataset.theme = scheme
    if (variant) root.dataset.variant = variant
    else delete root.dataset.variant
    root.style.colorScheme = scheme
    // The accent picked in Customise overrides the theme's own accent variables.
    const accent = effectiveAccent(getUiSettings().accent, variant, scheme)
    for (const name of ACCENT_VARS) root.style.removeProperty(name)
    if (accent) for (const [name, value] of Object.entries(accentCssVars(accent, scheme))) root.style.setProperty(name, value)
    syncThemeColor(scheme)
  }
  return scheme
}

/** The browser's own bars (Android Chrome, an installed app's title bar) take the theme's surface colour. */
function syncThemeColor(scheme: 'light' | 'dark'): void {
  const meta = document.querySelector<HTMLMetaElement>('meta[name="theme-color"]')
  if (!meta || typeof getComputedStyle !== 'function') return
  const surface = getComputedStyle(document.documentElement).getPropertyValue('--sa-surface').trim()
  meta.content = surface || (scheme === 'dark' ? '#26282c' : '#f7f8fa')
  // iOS standalone: a dark status bar style over dark themes.
  document.querySelector<HTMLMetaElement>('meta[name="apple-mobile-web-app-status-bar-style"]')?.setAttribute('content', scheme === 'dark' ? 'black' : 'default')
}

// The page follows a changed setting even before the grid (and src/workbook/darkmode.ts) has loaded.
onUiSettings((next, previous) => {
  if (next.theme !== previous.theme || next.accent !== previous.accent) applyDocumentScheme()
})

/** Called when the setting, the accent colour or (for "system") the OS preference changes. */
export function onColorSchemeChange(listener: () => void): () => void {
  const offSettings = onUiSettings((next, previous) => {
    if (next.theme !== previous.theme || next.accent !== previous.accent) listener()
  })
  const media = typeof window !== 'undefined' && typeof window.matchMedia === 'function' ? window.matchMedia('(prefers-color-scheme: dark)') : null
  const onMedia = () => {
    if (colorSchemeSetting() === 'system') {
      applyDocumentScheme()
      listener()
    }
  }
  media?.addEventListener('change', onMedia)
  return () => {
    offSettings()
    media?.removeEventListener('change', onMedia)
  }
}
