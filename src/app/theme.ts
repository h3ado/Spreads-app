/**
 * The app's colour scheme: light, dark, following the operating system, or one of two
 * variants: Blackout (true black, a dark scheme) and Paper (warm e-ink paper, a light
 * scheme). Stored with the other UI preferences (src/app/ui-settings.ts).
 *
 * Applied to the page as `data-theme` (always 'light' or 'dark', so everything keyed on
 * dark mode keeps working) plus `data-variant` ('blackout' | 'paper', absent otherwise) on
 * <html>; the app's CSS variables switch on them. Univer and the charts are switched by
 * the workbook feature (src/workbook/darkmode.ts), and the chart chunk reads the resolved
 * scheme when it loads.
 */
import { type ColorSchemeSetting, getUiSettings, onUiSettings, setUiSettings } from './ui-settings'

export type { ColorSchemeSetting } from './ui-settings'
export type ThemeVariant = 'blackout' | 'paper'

export function colorSchemeSetting(): ColorSchemeSetting {
  return getUiSettings().theme
}

export function systemPrefersDark(): boolean {
  return typeof window !== 'undefined' && typeof window.matchMedia === 'function' && window.matchMedia('(prefers-color-scheme: dark)').matches
}

/** The scheme in effect now: always light or dark (Blackout is dark, Paper is light). */
export function resolvedColorScheme(setting = colorSchemeSetting()): 'light' | 'dark' {
  if (setting === 'system') return systemPrefersDark() ? 'dark' : 'light'
  if (setting === 'blackout') return 'dark'
  if (setting === 'paper') return 'light'
  return setting
}

/** The variant on top of the resolved scheme, or null for the standard light/dark look. */
export function themeVariant(setting = colorSchemeSetting()): ThemeVariant | null {
  return setting === 'blackout' || setting === 'paper' ? setting : null
}

export function setColorSchemeSetting(setting: ColorSchemeSetting): void {
  setUiSettings({ theme: setting })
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
  }
  return scheme
}

// The page follows a changed setting even before the grid (and src/workbook/darkmode.ts) has loaded.
onUiSettings((next, previous) => {
  if (next.theme !== previous.theme) applyDocumentScheme()
})

/** Called when the setting or (for "system") the OS preference changes. */
export function onColorSchemeChange(listener: () => void): () => void {
  const offSettings = onUiSettings((next, previous) => {
    if (next.theme !== previous.theme) listener()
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
