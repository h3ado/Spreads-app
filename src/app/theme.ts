/**
 * The app's colour scheme: light, dark, or following the operating system,
 * kept in localStorage. Applied to the page as `data-theme` on <html> (the
 * app's CSS variables switch on it); Univer and the charts are switched by
 * the workbook feature (src/workbook/darkmode.ts), and the chart chunk reads
 * the resolved scheme when it loads.
 */
export type ColorSchemeSetting = 'system' | 'light' | 'dark'

const KEY = 'spreadsheet.colorScheme'
const listeners = new Set<() => void>()

export function colorSchemeSetting(): ColorSchemeSetting {
  const stored = globalThis.localStorage?.getItem(KEY)
  return stored === 'light' || stored === 'dark' || stored === 'system' ? stored : 'system'
}

export function systemPrefersDark(): boolean {
  return typeof window !== 'undefined' && typeof window.matchMedia === 'function' && window.matchMedia('(prefers-color-scheme: dark)').matches
}

/** The scheme in effect now. */
export function resolvedColorScheme(setting = colorSchemeSetting()): 'light' | 'dark' {
  return setting === 'system' ? (systemPrefersDark() ? 'dark' : 'light') : setting
}

export function setColorSchemeSetting(setting: ColorSchemeSetting): void {
  globalThis.localStorage?.setItem(KEY, setting)
  applyDocumentScheme()
  for (const listener of [...listeners]) listener()
}

/** Puts the resolved scheme on <html> so CSS can follow it. */
export function applyDocumentScheme(): 'light' | 'dark' {
  const scheme = resolvedColorScheme()
  if (typeof document !== 'undefined') {
    document.documentElement.dataset.theme = scheme
    document.documentElement.style.colorScheme = scheme
  }
  return scheme
}

/** Called when the setting or (for "system") the OS preference changes. */
export function onColorSchemeChange(listener: () => void): () => void {
  listeners.add(listener)
  const media = typeof window !== 'undefined' && typeof window.matchMedia === 'function' ? window.matchMedia('(prefers-color-scheme: dark)') : null
  const onMedia = () => {
    if (colorSchemeSetting() === 'system') {
      applyDocumentScheme()
      listener()
    }
  }
  media?.addEventListener('change', onMedia)
  return () => {
    listeners.delete(listener)
    media?.removeEventListener('change', onMedia)
  }
}
