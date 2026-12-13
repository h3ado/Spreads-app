/**
 * Accessibility settings, kept per browser in localStorage (they are about the
 * person using the app, not the workbook). Both default to on.
 */

export interface A11ySettings {
  /** Say the active cell's address, value and formula through the grid's live region. */
  announceCells: boolean
  /** Show "Accessibility: Good to go / Investigate" in the status bar (checks run in the background). */
  statusBar: boolean
}

const KEY = 'sa.a11y.settings'
const DEFAULTS: A11ySettings = { announceCells: true, statusBar: true }
const listeners = new Set<(settings: A11ySettings) => void>()

export function readSettings(): A11ySettings {
  try {
    const raw = typeof localStorage === 'undefined' ? null : localStorage.getItem(KEY)
    return raw ? { ...DEFAULTS, ...(JSON.parse(raw) as Partial<A11ySettings>) } : { ...DEFAULTS }
  } catch {
    return { ...DEFAULTS }
  }
}

export function writeSettings(patch: Partial<A11ySettings>): A11ySettings {
  const next = { ...readSettings(), ...patch }
  try {
    localStorage.setItem(KEY, JSON.stringify(next))
  } catch {
    // Private mode or storage full: the change still applies until reload.
  }
  for (const listener of [...listeners]) listener(next)
  return next
}

export function onSettings(listener: (settings: A11ySettings) => void): () => void {
  listeners.add(listener)
  return () => listeners.delete(listener)
}
