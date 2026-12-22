/**
 * The quick access toolbar: which commands sit on the title bar, as in Excel (Home, Save, Undo,
 * Redo, then "…" for the rest). Kept per browser in localStorage; every command stays reachable
 * from the "…" menu whether it is on the bar or not.
 */
export const QUICK_ACCESS_IDS = ['home', 'new', 'template', 'open', 'save', 'saveAs', 'undo', 'redo', 'share', 'openShared', 'history', 'print', 'export'] as const
export type QuickAccessId = typeof QUICK_ACCESS_IDS[number]

export const QUICK_ACCESS_DEFAULT: readonly QuickAccessId[] = ['home', 'save', 'undo', 'redo']
const KEY = 'spreads.quickAccess'

const listeners = new Set<() => void>()
let cached: readonly QuickAccessId[] | null = null

function read(): readonly QuickAccessId[] {
  try {
    const stored: unknown = JSON.parse(localStorage.getItem(KEY) ?? 'null')
    if (Array.isArray(stored)) return QUICK_ACCESS_IDS.filter((id) => stored.includes(id))
  } catch {
    // Not kept, or not ours: the default.
  }
  return QUICK_ACCESS_DEFAULT
}

/** The pinned commands, in bar order. The same array until it changes (for useSyncExternalStore). */
export function getQuickAccess(): readonly QuickAccessId[] {
  return (cached ??= read())
}

export function setQuickAccess(ids: readonly QuickAccessId[]): void {
  cached = QUICK_ACCESS_IDS.filter((id) => ids.includes(id))
  try {
    localStorage.setItem(KEY, JSON.stringify(cached))
  } catch {
    // Kept for this visit only.
  }
  listeners.forEach((listener) => listener())
}

export function toggleQuickAccess(id: QuickAccessId): void {
  const now = getQuickAccess()
  setQuickAccess(now.includes(id) ? now.filter((other) => other !== id) : [...now, id])
}

export function subscribeQuickAccess(listener: () => void): () => void {
  listeners.add(listener)
  return () => listeners.delete(listener)
}
