/**
 * When each document was last opened on this device, for "Show changes since I
 * last opened". Kept in localStorage: the previous and the current opening.
 */
const LAST_OPENED_KEY = 'spreadsheet.history.lastOpened'

/** When this document was last opened before now (index.ts records it on each load). */
export function previousOpen(docKey: string): number | null {
  try {
    const all = JSON.parse(globalThis.localStorage?.getItem(LAST_OPENED_KEY) ?? '{}') as Record<string, { previous?: number }>
    return all[docKey]?.previous ?? null
  } catch {
    return null
  }
}

export function recordOpen(docKey: string, now = Date.now()): void {
  try {
    const all = JSON.parse(globalThis.localStorage?.getItem(LAST_OPENED_KEY) ?? '{}') as Record<string, { previous?: number; current?: number }>
    const entry = all[docKey] ?? {}
    // Several loads within a minute (reconnects, resyncs) are one opening.
    if (entry.current && now - entry.current < 60_000) return
    all[docKey] = { previous: entry.current, current: now }
    const keys = Object.keys(all)
    if (keys.length > 200) for (const key of keys.slice(0, keys.length - 200)) delete all[key]
    globalThis.localStorage?.setItem(LAST_OPENED_KEY, JSON.stringify(all))
  } catch {
    // Storage full or blocked: "since I last opened" is then unavailable.
  }
}
