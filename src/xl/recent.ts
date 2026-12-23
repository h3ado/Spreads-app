/**
 * Formulas › Recently Used: the last ten functions inserted from the ribbon or the function
 * dialog, newest first, kept on this device. Before any were used it offers Excel's starting list.
 */
export const RECENT_MAX = 10
export const RECENT_DEFAULT: readonly string[] = ['SUM', 'AVERAGE', 'IF', 'COUNT', 'MAX', 'MIN', 'VLOOKUP', 'SUMIF', 'XLOOKUP', 'TODAY']
const KEY = 'spreads.recentFunctions'

/** `list` with `name` moved (or added) to the front, capped. */
export function withRecent(list: readonly string[], name: string, max = RECENT_MAX): string[] {
  const clean = name.trim().toUpperCase()
  if (!/^[A-Z_][A-Z0-9._]*$/.test(clean)) return [...list].slice(0, max)
  return [clean, ...list.filter((item) => item !== clean)].slice(0, max)
}

export function readRecent(storage: Pick<Storage, 'getItem'> | null = typeof localStorage === 'undefined' ? null : localStorage): string[] {
  try {
    const raw = JSON.parse(storage?.getItem(KEY) ?? 'null') as unknown
    if (Array.isArray(raw)) {
      const names = raw.filter((item): item is string => typeof item === 'string' && /^[A-Z_][A-Z0-9._]*$/.test(item)).slice(0, RECENT_MAX)
      if (names.length) return names
    }
  } catch {
    // A damaged entry only loses the list.
  }
  return [...RECENT_DEFAULT]
}

export function writeRecent(list: readonly string[], storage: Pick<Storage, 'setItem'> | null = typeof localStorage === 'undefined' ? null : localStorage): void {
  try {
    storage?.setItem(KEY, JSON.stringify(list.slice(0, RECENT_MAX)))
  } catch {
    // Private mode or a full store: the list lasts for this session only.
  }
}
