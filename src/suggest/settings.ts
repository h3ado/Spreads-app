/**
 * The "Suggestions" switch (View tab): the lightning button beside a selected data
 * block and Flash Fill's automatic preview while typing examples. On by default;
 * kept per browser. Dismissing the button for one workbook is remembered separately
 * (by workbook name), so a dismissed workbook stays quiet after reopening.
 */
const KEY = 'sa.suggestions.enabled'
const DISMISSED_KEY = 'sa.suggestions.dismissed'
const listeners = new Set<() => void>()

/** Stand-in where the browser's storage is unavailable (private modes, tests): kept for the session. */
const memory = new Map<string, string>()
const memoryStorage = { getItem: (key: string) => memory.get(key) ?? null, setItem: (key: string, value: string) => void memory.set(key, value) }

function storage(): Pick<Storage, 'getItem' | 'setItem'> {
  try {
    return typeof localStorage === 'undefined' ? memoryStorage : localStorage
  } catch {
    return memoryStorage
  }
}

export function suggestionsEnabled(): boolean {
  return storage().getItem(KEY) !== 'off'
}

export function setSuggestionsEnabled(on: boolean): void {
  storage().setItem(KEY, on ? 'on' : 'off')
  listeners.forEach((listener) => listener())
}

export function onSuggestionsSetting(listener: () => void): () => void {
  listeners.add(listener)
  return () => listeners.delete(listener)
}

function dismissedList(): string[] {
  try {
    const parsed = JSON.parse(storage().getItem(DISMISSED_KEY) ?? '[]') as unknown
    return Array.isArray(parsed) ? parsed.filter((item): item is string => typeof item === 'string') : []
  } catch {
    return []
  }
}

/** Whether the user dismissed the suggestions button for this workbook. */
export function isDismissed(workbookKey: string): boolean {
  return dismissedList().includes(workbookKey)
}

export function dismissFor(workbookKey: string): void {
  // The most recent 200 workbooks are remembered.
  const list = [workbookKey, ...dismissedList().filter((key) => key !== workbookKey)].slice(0, 200)
  storage().setItem(DISMISSED_KEY, JSON.stringify(list))
  listeners.forEach((listener) => listener())
}
