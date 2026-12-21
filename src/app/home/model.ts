/**
 * The Home page's lists, as pure functions (tests/app/home-model.test.ts): the entries of the
 * recent list and the Spreads folder merged per tab with duplicates removed, searched by name,
 * sorted by last modified or name; the colour and label of each file type; dates and sizes.
 */
import type { IconTone } from '../bar-icons'

export type HomeTab = 'recent' | 'folder' | 'all'
export type HomeSort = 'modified' | 'name'

/** One file in a Home list. `key` is the same for the same file in both lists (a path, or a place in the folder). */
export interface HomeEntry {
  key: string
  name: string
  /** Lower case, no dot. */
  ext: string
  /** Where it is, for display ('' when unknown). */
  folder: string
  modified: number | null
  size: number | null
  /** False for a recent file that is gone (shown greyed, with "Remove from list"). */
  exists: boolean
  /** Whether the app can open it from here (a browser without file handles only remembers names). */
  canOpen: boolean
  /** In the recent list (can be removed from it). */
  recent: boolean
  /** In the Spreads folder. */
  inFolder: boolean
}

/** One list for a tab: Recent, the Spreads folder, or both with each file once (the recent entry's details win where both have it). */
export function entriesFor(tab: HomeTab, recent: readonly HomeEntry[], folder: readonly HomeEntry[]): HomeEntry[] {
  if (tab === 'recent') return recent.map((e) => ({ ...e, recent: true, inFolder: e.inFolder || folder.some((f) => f.key === e.key) }))
  if (tab === 'folder') return folder.map((e) => ({ ...e, inFolder: true, recent: e.recent || recent.some((r) => r.key === e.key) }))
  const byKey = new Map<string, HomeEntry>()
  for (const e of recent) if (!byKey.has(e.key)) byKey.set(e.key, { ...e, recent: true })
  for (const e of folder) {
    const seen = byKey.get(e.key)
    if (seen) byKey.set(e.key, { ...seen, inFolder: true, exists: seen.exists || e.exists, canOpen: seen.canOpen || e.canOpen, modified: seen.modified ?? e.modified, size: seen.size ?? e.size, folder: seen.folder || e.folder })
    else byKey.set(e.key, { ...e, inFolder: true })
  }
  return [...byKey.values()]
}

/** Folds case and accents, so "resume" finds "Résumé". */
const fold = (text: string) => text.normalize('NFD').replace(/\p{M}/gu, '').toLocaleLowerCase()

/** Entries whose name has every word of the query (any order, any case). */
export function searchEntries(entries: readonly HomeEntry[], query: string): HomeEntry[] {
  const words = fold(query).split(/\s+/).filter(Boolean)
  if (!words.length) return [...entries]
  return entries.filter((e) => {
    const name = fold(e.name)
    return words.every((w) => name.includes(w))
  })
}

/**
 * Sorted for display. By last modified: newest first, files with no date (gone, or not readable
 * yet) after them in the order given (the recent list's order). By name: natural order (2 before 10).
 */
export function sortEntries(entries: readonly HomeEntry[], by: HomeSort): HomeEntry[] {
  const indexed = entries.map((e, i) => [e, i] as const)
  const collator = new Intl.Collator(undefined, { numeric: true, sensitivity: 'base' })
  indexed.sort(([a, ai], [b, bi]) => {
    if (by === 'name') return collator.compare(a.name, b.name) || ai - bi
    if (a.modified === null || b.modified === null) return a.modified === b.modified ? ai - bi : a.modified === null ? 1 : -1
    return b.modified - a.modified || ai - bi
  })
  return indexed.map(([e]) => e)
}

/** The list a Home tab shows. */
export function visibleEntries(tab: HomeTab, recent: readonly HomeEntry[], folder: readonly HomeEntry[], query: string, sort: HomeSort): HomeEntry[] {
  return sortEntries(searchEntries(entriesFor(tab, recent, folder), query), sort)
}

/** Lower-case extension of a file name, without the dot ('' when none). */
export function extensionOf(name: string): string {
  const dot = name.lastIndexOf('.')
  return dot > 0 ? name.slice(dot + 1).toLowerCase() : ''
}

/** The colour of a file's icon, by type: Spreads blue, Excel green, text tables teal, OpenDocument orange, Parquet purple. */
export function fileTone(ext: string, exists = true): IconTone {
  if (!exists) return 'slate'
  if (ext === 'sheet') return 'blue'
  if (/^xls[xmb]?$/.test(ext)) return 'green'
  if (ext === 'csv' || ext === 'tsv') return 'teal'
  if (ext === 'ods') return 'orange'
  if (ext === 'parquet') return 'purple'
  return 'slate'
}

/** What a file type is called, for screen readers and the tooltip. */
export function fileKind(ext: string): string {
  switch (ext) {
    case 'sheet': return 'Spreads workbook'
    case 'xlsx': case 'xls': case 'xlsb': return 'Excel workbook'
    case 'xlsm': return 'Excel macro-enabled workbook'
    case 'csv': return 'CSV file'
    case 'tsv': return 'Tab-separated file'
    case 'ods': return 'OpenDocument spreadsheet'
    case 'parquet': return 'Parquet file'
    default: return 'File'
  }
}

/** A size as Finder shows it (1 KB = 1,000 bytes). */
export function formatSize(bytes: number | null): string {
  if (bytes === null || !Number.isFinite(bytes) || bytes < 0) return ''
  if (bytes < 1000) return `${bytes} byte${bytes === 1 ? '' : 's'}`
  const units = ['KB', 'MB', 'GB', 'TB']
  let value = bytes / 1000
  let unit = 0
  while (value >= 1000 && unit < units.length - 1) {
    value /= 1000
    unit++
  }
  return `${value >= 100 ? Math.round(value) : Math.round(value * 10) / 10} ${units[unit]}`
}

/** A modified time: "Today, 14:05", "Yesterday, 09:12", or the date (with the year when it is not this year). */
export function formatModified(ms: number | null, now: number = Date.now(), locale?: string): string {
  if (ms === null || !Number.isFinite(ms)) return ''
  const date = new Date(ms)
  const today = new Date(now)
  const startOf = (d: Date) => new Date(d.getFullYear(), d.getMonth(), d.getDate()).getTime()
  const days = Math.round((startOf(today) - startOf(date)) / 86_400_000)
  const time = date.toLocaleTimeString(locale, { hour: '2-digit', minute: '2-digit' })
  if (days === 0) return `Today, ${time}`
  if (days === 1) return `Yesterday, ${time}`
  return date.toLocaleDateString(locale, { day: 'numeric', month: 'short', ...(date.getFullYear() === today.getFullYear() ? {} : { year: 'numeric' }) })
}

/**
 * Folders left out of the Spreads folder's listing: hidden, node_modules, macOS packages.
 * The same rule as the desktop shell's (electron/home.cjs `skipFolder`; a test compares them).
 */
const PACKAGE_EXTENSIONS = new Set([
  'app', 'appex', 'bundle', 'framework', 'plugin', 'kext', 'prefpane', 'qlgenerator', 'mdimporter', 'xpc', 'pkg', 'mpkg',
  'photoslibrary', 'musiclibrary', 'tvlibrary', 'imovielibrary', 'photolibrary', 'aplibrary', 'fcpbundle', 'logicx', 'band',
  'xcodeproj', 'xcworkspace', 'xcarchive', 'playground', 'dsym', 'rtfd', 'pages', 'numbers', 'key', 'sparsebundle', 'sparseimage', 'workflow', 'lproj', 'nib', 'scptd',
])
export function skipFolder(name: string): boolean {
  if (!name || name.startsWith('.') || name === 'node_modules' || name === '__MACOSX') return true
  const dot = name.lastIndexOf('.')
  return dot > 0 && PACKAGE_EXTENSIONS.has(name.slice(dot + 1).toLowerCase())
}

/** Listing limits, the same as the desktop shell's. */
export const LIST_LIMITS = { maxDepth: 3, maxFiles: 2000, timeLimitMs: 2000 } as const

/** The row a key press moves to in a list of `count` rows (Home/End, arrows, page keys); null for other keys. */
export function nextRow(key: string, at: number, count: number, page = 10): number | null {
  if (count <= 0) return null
  switch (key) {
    case 'ArrowDown': return Math.min(count - 1, at + 1)
    case 'ArrowUp': return Math.max(0, at - 1)
    case 'Home': return 0
    case 'End': return count - 1
    case 'PageDown': return Math.min(count - 1, at + page)
    case 'PageUp': return Math.max(0, at - page)
    default: return null
  }
}
