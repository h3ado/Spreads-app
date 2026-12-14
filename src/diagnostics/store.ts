/**
 * Where the error log lives: its own small IndexedDB database (not the workbooks' one),
 * opened on the first write, capped at MAX_ENTRIES entries and about MAX_BYTES (oldest
 * dropped first). `memoryStore` is the same thing in memory, for tests and for browsers
 * without IndexedDB.
 */
import type { LogEntry } from './log'

export const MAX_ENTRIES = 500
export const MAX_BYTES = 1024 * 1024
/** The cap is checked on the first write and then every this many writes. */
const TRIM_EVERY = 25

export interface LogStore {
  add(entry: LogEntry): Promise<number>
  put(entry: LogEntry): Promise<void>
  all(): Promise<LogEntry[]>
  clear(): Promise<void>
}

/** Rough size of an entry as stored. */
export function entrySize(entry: LogEntry): number {
  return 64 + (entry.message?.length ?? 0) + (entry.stack?.length ?? 0) + (entry.context?.length ?? 0) + (entry.version?.length ?? 0)
}

/** Ids to delete so that what remains fits the caps. `entries` oldest first; the newest are kept. */
export function idsToDrop(entries: readonly LogEntry[], maxEntries = MAX_ENTRIES, maxBytes = MAX_BYTES): number[] {
  let bytes = 0
  let keep = 0
  for (let i = entries.length - 1; i >= 0; i--) {
    const size = entrySize(entries[i])
    if (keep >= maxEntries || bytes + size > maxBytes) break
    bytes += size
    keep++
  }
  return entries.slice(0, entries.length - keep).map((e) => e.id).filter((id): id is number => typeof id === 'number')
}

export function memoryStore(maxEntries = MAX_ENTRIES, maxBytes = MAX_BYTES): LogStore {
  let next = 1
  let rows: LogEntry[] = []
  return {
    async add(entry) {
      const id = next++
      rows.push({ ...entry, id })
      const drop = new Set(idsToDrop(rows, maxEntries, maxBytes))
      if (drop.size) rows = rows.filter((r) => !drop.has(r.id!))
      return id
    },
    async put(entry) {
      const at = rows.findIndex((r) => r.id === entry.id)
      if (at >= 0) rows[at] = { ...entry }
    },
    async all() {
      return rows.map((r) => ({ ...r }))
    },
    async clear() {
      rows = []
    },
  }
}

const DB_NAME = 'spreadsheet-diagnostics'
const STORE = 'errors'

export function indexedDbStore(maxEntries = MAX_ENTRIES, maxBytes = MAX_BYTES): LogStore | null {
  if (typeof indexedDB === 'undefined') return null
  let opening: Promise<IDBDatabase> | null = null
  let writes = 0
  const open = () => opening ??= new Promise<IDBDatabase>((resolve, reject) => {
    const request = indexedDB.open(DB_NAME, 1)
    request.onupgradeneeded = () => {
      if (!request.result.objectStoreNames.contains(STORE)) request.result.createObjectStore(STORE, { keyPath: 'id', autoIncrement: true })
    }
    request.onsuccess = () => resolve(request.result)
    request.onerror = () => {
      opening = null
      reject(request.error)
    }
  })
  const run = <T,>(mode: IDBTransactionMode, action: (store: IDBObjectStore) => IDBRequest<T> | void): Promise<T> => open().then((db) => new Promise<T>((resolve, reject) => {
    const tx = db.transaction(STORE, mode)
    const request = action(tx.objectStore(STORE))
    tx.oncomplete = () => resolve(request ? request.result : (undefined as T))
    tx.onerror = () => reject(tx.error)
    tx.onabort = () => reject(tx.error)
  }))
  const all = () => run<LogEntry[]>('readonly', (s) => s.getAll() as IDBRequest<LogEntry[]>)
  const trim = async () => {
    const drop = idsToDrop(await all(), maxEntries, maxBytes)
    if (drop.length) await run('readwrite', (s) => { for (const id of drop) s.delete(id) })
  }
  return {
    async add(entry) {
      const { id: _id, ...row } = entry
      const id = await run<IDBValidKey>('readwrite', (s) => s.add(row))
      if (writes++ % TRIM_EVERY === 0) await trim()
      return Number(id)
    },
    async put(entry) {
      if (typeof entry.id !== 'number') return
      await run('readwrite', (s) => s.put({ ...entry }))
    },
    all,
    async clear() {
      await run('readwrite', (s) => s.clear())
    },
  }
}
