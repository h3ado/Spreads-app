/**
 * A tiny IndexedDB wrapper: one database, a few object stores, promise-based
 * get/put/delete/list. Used for autosave, version history, saved templates and the
 * Home page's recent files and Spreads folder (web).
 */

const DB_NAME = 'spreadsheet-workbooks'
// Version 2 (2026-12-21) added the `home` store. Upgrades only ever add stores that are missing.
const DB_VERSION = 2

export const STORES = {
  /** Saved versions of documents: { id, docKey, ... } (index: docKey). */
  versions: 'versions',
  /** The current autosave per document key, for crash recovery: { docKey, ... }. */
  recovery: 'recovery',
  /** Templates the user saved: { id, ... }. */
  templates: 'templates',
  /**
   * The Home page in the browser (src/app/home/web-store.ts): `{ key: 'recent', items }` (recent
   * files' FileSystemFileHandles, or names only where the browser has none) and `{ key: 'folder', handle }`.
   */
  home: 'home',
} as const

export type StoreName = (typeof STORES)[keyof typeof STORES]

let opening: Promise<IDBDatabase> | null = null

export function idbAvailable(): boolean {
  return typeof indexedDB !== 'undefined'
}

function open(): Promise<IDBDatabase> {
  opening ??= new Promise<IDBDatabase>((resolve, reject) => {
    if (!idbAvailable()) return reject(new Error('This browser has no IndexedDB storage.'))
    const request = indexedDB.open(DB_NAME, DB_VERSION)
    request.onupgradeneeded = () => {
      const db = request.result
      if (!db.objectStoreNames.contains(STORES.versions)) db.createObjectStore(STORES.versions, { keyPath: 'id' }).createIndex('docKey', 'docKey')
      if (!db.objectStoreNames.contains(STORES.recovery)) db.createObjectStore(STORES.recovery, { keyPath: 'docKey' })
      if (!db.objectStoreNames.contains(STORES.templates)) db.createObjectStore(STORES.templates, { keyPath: 'id' })
      if (!db.objectStoreNames.contains(STORES.home)) db.createObjectStore(STORES.home, { keyPath: 'key' })
    }
    request.onsuccess = () => {
      const db = request.result
      // A newer version opened in another tab: let it upgrade, and open again on the next call.
      db.onversionchange = () => {
        db.close()
        opening = null
      }
      resolve(db)
    }
    request.onerror = () => {
      opening = null
      reject(request.error ?? new Error('Could not open browser storage.'))
    }
  })
  return opening
}

function run<T>(store: StoreName, mode: IDBTransactionMode, action: (s: IDBObjectStore) => IDBRequest<T>): Promise<T> {
  return open().then((db) => new Promise<T>((resolve, reject) => {
    const tx = db.transaction(store, mode)
    const request = action(tx.objectStore(store))
    tx.oncomplete = () => resolve(request.result)
    tx.onerror = () => reject(tx.error ?? request.error ?? new Error('Browser storage failed.'))
    tx.onabort = () => reject(tx.error ?? new Error('Browser storage was full or unavailable.'))
  }))
}

export function idbGet<T>(store: StoreName, key: IDBValidKey): Promise<T | undefined> {
  return run<T | undefined>(store, 'readonly', (s) => s.get(key) as IDBRequest<T | undefined>)
}

export function idbPut<T>(store: StoreName, value: T): Promise<IDBValidKey> {
  return run(store, 'readwrite', (s) => s.put(value))
}

export function idbDelete(store: StoreName, key: IDBValidKey): Promise<undefined> {
  return run(store, 'readwrite', (s) => s.delete(key))
}

export function idbAll<T>(store: StoreName, index?: { name: string; value: IDBValidKey }): Promise<T[]> {
  return run<T[]>(store, 'readonly', (s) => (index ? s.index(index.name).getAll(index.value) : s.getAll()) as IDBRequest<T[]>)
}
