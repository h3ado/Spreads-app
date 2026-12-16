/**
 * Plugins installed "for me": kept in this browser (IndexedDB `spreadsheet-plugins`) and
 * run with every workbook. A count in localStorage lets start-up know, without opening the
 * database or loading the plugin runtime, whether there is anything to run.
 *
 * Manifests are checked again when read (a damaged entry is skipped).
 */
import { type PluginManifest, validateManifest } from './manifest'

export const USER_PLUGINS_COUNT_KEY = 'spreadsheet.plugins.user'
const DB_NAME = 'spreadsheet-plugins'
const STORE = 'plugins'

/**
 * Where an installed plugin came from, shown in the manager: the app's own directory (checked
 * against the bundled index's SHA-256), a file signed by a trusted publisher, or an unverified file.
 */
export type PluginOrigin = { kind: 'directory' } | { kind: 'signed'; publisher: string } | { kind: 'file' }

export interface UserPlugin {
  manifest: PluginManifest
  enabled: boolean
  installedAt: number
  origin?: PluginOrigin
}

function readOrigin(value: unknown): PluginOrigin | undefined {
  if (!value || typeof value !== 'object') return undefined
  const kind = (value as { kind?: unknown }).kind
  if (kind === 'directory' || kind === 'file') return { kind }
  const publisher = (value as { publisher?: unknown }).publisher
  if (kind === 'signed' && typeof publisher === 'string' && publisher.length <= 80 && !/[<>]/.test(publisher)) return { kind, publisher }
  return undefined
}

export interface UserPluginStore {
  list(): Promise<UserPlugin[]>
  put(plugin: UserPlugin): Promise<void>
  remove(id: string): Promise<void>
}

/** Start-up check: whether this browser has per-user plugins (no database access). */
export function hasUserPlugins(): boolean {
  try {
    return Number(globalThis.localStorage?.getItem(USER_PLUGINS_COUNT_KEY) ?? 0) > 0
  } catch {
    return false
  }
}

function noteCount(count: number): void {
  try {
    if (count > 0) globalThis.localStorage?.setItem(USER_PLUGINS_COUNT_KEY, String(count))
    else globalThis.localStorage?.removeItem(USER_PLUGINS_COUNT_KEY)
  } catch {
    // Without storage the runtime still loads when the manager opens.
  }
}

function checked(entries: unknown[]): UserPlugin[] {
  const out: UserPlugin[] = []
  for (const entry of entries) {
    if (!entry || typeof entry !== 'object') continue
    const result = validateManifest((entry as { manifest?: unknown }).manifest)
    if (!result.ok) continue
    const origin = readOrigin((entry as { origin?: unknown }).origin)
    out.push({ manifest: result.manifest, enabled: (entry as { enabled?: unknown }).enabled !== false, installedAt: Number((entry as { installedAt?: unknown }).installedAt) || 0, ...(origin ? { origin } : {}) })
  }
  return out.sort((a, b) => a.installedAt - b.installedAt)
}

export function memoryPluginStore(): UserPluginStore {
  const map = new Map<string, UserPlugin>()
  return {
    async list() {
      return checked([...map.values()])
    },
    async put(plugin) {
      map.set(plugin.manifest.id, structuredClone(plugin))
    },
    async remove(id) {
      map.delete(id)
    },
  }
}

/** The browser's store, or null without IndexedDB. */
export function indexedDbPluginStore(): UserPluginStore | null {
  if (typeof indexedDB === 'undefined') return null
  let opening: Promise<IDBDatabase> | null = null
  const open = () => (opening ??= new Promise<IDBDatabase>((resolve, reject) => {
    const request = indexedDB.open(DB_NAME, 1)
    request.onupgradeneeded = () => {
      if (!request.result.objectStoreNames.contains(STORE)) request.result.createObjectStore(STORE, { keyPath: 'manifest.id' })
    }
    request.onsuccess = () => resolve(request.result)
    request.onerror = () => {
      opening = null
      reject(request.error ?? new Error('Could not open browser storage.'))
    }
  }))
  const run = <T,>(mode: IDBTransactionMode, action: (s: IDBObjectStore) => IDBRequest<T>) => open().then((db) => new Promise<T>((resolve, reject) => {
    const tx = db.transaction(STORE, mode)
    const request = action(tx.objectStore(STORE))
    tx.oncomplete = () => resolve(request.result)
    tx.onerror = () => reject(tx.error ?? request.error ?? new Error('Browser storage failed.'))
    tx.onabort = () => reject(tx.error ?? new Error('Browser storage was full or unavailable.'))
  }))
  const store: UserPluginStore = {
    async list() {
      const all = checked(await run<unknown[]>('readonly', (s) => s.getAll() as IDBRequest<unknown[]>))
      noteCount(all.length)
      return all
    },
    async put(plugin) {
      await run('readwrite', (s) => s.put(plugin))
      noteCount((await store.list()).length)
    },
    async remove(id) {
      await run('readwrite', (s) => s.delete(id))
      noteCount((await store.list()).length)
    },
  }
  return store
}
