/**
 * The Home page in the browser: recent files and the Spreads folder, kept in IndexedDB
 * (src/workbook/idb.ts store `home`).
 *
 * - Recent: `{ key: 'recent', items }`, newest first, at most 20. Where the browser has the File
 *   System Access API (Chrome, Edge) each item keeps its FileSystemFileHandle, so Home can show
 *   the file's modified time and size (once the browser allows reading it) and reopen it. Other
 *   browsers (Safari, Firefox) give the page only a copy of a picked file, so only its name is
 *   remembered and Home says the browser cannot reopen it by itself.
 * - Spreads folder: `{ key: 'folder', handle }`, a FileSystemDirectoryHandle from
 *   showDirectoryPicker. The browser forgets the permission between visits: reading it again
 *   needs a click ("Allow again", requestPermission).
 *
 * Loaded with the Home page (lazy), and by the shell after an open or a save (dynamic import).
 */
import { idbDelete, idbGet, idbPut, STORES } from '../../workbook/idb'
import { OPEN_EXTENSIONS, type OpenedFile } from '../files'
import { extensionOf, type HomeEntry } from './model'
import { walkFolder, type WalkDir } from './walk'

const MAX_RECENT = 20

type Permission = 'granted' | 'denied' | 'prompt'

/** The permission calls of file handles (not in the DOM typings). */
interface PermissionHandle {
  queryPermission?(descriptor: { mode: 'read' | 'readwrite' }): Promise<Permission>
  requestPermission?(descriptor: { mode: 'read' | 'readwrite' }): Promise<Permission>
}

interface StoredRecent {
  id: string
  name: string
  /** Missing where the browser has no file handles (name only). */
  handle?: FileSystemFileHandle
  at: number
}

interface RecentRecord {
  key: 'recent'
  items: StoredRecent[]
}

interface FolderRecord {
  key: 'folder'
  handle: FileSystemDirectoryHandle
}

/** Whether this browser can keep files and folders to reopen them later (File System Access API). */
export function webFileAccess(): boolean {
  return typeof window !== 'undefined' && typeof window.showOpenFilePicker === 'function'
}

/** Whether this browser can pick a folder. */
export function webFolderAccess(): boolean {
  return typeof window !== 'undefined' && typeof window.showDirectoryPicker === 'function'
}

async function readRecent(): Promise<StoredRecent[]> {
  try {
    const record = await idbGet<RecentRecord>(STORES.home, 'recent')
    return Array.isArray(record?.items) ? record.items.filter((i) => i && typeof i.name === 'string' && typeof i.id === 'string') : []
  } catch {
    return []
  }
}

async function writeRecent(items: StoredRecent[]): Promise<void> {
  await idbPut<RecentRecord>(STORES.home, { key: 'recent', items: items.slice(0, MAX_RECENT) })
}

async function sameEntry(a: FileSystemFileHandle | undefined, b: FileSystemFileHandle | undefined): Promise<boolean> {
  if (!a || !b) return false
  try {
    return await a.isSameEntry(b)
  } catch {
    return false
  }
}

/** Adds a file the user opened or saved to the top of the recent list (by handle, or by name where the browser has none). */
export async function rememberWebRecent(name: string, handle: FileSystemFileHandle | null): Promise<void> {
  if (!OPEN_EXTENSIONS.includes(`.${extensionOf(name)}`)) return
  try {
    const items = await readRecent()
    const kept: StoredRecent[] = []
    for (const item of items) {
      const duplicate = handle ? await sameEntry(item.handle, handle) : !item.handle && item.name === name
      if (!duplicate) kept.push(item)
    }
    const id = `${Date.now().toString(36)}${Math.random().toString(36).slice(2, 8)}`
    await writeRecent([{ id, name, ...(handle ? { handle } : {}), at: Date.now() }, ...kept])
  } catch {
    // No browser storage (private mode): no recent list.
  }
}

/** Removes one entry from the recent list (the file is untouched). */
export async function forgetWebRecent(id: string): Promise<void> {
  const items = await readRecent()
  await writeRecent(items.filter((i) => i.id !== id))
}

/** The Spreads folder's handle, if one was chosen. */
export async function webFolderHandle(): Promise<FileSystemDirectoryHandle | null> {
  try {
    const record = await idbGet<FolderRecord>(STORES.home, 'folder')
    return record?.handle && record.handle.kind === 'directory' ? record.handle : null
  } catch {
    return null
  }
}

/** Shows the browser's folder picker and keeps the folder. Null if cancelled or not supported. */
export async function chooseWebFolder(): Promise<FileSystemDirectoryHandle | null> {
  if (!window.showDirectoryPicker) return null
  try {
    const current = await webFolderHandle()
    // `id` and `startIn` are newer than the DOM typings.
    const options = { id: 'spreads-folder', mode: 'read', startIn: current ?? 'documents' }
    const handle = await (window.showDirectoryPicker as (options: unknown) => Promise<FileSystemDirectoryHandle>)(options)
    await idbPut<FolderRecord>(STORES.home, { key: 'folder', handle })
    return handle
  } catch (error) {
    if (error instanceof DOMException && error.name === 'AbortError') return null
    throw error
  }
}

/** Forgets the Spreads folder (the folder itself is untouched). */
export async function forgetWebFolder(): Promise<void> {
  await idbDelete(STORES.home, 'folder')
}

async function permission(handle: PermissionHandle, ask: boolean): Promise<Permission> {
  try {
    let state = (await handle.queryPermission?.({ mode: 'read' })) ?? 'granted'
    if (state === 'prompt' && ask) state = (await handle.requestPermission?.({ mode: 'read' })) ?? 'denied'
    return state
  } catch {
    return 'denied'
  }
}

/** Asks the browser again for the Spreads folder (must run in a click). True once allowed. */
export async function allowWebFolder(): Promise<boolean> {
  const handle = await webFolderHandle()
  return !!handle && (await permission(handle as unknown as PermissionHandle, true)) === 'granted'
}

export interface WebHome {
  recent: HomeEntry[]
  folder: { name: string; permission: Permission } | null
  folderFiles: HomeEntry[]
  error?: 'missing' | 'denied' | 'failed'
  note?: string
  /** File handles by entry key, for opening. */
  handles: Map<string, FileSystemFileHandle>
  /** Recent ids by entry key, for "Remove from list". */
  recentIds: Map<string, string>
}

const isNamed = (error: unknown, name: string) => (error as { name?: string } | null)?.name === name

/** Reads the recent list and the Spreads folder for the Home page. Never asks the user anything. */
export async function loadWebHome(recursive: boolean): Promise<WebHome> {
  const handles = new Map<string, FileSystemFileHandle>()
  const recentIds = new Map<string, string>()
  const folderHandle = await webFolderHandle()
  const folderPermission = folderHandle ? await permission(folderHandle as unknown as PermissionHandle, false) : null
  const result: WebHome = { recent: [], folder: folderHandle ? { name: folderHandle.name, permission: folderPermission ?? 'prompt' } : null, folderFiles: [], handles, recentIds }

  if (folderHandle && folderPermission === 'granted') {
    try {
      const listed = await walkFolder(folderHandle as unknown as WalkDir, { recursive, extensions: OPEN_EXTENSIONS })
      for (const file of listed.files) {
        const key = `folder:${file.path.join('/')}`
        handles.set(key, file.handle as unknown as FileSystemFileHandle)
        result.folderFiles.push({ key, name: file.name, ext: file.ext, folder: [folderHandle.name, ...file.path.slice(0, -1)].join('/'), modified: file.modified, size: file.size, exists: true, canOpen: true, recent: false, inFolder: true })
      }
      if (listed.truncated) result.note = 'Showing the first 2,000 workbooks.'
      else if (listed.timedOut) result.note = 'The folder is large: showing what was found in 2 seconds.'
    } catch (error) {
      result.error = isNamed(error, 'NotFoundError') ? 'missing' : isNamed(error, 'NotAllowedError') || isNamed(error, 'SecurityError') ? 'denied' : 'failed'
    }
  }

  for (const [i, item] of (await readRecent()).entries()) {
    const ext = extensionOf(item.name)
    if (!item.handle) {
      const key = `name:${i}:${item.name}`
      recentIds.set(key, item.id)
      result.recent.push({ key, name: item.name, ext, folder: '', modified: null, size: null, exists: true, canOpen: false, recent: true, inFolder: false })
      continue
    }
    // The same file as one in the Spreads folder gets the same key, so All shows it once.
    let key = `recent:${item.id}`
    let folder = ''
    if (folderHandle && folderPermission === 'granted') {
      try {
        const path = await folderHandle.resolve(item.handle)
        if (path) {
          key = `folder:${path.join('/')}`
          folder = [folderHandle.name, ...path.slice(0, -1)].join('/')
        }
      } catch {
        // Not comparable: listed on its own.
      }
    }
    let modified: number | null = null
    let size: number | null = null
    let exists = true
    if ((await permission(item.handle as unknown as PermissionHandle, false)) === 'granted') {
      try {
        const file = await item.handle.getFile()
        modified = file.lastModified
        size = file.size
      } catch (error) {
        if (isNamed(error, 'NotFoundError')) exists = false
      }
    }
    handles.set(key, item.handle)
    recentIds.set(key, item.id)
    result.recent.push({ key, name: item.name, ext, folder, modified, size, exists, canOpen: exists, recent: true, inFolder: false })
  }
  return result
}

/** Reads a listed file for opening (asks the browser for permission first when it needs to; call it from a click). */
export async function readWebEntry(handle: FileSystemFileHandle): Promise<OpenedFile | null> {
  if ((await permission(handle as unknown as PermissionHandle, true)) !== 'granted') return null
  const file = await handle.getFile()
  return { name: file.name, bytes: new Uint8Array(await file.arrayBuffer()), ref: { kind: 'web', handle } }
}
