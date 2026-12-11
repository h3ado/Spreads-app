/**
 * Remembered file handles for linked workbooks (File System Access API), so a
 * later Update Values reads the file again without the picker. Browsers cannot
 * open a path; a handle the user picked once can be read again after the user
 * allows it (Chrome asks once per session). Kept in a small IndexedDB database
 * of its own, keyed by the linked file's name.
 */
const DB = 'spreadsheet-app-links'
const STORE = 'handles'

type ReadableHandle = FileSystemFileHandle & {
  queryPermission?: (options: { mode: 'read' }) => Promise<PermissionState>
  requestPermission?: (options: { mode: 'read' }) => Promise<PermissionState>
}

function open(): Promise<IDBDatabase> {
  return new Promise((resolve, reject) => {
    const request = indexedDB.open(DB, 1)
    request.onupgradeneeded = () => request.result.createObjectStore(STORE)
    request.onsuccess = () => resolve(request.result)
    request.onerror = () => reject(request.error)
  })
}

const available = () => typeof indexedDB !== 'undefined' && typeof window !== 'undefined' && 'showOpenFilePicker' in window

export async function rememberHandle(key: string, handle: FileSystemFileHandle): Promise<void> {
  if (!available()) return
  const db = await open()
  await new Promise<void>((resolve, reject) => {
    const tx = db.transaction(STORE, 'readwrite')
    tx.objectStore(STORE).put(handle, key)
    tx.oncomplete = () => resolve()
    tx.onerror = () => reject(tx.error)
  })
  db.close()
}

export async function recallHandle(key: string): Promise<ReadableHandle | null> {
  if (!available()) return null
  try {
    const db = await open()
    const handle = await new Promise<ReadableHandle | null>((resolve, reject) => {
      const request = db.transaction(STORE).objectStore(STORE).get(key)
      request.onsuccess = () => resolve((request.result as ReadableHandle | undefined) ?? null)
      request.onerror = () => reject(request.error)
    })
    db.close()
    return handle
  } catch {
    return null
  }
}

/** Reads a remembered file, asking for permission if needed; null when there is none or it is refused. */
export async function readRemembered(key: string): Promise<{ name: string; bytes: Uint8Array } | null> {
  const handle = await recallHandle(key)
  if (!handle) return null
  try {
    let permission = (await handle.queryPermission?.({ mode: 'read' })) ?? 'granted'
    if (permission === 'prompt') permission = (await handle.requestPermission?.({ mode: 'read' })) ?? 'denied'
    if (permission !== 'granted') return null
    const file = await handle.getFile()
    return { name: file.name, bytes: new Uint8Array(await file.arrayBuffer()) }
  } catch {
    // Moved, deleted, or no longer allowed: the caller asks for the file.
    return null
  }
}
