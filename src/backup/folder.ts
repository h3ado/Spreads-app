/**
 * The backup folder as a few file operations, so the writer and the restore code don't care
 * whether it is a browser folder handle (File System Access API), the desktop shell (over its
 * narrow IPC channels; it checks every name and path again), or a .zip (read only).
 *
 * Paths are always `dir` + `file` inside the backup root (`Spreadsheet Backups/`), each one
 * name, never a path: `dir` is '' for the root itself or one workbook folder.
 */
import { checkZipSizes } from '../io/xlsx/package'
import { BACKUP_ROOT, isSafeSegment, MANIFEST_FILE } from './layout'

export interface FolderEntry {
  name: string
  kind: 'file' | 'directory'
}

export interface BackupFolder {
  /** Reads a file; null when it is not there. Throws FileTooLargeError past `maxBytes`. */
  read(dir: string, file: string, maxBytes: number): Promise<Uint8Array | null>
  /** Writes a whole file atomically (all of it or nothing), creating `dir` if needed. */
  write(dir: string, file: string, data: Uint8Array): Promise<void>
  /** Deletes a file (no error if it is already gone). */
  remove(dir: string, file: string): Promise<void>
  /** Names in `dir` ([] if it does not exist). */
  list(dir: string): Promise<FolderEntry[]>
}

export class FileTooLargeError extends Error {
  constructor(readonly limit: number) {
    super(`larger than ${Math.round(limit / 1024 / 1024)} MB`)
    this.name = 'FileTooLargeError'
  }
}

function checkNames(dir: string, file?: string): void {
  if (dir !== '' && !isSafeSegment(dir, 'dir')) throw new Error('Not a backup folder name.')
  if (file !== undefined && !isSafeSegment(file, 'file')) throw new Error('Not a backup file name.')
}

// ------------------------------------------------------------------ browser: File System Access API

/** The parts of FileSystemDirectoryHandle used here (the DOM typings lack `entries()` and the permission calls). */
export interface DirectoryHandleLike {
  readonly kind: 'directory'
  readonly name: string
  getDirectoryHandle(name: string, options?: { create?: boolean }): Promise<DirectoryHandleLike>
  getFileHandle(name: string, options?: { create?: boolean }): Promise<FileHandleLike>
  removeEntry(name: string, options?: { recursive?: boolean }): Promise<void>
  entries(): AsyncIterableIterator<[string, { kind: 'file' | 'directory'; name: string }]>
  queryPermission?(descriptor: { mode: 'read' | 'readwrite' }): Promise<PermissionState>
  requestPermission?(descriptor: { mode: 'read' | 'readwrite' }): Promise<PermissionState>
}

export interface FileHandleLike {
  readonly kind: 'file'
  readonly name: string
  getFile(): Promise<{ size: number; arrayBuffer(): Promise<ArrayBuffer> }>
  createWritable(): Promise<{ write(data: BufferSource | Blob): Promise<void>; close(): Promise<void>; abort?(): Promise<void> }>
}

const isNotFound = (error: unknown) => error instanceof DOMException ? error.name === 'NotFoundError' : (error as { name?: string } | null)?.name === 'NotFoundError'

async function subdir(root: DirectoryHandleLike, dir: string, create: boolean): Promise<DirectoryHandleLike | null> {
  if (!dir) return root
  try {
    return await root.getDirectoryHandle(dir, { create })
  } catch (error) {
    if (!create && (isNotFound(error) || (error as { name?: string })?.name === 'TypeMismatchError')) return null
    throw error
  }
}

/** A browser folder handle that is the backup root (`Spreadsheet Backups`). */
export function handleFolder(root: DirectoryHandleLike): BackupFolder {
  return {
    async read(dir, file, maxBytes) {
      checkNames(dir, file)
      const parent = await subdir(root, dir, false)
      if (!parent) return null
      let handle: FileHandleLike
      try {
        handle = await parent.getFileHandle(file)
      } catch (error) {
        if (isNotFound(error) || (error as { name?: string })?.name === 'TypeMismatchError') return null
        throw error
      }
      const blob = await handle.getFile()
      if (blob.size > maxBytes) throw new FileTooLargeError(maxBytes)
      return new Uint8Array(await blob.arrayBuffer())
    },
    async write(dir, file, data) {
      checkNames(dir, file)
      const parent = (await subdir(root, dir, true))!
      const handle = await parent.getFileHandle(file, { create: true })
      // The browser writes to a swap file; close() replaces the file in one step.
      const writable = await handle.createWritable()
      try {
        await writable.write(data.slice())
        await writable.close()
      } catch (error) {
        await writable.abort?.().catch(() => undefined)
        throw error
      }
    },
    async remove(dir, file) {
      checkNames(dir, file)
      const parent = await subdir(root, dir, false)
      if (!parent) return
      try {
        await parent.removeEntry(file)
      } catch (error) {
        if (!isNotFound(error)) throw error
      }
    },
    async list(dir) {
      checkNames(dir)
      const parent = await subdir(root, dir, false)
      if (!parent) return []
      const out: FolderEntry[] = []
      for await (const [name, entry] of parent.entries()) {
        out.push({ name, kind: entry.kind })
        if (out.length >= 20_000) break
      }
      return out
    },
  }
}

/**
 * The backup root inside a folder the user picked: its `Spreadsheet Backups` folder, or the
 * folder itself when they picked that (it has a manifest.json, or that name). Created when
 * `create` is set; otherwise null if there are no backups here.
 */
export async function backupRootIn(chosen: DirectoryHandleLike, create: boolean): Promise<DirectoryHandleLike | null> {
  try {
    return await chosen.getDirectoryHandle(BACKUP_ROOT, { create })
  } catch (error) {
    if (create) throw error
  }
  if (chosen.name === BACKUP_ROOT) return chosen
  try {
    await chosen.getFileHandle(MANIFEST_FILE)
    return chosen
  } catch {
    return null
  }
}

/** Permission to write in a stored folder handle: 'granted', 'prompt' (needs a click to ask again) or 'denied'. */
export async function folderPermission(handle: DirectoryHandleLike, ask: boolean, mode: 'read' | 'readwrite' = 'readwrite'): Promise<PermissionState> {
  // Handles without the permission calls (the origin-private file system) are always writable.
  if (!handle.queryPermission) return 'granted'
  const now = await handle.queryPermission({ mode })
  if (now === 'granted' || !ask || !handle.requestPermission) return now
  return handle.requestPermission({ mode })
}

// ------------------------------------------------------------------ desktop shell

/** What electron/preload.cjs exposes for backups. The shell validates every argument again. */
export interface DesktopBackupBridge {
  /** Native folder dialog. `purpose: 'restore'` only reads, and is forgotten when the window closes. */
  chooseFolder(request: { purpose: 'backup' | 'restore' }): Promise<{ name: string } | null>
  /** The folder backups go to, if one was chosen (its last path part only). */
  folder(): Promise<{ name: string } | null>
  write(request: { dir: string; file: string; data: Uint8Array }): Promise<boolean>
  read(request: { root: 'backup' | 'restore'; dir: string; file: string; maxBytes: number }): Promise<{ ok: true; data: Uint8Array | null } | { ok: false; error: 'too-large' | 'refused' }>
  remove(request: { dir: string; file: string }): Promise<boolean>
  list(request: { root: 'backup' | 'restore'; dir: string }): Promise<FolderEntry[] | null>
  openFolder(): Promise<boolean>
}

/** The desktop shell's backup folder (or, with root 'restore', the folder picked for a restore: read only). */
export function desktopFolder(bridge: DesktopBackupBridge, root: 'backup' | 'restore' = 'backup'): BackupFolder {
  return {
    async read(dir, file, maxBytes) {
      checkNames(dir, file)
      const result = await bridge.read({ root, dir, file, maxBytes })
      if (!result.ok) {
        if (result.error === 'too-large') throw new FileTooLargeError(maxBytes)
        throw new Error('The desktop app refused to read the file.')
      }
      return result.data ? new Uint8Array(result.data) : null
    },
    async write(dir, file, data) {
      checkNames(dir, file)
      if (root !== 'backup') throw new Error('This folder is read only.')
      if (!(await bridge.write({ dir, file, data }))) throw new Error('The desktop app could not write to the backup folder.')
    },
    async remove(dir, file) {
      checkNames(dir, file)
      if (root !== 'backup') throw new Error('This folder is read only.')
      if (!(await bridge.remove({ dir, file }))) throw new Error('The desktop app could not delete an old backup file.')
    },
    async list(dir) {
      checkNames(dir)
      const list = await bridge.list({ root, dir })
      if (!list) throw new Error('The desktop app could not list the backup folder.')
      return list
    },
  }
}

// ------------------------------------------------------------------ .zip (read only)

/** A backup .zip (Export all versions as .zip) read like a folder: the `Spreadsheet Backups/` inside it, or its top level. */
export async function zipFolder(bytes: Uint8Array): Promise<BackupFolder> {
  const { default: JSZip } = await import('jszip')
  const zip = await JSZip.loadAsync(bytes)
  // A backup .zip comes from outside too: the same unpacked-size limits as .xlsx.
  checkZipSizes(zip)
  const prefix = Object.keys(zip.files).some((name) => name.startsWith(`${BACKUP_ROOT}/`)) ? `${BACKUP_ROOT}/` : ''
  const readOnly = () => Promise.reject(new Error('A .zip backup is read only.'))
  return {
    async read(dir, file, maxBytes) {
      checkNames(dir, file)
      const entry = zip.file(`${prefix}${dir ? `${dir}/` : ''}${file}`)
      if (!entry) return null
      const size = (entry as unknown as { _data?: { uncompressedSize?: number } })._data?.uncompressedSize
      if (typeof size === 'number' && size > maxBytes) throw new FileTooLargeError(maxBytes)
      const data = await entry.async('uint8array')
      if (data.byteLength > maxBytes) throw new FileTooLargeError(maxBytes)
      return data
    },
    write: readOnly,
    remove: readOnly,
    async list(dir) {
      checkNames(dir)
      const base = `${prefix}${dir ? `${dir}/` : ''}`
      const seen = new Map<string, FolderEntry>()
      for (const path of Object.keys(zip.files)) {
        if (!path.startsWith(base) || path === base) continue
        const rest = path.slice(base.length)
        const [first, ...more] = rest.split('/')
        if (!first) continue
        const kind = more.length > 0 || zip.files[path].dir ? 'directory' : 'file'
        if (!seen.has(first) || kind === 'directory') seen.set(first, { name: first, kind })
      }
      return [...seen.values()]
    },
  }
}

// ------------------------------------------------------------------ in memory (Export as .zip, tests)

/** A folder in memory: `files` maps `dir/file` (or `file` at the root) to bytes. */
export function memoryFolder(files = new Map<string, Uint8Array>()): BackupFolder & { files: Map<string, Uint8Array> } {
  const key = (dir: string, file: string) => (dir ? `${dir}/${file}` : file)
  return {
    files,
    async read(dir, file, maxBytes) {
      checkNames(dir, file)
      const data = files.get(key(dir, file))
      if (!data) return null
      if (data.byteLength > maxBytes) throw new FileTooLargeError(maxBytes)
      return data.slice()
    },
    async write(dir, file, data) {
      checkNames(dir, file)
      files.set(key(dir, file), data.slice())
    },
    async remove(dir, file) {
      checkNames(dir, file)
      files.delete(key(dir, file))
    },
    async list(dir) {
      checkNames(dir)
      const out = new Map<string, FolderEntry>()
      for (const path of files.keys()) {
        const parts = path.split('/')
        if (dir) {
          if (parts.length === 2 && parts[0] === dir) out.set(parts[1], { name: parts[1], kind: 'file' })
        } else if (parts.length === 1) out.set(parts[0], { name: parts[0], kind: 'file' })
        else out.set(parts[0], { name: parts[0], kind: 'directory' })
      }
      return [...out.values()]
    },
  }
}

/** A memory folder as a .zip with everything under `Spreadsheet Backups/`. */
export async function zipOf(folder: { files: Map<string, Uint8Array> }): Promise<Uint8Array> {
  const { default: JSZip } = await import('jszip')
  const zip = new JSZip()
  for (const [path, data] of folder.files) zip.file(`${BACKUP_ROOT}/${path}`, data)
  // .sheet files are JSON: they compress well.
  return zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' })
}
