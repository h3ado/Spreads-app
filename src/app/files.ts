import { type ExportFormat, NATIVE_EXTENSION } from '../io'

/**
 * One file API for both platforms: native dialogs in the desktop app,
 * the browser's file pickers (or upload/download as a fallback) on the web.
 */

/** Where a document lives on disk, so Save can write back without asking again. */
export type FileRef = { kind: 'desktop'; path: string } | { kind: 'web'; handle: FileSystemFileHandle }

export interface OpenedFile {
  name: string
  bytes: Uint8Array
  ref: FileRef | null
}

export interface SavedFile {
  name: string
  ref: FileRef | null
}

/** A file the desktop shell read for the page. */
export interface DesktopFile {
  path: string
  name: string
  data: Uint8Array
}

/** A command for the desktop menu bar (the command palette's list). */
export interface DesktopMenuCommand {
  id: string
  title: string
  detail?: string
  shortcut?: string | null
}

/** Start-up calls to the desktop shell (electron/preload.cjs `welcome`, named after the first-run sheet Home replaced). */
export interface DesktopWelcomeBridge {
  /** Whether this window shows Home at start (asked once per window), and the "Show Home at start" box. */
  state(): Promise<{ show: boolean; showAtStart: boolean } | null>
  setShowAtStart(show: boolean): Promise<boolean>
  /** Opens Spreads › Settings… */
  openSettings(): void
  /** Asks natively, then makes Spreads the default app for .sheet files (only .sheet). */
  makeDefault(): Promise<{ ok: boolean; message: string; cancelled?: boolean } | null>
}

/** A file in the Home page's lists, as the desktop shell describes it (electron/home.cjs). */
export interface DesktopHomeFile {
  path: string
  name: string
  /** Lower case, without the dot. */
  ext: string
  /** The containing folder for display, the home folder shown as ~. */
  folder: string
  modified: number | null
  size: number | null
  /** False for a recent file that is no longer there. */
  exists: boolean
}

/** The Home page's calls to the desktop shell (electron/preload.cjs `home`). The shell checks every path. */
export interface DesktopHomeBridge {
  list(request: { recursive: boolean }): Promise<{
    recent: DesktopHomeFile[]
    folder: { path: string; name: string; display: string } | null
    folderFiles: DesktopHomeFile[]
    /** The folder could not be listed: gone (moved or deleted), no permission, or another failure. */
    error?: 'missing' | 'denied' | 'failed'
    /** The list is partial (too many files, or the time limit). */
    note?: string
  } | null>
  chooseFolder(): Promise<{ path: string; name: string } | null>
  /** Opens a listed file (recent, or inside the Spreads folder) for this window. */
  open(request: { path: string }): Promise<DesktopFile | null>
  /** Show in Finder, for a listed file. */
  reveal(request: { path: string }): Promise<boolean>
  /** Removes a file from the recent list (the file itself is untouched). */
  forget(request: { path: string }): Promise<boolean>
}

/** What electron/preload.cjs exposes. The shell checks every argument again. */
interface DesktopBridge {
  openFile(): Promise<DesktopFile | null>
  saveFileAs(request: { defaultName: string; data: Uint8Array }): Promise<{ path: string; name: string } | null>
  saveFile(request: { path: string; data: Uint8Array }): Promise<boolean>
  /** File › Rename…: renames a workbook this window owns, in its folder; never over another file. */
  renameFile?(request: { path: string; name: string }): Promise<{ path: string; name: string } | { error: 'invalid' | 'exists' | 'failed'; message?: string }>
  /** Re-reads a file this window opened or saved (Revert to Saved). */
  readFile?(request: { path: string }): Promise<DesktopFile | null>
  appInfo?(): Promise<{ name: string; version: string; electron: string; chrome: string; platform: string } | null>
  onMenu(listener: (action: string) => void): () => void
  /** `path` is the document's file, when it has one, for the title bar and Revert to Saved. */
  setDocumentState(state: { title: string; dirty: boolean; path?: string | null }): void
  setMenuCommands?(commands: DesktopMenuCommand[]): void
  onMenuCommand?(listener: (id: string) => void): () => void
  /** The local server restarted after a change in Spreads › Settings… (no data). */
  onServerRestarted?(listener: () => void): () => void
  /** Files the shell opens in this window (Finder, Open Recent, the command line). */
  onOpenFile?(listener: (file: DesktopFile) => void): () => void
  /** The shell asks for a save before the window closes; resolve true once saved. */
  onSaveRequest?(listener: () => Promise<boolean>): () => void
  /** Errors in the shell's main process, for the local error log (src/diagnostics). */
  onMainError?(listener: (entry: { message: string; stack?: string }) => void): () => void
  /** Home at start, Settings and the default app (src/app/home; named after the welcome sheet Home replaced). */
  welcome?: DesktopWelcomeBridge
  /** The Home page's files (src/app/home). */
  home?: DesktopHomeBridge
  /** Backups to a folder (src/backup/folder.ts DesktopBackupBridge). */
  backup?: import('../backup/folder').DesktopBackupBridge
}

declare global {
  interface Window {
    desktop?: DesktopBridge
    showOpenFilePicker?: (options?: unknown) => Promise<FileSystemFileHandle[]>
    showSaveFilePicker?: (options?: unknown) => Promise<FileSystemFileHandle>
  }
}

export const desktop = typeof window !== 'undefined' ? window.desktop : undefined
export const isDesktop = Boolean(desktop)
/** Where desktop-app users set keys and server settings (electron/settings/). */
export const DESKTOP_SETTINGS = 'Spreads › Settings…'
/** Opens Spreads › Settings… (desktop only): where API keys are entered, in their own window. */
export function openDesktopSettings(): void {
  desktop?.welcome?.openSettings()
}

/** Formats this app writes: the workbook formats, plus PDF from Print, Parquet from the data engine, problem reports (.zip) and presentation output (.pptx, .docx). */
export type SaveFormat = ExportFormat | 'pdf' | 'parquet' | 'zip' | 'pptx' | 'docx'

const MIME: Record<SaveFormat, string> = {
  sheet: 'application/json',
  xlsx: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  xlsm: 'application/vnd.ms-excel.sheet.macroEnabled.12',
  csv: 'text/csv',
  pdf: 'application/pdf',
  ods: 'application/vnd.oasis.opendocument.spreadsheet',
  md: 'text/markdown',
  html: 'text/html',
  parquet: 'application/vnd.apache.parquet',
  zip: 'application/zip',
  pptx: 'application/vnd.openxmlformats-officedocument.presentationml.presentation',
  docx: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
}
const EXTENSION: Record<SaveFormat, string> = {
  sheet: `.${NATIVE_EXTENSION}`, xlsx: '.xlsx', xlsm: '.xlsm', csv: '.csv', pdf: '.pdf', ods: '.ods', md: '.md', html: '.html', parquet: '.parquet', zip: '.zip', pptx: '.pptx', docx: '.docx',
}
const LABEL: Record<SaveFormat, string> = {
  sheet: 'Spreads workbook', xlsx: 'Excel workbook', xlsm: 'Excel macro-enabled workbook', csv: 'CSV', pdf: 'PDF document',
  ods: 'OpenDocument spreadsheet', md: 'Markdown', html: 'Web page', parquet: 'Parquet file', zip: 'Zip archive', pptx: 'PowerPoint presentation', docx: 'Word document',
}
/** Files the app opens (Open…, the Home page's lists). */
export const OPEN_EXTENSIONS = [`.${NATIVE_EXTENSION}`, '.xlsx', '.xlsm', '.xls', '.xlsb', '.ods', '.csv', '.tsv', '.parquet']

function isAbort(error: unknown): boolean {
  return error instanceof DOMException && error.name === 'AbortError'
}

function uploadFallback(): Promise<OpenedFile | null> {
  return new Promise((resolve) => {
    const input = document.createElement('input')
    input.type = 'file'
    input.accept = OPEN_EXTENSIONS.join(',')
    input.onchange = async () => {
      const file = input.files?.[0]
      resolve(file ? { name: file.name, bytes: new Uint8Array(await file.arrayBuffer()), ref: null } : null)
    }
    input.oncancel = () => resolve(null)
    input.click()
  })
}

function downloadFallback(name: string, bytes: Uint8Array, format: SaveFormat): void {
  const url = URL.createObjectURL(new Blob([bytes.slice()], { type: MIME[format] }))
  const link = document.createElement('a')
  link.href = url
  link.download = name
  link.click()
  setTimeout(() => URL.revokeObjectURL(url), 10_000)
}

/** Shows an Open dialog. Resolves to null if the user cancels. */
export async function openFile(): Promise<OpenedFile | null> {
  if (desktop) {
    const file = await desktop.openFile()
    return file ? { name: file.name, bytes: new Uint8Array(file.data), ref: { kind: 'desktop', path: file.path } } : null
  }
  if (window.showOpenFilePicker) {
    try {
      const [handle] = await window.showOpenFilePicker({
        types: [{ description: 'Spreadsheets', accept: { 'application/octet-stream': OPEN_EXTENSIONS } }],
      })
      const file = await handle.getFile()
      return { name: file.name, bytes: new Uint8Array(await file.arrayBuffer()), ref: { kind: 'web', handle } }
    } catch (error) {
      if (isAbort(error)) return null
      throw error
    }
  }
  return uploadFallback()
}

/** Shows a Save As dialog and writes the file. Resolves to null if the user cancels. */
export async function saveFileAs(defaultName: string, bytes: Uint8Array, format: SaveFormat, options: { startIn?: FileSystemDirectoryHandle } = {}): Promise<SavedFile | null> {
  const name = defaultName.toLowerCase().endsWith(EXTENSION[format]) ? defaultName : `${defaultName}${EXTENSION[format]}`
  if (desktop) {
    const saved = await desktop.saveFileAs({ defaultName: name, data: bytes })
    return saved ? { name: saved.name, ref: { kind: 'desktop', path: saved.path } } : null
  }
  if (window.showSaveFilePicker) {
    try {
      const handle = await window.showSaveFilePicker({
        suggestedName: name,
        types: [{ description: LABEL[format], accept: { [MIME[format]]: [EXTENSION[format]] } }],
        // The Spreads folder (Home) for a document that has no file yet, where the browser supports it.
        ...(options.startIn ? { startIn: options.startIn } : {}),
      })
      await writeHandle(handle, bytes)
      return { name: handle.name, ref: { kind: 'web', handle } }
    } catch (error) {
      if (isAbort(error)) return null
      throw error
    }
  }
  downloadFallback(name, bytes, format)
  return { name, ref: null }
}

/** Writes back to a file that was opened or saved earlier. */
export async function saveFile(ref: FileRef, bytes: Uint8Array): Promise<void> {
  if (ref.kind === 'desktop') {
    if (!desktop) throw new Error('Desktop file access is not available.')
    const ok = await desktop.saveFile({ path: ref.path, data: bytes })
    if (!ok) throw new Error('The file could not be saved.')
    return
  }
  await writeHandle(ref.handle, bytes)
}

/** A rename the user should read about (shown as it is). */
export class RenameError extends Error {}

/**
 * Renames the file a document was saved to, keeping it in its folder: the desktop shell does it
 * natively; browsers that support it move the picked file (FileSystemFileHandle.move).
 * `name` is the full file name, `.sheet` included (src/app/file-name.ts).
 */
export async function renameFile(ref: FileRef, name: string): Promise<SavedFile> {
  if (ref.kind === 'desktop') {
    if (!desktop?.renameFile) throw new RenameError('This version of the app cannot rename files. Use Save As instead.')
    const result = await desktop.renameFile({ path: ref.path, name })
    if ('path' in result) return { name: result.name, ref: { kind: 'desktop', path: result.path } }
    if (result.error === 'exists') throw new RenameError(`There is already a file called “${name}” in that folder.`)
    if (result.error === 'invalid') throw new RenameError('That name cannot be used for this file.')
    throw new RenameError(`The file could not be renamed${result.message ? `: ${result.message}` : '.'}`)
  }
  const handle = ref.handle as FileSystemFileHandle & { move?: (name: string) => Promise<void> }
  if (typeof handle.move !== 'function') throw new RenameError('This browser cannot rename files. Use Save As to save a copy under the new name.')
  try {
    await handle.move(name)
  } catch (error) {
    throw new RenameError(`The browser did not rename the file${error instanceof Error && error.message ? `: ${error.message}` : '.'}`)
  }
  return { name: handle.name, ref }
}

async function writeHandle(handle: FileSystemFileHandle, bytes: Uint8Array): Promise<void> {
  const writable = await handle.createWritable()
  await writable.write(bytes.slice())
  await writable.close()
}
