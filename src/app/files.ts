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

interface DesktopBridge {
  openFile(): Promise<{ path: string; name: string; data: Uint8Array } | null>
  saveFileAs(request: { defaultName: string; data: Uint8Array }): Promise<{ path: string; name: string } | null>
  saveFile(request: { path: string; data: Uint8Array }): Promise<boolean>
  onMenu(listener: (action: string) => void): () => void
  setDocumentState(state: { title: string; dirty: boolean }): void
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

/** Formats this app writes: the workbook formats, plus PDF from Print and Parquet from the data engine. */
export type SaveFormat = ExportFormat | 'pdf' | 'parquet'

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
}
const EXTENSION: Record<SaveFormat, string> = {
  sheet: `.${NATIVE_EXTENSION}`, xlsx: '.xlsx', xlsm: '.xlsm', csv: '.csv', pdf: '.pdf', ods: '.ods', md: '.md', html: '.html', parquet: '.parquet',
}
const LABEL: Record<SaveFormat, string> = {
  sheet: 'Spreadsheet', xlsx: 'Excel workbook', xlsm: 'Excel macro-enabled workbook', csv: 'CSV', pdf: 'PDF document',
  ods: 'OpenDocument spreadsheet', md: 'Markdown', html: 'Web page', parquet: 'Parquet file',
}
const OPEN_EXTENSIONS = [`.${NATIVE_EXTENSION}`, '.xlsx', '.xlsm', '.xls', '.xlsb', '.ods', '.csv', '.tsv', '.parquet']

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
export async function saveFileAs(defaultName: string, bytes: Uint8Array, format: SaveFormat): Promise<SavedFile | null> {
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

async function writeHandle(handle: FileSystemFileHandle, bytes: Uint8Array): Promise<void> {
  const writable = await handle.createWritable()
  await writable.write(bytes.slice())
  await writable.close()
}
