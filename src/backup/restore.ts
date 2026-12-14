/**
 * Reading a backup folder back: list its workbooks and versions, read one version, or import
 * all of a workbook's versions into Version History.
 *
 * Everything in the folder is untrusted (it may have been edited, half-synced, or written by
 * another version of the app): manifest and index files are parsed strictly (manifest.ts),
 * every .sheet file is size-capped and checked before it is opened, a file whose SHA-256
 * differs from its index entry is reported as changed, files the index doesn't list are still
 * offered (kind and time from the file name), and unknown files are ignored. A bad file is
 * reported and skipped; nothing here throws for bad content.
 */
import type { IWorkbookData } from '@univerjs/presets'
import { NATIVE_FILE } from '../io'
import type { BackupFolder } from './folder'
import { type BackupKind, historyKindOf, INDEX_FILE, isSafeSegment, MANIFEST_FILE, parseVersionFileName, SHEET_EXTENSION } from './layout'
import { type Manifest, MAX_JSON_BYTES, MAX_MANIFEST_WORKBOOKS, MAX_VERSION_BYTES, parseIndex, parseManifest, type Problem } from './manifest'
import { sha256Hex, type VersionInput, versionBytes } from './writer'

export interface RestoreVersion {
  file: string
  savedAt: number
  kind: BackupKind
  /** From the index (or unknown, 0, for files it doesn't list). */
  size: number
  sha256: string | null
  /** False for a .sheet file in the folder that the index doesn't list. */
  indexed: boolean
  /** A workbook branch's version (from the index; files it doesn't list are imported as main). */
  branch?: { id: string; name: string }
}

export interface RestoreWorkbook {
  folder: string
  id: string
  docKey: string
  name: string
  /** Newest first. */
  versions: RestoreVersion[]
}

export interface RestoreScan {
  manifest: Manifest | null
  workbooks: RestoreWorkbook[]
  problems: Problem[]
}

export interface OpenedVersion {
  data: Partial<IWorkbookData>
  /** The workbook as JSON, as Version History stores it. */
  json: string
  bytes: number
  /** Set when the file's SHA-256 is not the one its index lists (edited or damaged since). */
  changed: boolean
  /** Sheet names, for the preview. */
  sheets: string[]
}

export class BackupFileError extends Error {
  constructor(readonly file: string, message: string) {
    super(message)
    this.name = 'BackupFileError'
  }
}

const isRecord = (value: unknown): value is Record<string, unknown> => typeof value === 'object' && value !== null && !Array.isArray(value)

/** Lists the workbooks and versions in a backup folder. */
export async function scanBackup(folder: BackupFolder): Promise<RestoreScan> {
  const problems: Problem[] = []
  let manifest: Manifest | null = null
  try {
    const bytes = await folder.read('', MANIFEST_FILE, MAX_JSON_BYTES)
    if (bytes) {
      const parsed = parseManifest(bytes, MANIFEST_FILE)
      manifest = parsed.value
      problems.push(...parsed.problems)
    }
  } catch (error) {
    problems.push({ file: MANIFEST_FILE, message: messageOf(error) })
  }
  // The folders on disk are the truth (the manifest may lag behind another computer's writes).
  const entries = await folder.list('')
  const dirs = entries.filter((e) => e.kind === 'directory' && isSafeSegment(e.name, 'dir')).map((e) => e.name).slice(0, MAX_MANIFEST_WORKBOOKS)
  const workbooks: RestoreWorkbook[] = []
  for (const dir of dirs.sort()) {
    const workbook = await scanWorkbook(folder, dir, manifest, problems)
    if (workbook) workbooks.push(workbook)
  }
  workbooks.sort((a, b) => a.name.localeCompare(b.name) || a.folder.localeCompare(b.folder))
  return { manifest, workbooks, problems }
}

async function scanWorkbook(folder: BackupFolder, dir: string, manifest: Manifest | null, problems: Problem[]): Promise<RestoreWorkbook | null> {
  const files = (await folder.list(dir).catch(() => [])).filter((e) => e.kind === 'file').map((e) => e.name)
  const sheetFiles = files.filter((name) => name.endsWith(SHEET_EXTENSION) && isSafeSegment(name, 'file'))
  let index = null
  if (files.includes(INDEX_FILE)) {
    try {
      const bytes = await folder.read(dir, INDEX_FILE, MAX_JSON_BYTES)
      if (bytes) {
        const parsed = parseIndex(bytes, `${dir}/${INDEX_FILE}`)
        index = parsed.value
        problems.push(...parsed.problems)
      }
    } catch (error) {
      problems.push({ file: `${dir}/${INDEX_FILE}`, message: messageOf(error) })
    }
  }
  if (!index && !sheetFiles.length) return null
  const versions: RestoreVersion[] = []
  const listed = new Set<string>()
  const present = new Set(sheetFiles)
  for (const version of index?.versions ?? []) {
    if (!present.has(version.file)) {
      problems.push({ file: `${dir}/${version.file}`, message: 'listed in the index but missing (deleted, or not synced yet)' })
      continue
    }
    listed.add(version.file)
    versions.push({ file: version.file, savedAt: Date.parse(version.savedAt), kind: version.kind, size: version.size, sha256: version.sha256, indexed: true, ...(version.branch ? { branch: version.branch } : {}) })
  }
  for (const file of sheetFiles) {
    if (listed.has(file)) continue
    const parsed = parseVersionFileName(file)
    if (!parsed) continue
    versions.push({ file, savedAt: parsed.savedAt, kind: parsed.kind, size: 0, sha256: null, indexed: false })
  }
  if (!versions.length && !index) return null
  versions.sort((a, b) => b.savedAt - a.savedAt || b.file.localeCompare(a.file))
  const fromManifest = manifest?.workbooks.find((w) => w.folder === dir)
  const fallbackName = dir.replace(/--[0-9a-f]{8}$/, '')
  const name = index?.name || fromManifest?.name || fallbackName || 'Untitled'
  const id = index?.id ?? fromManifest?.id ?? (/--([0-9a-f]{8})$/.exec(dir)?.[1] ?? '00000000')
  return { folder: dir, id, docKey: index?.docKey ?? `doc:${name}`, name, versions }
}

/**
 * A native .sheet file, checked before anything opens it: size, UTF-8 JSON, this app's format
 * of a version it reads, and a workbook whose sheet list and sheets agree.
 */
export function parseSheetFile(bytes: Uint8Array, file = 'file'): { data: Partial<IWorkbookData>; json: string; sheets: string[] } {
  if (bytes.byteLength > MAX_VERSION_BYTES) throw new BackupFileError(file, 'too large to open')
  let parsed: unknown
  try {
    parsed = JSON.parse(new TextDecoder('utf-8', { fatal: true }).decode(bytes))
  } catch {
    throw new BackupFileError(file, 'not a readable .sheet file (damaged or incomplete)')
  }
  if (!isRecord(parsed) || parsed.app !== NATIVE_FILE.app || !isRecord(parsed.workbook)) throw new BackupFileError(file, 'not a spreadsheet file of this app')
  const version = parsed.formatVersion
  if (typeof version !== 'number' || !Number.isInteger(version) || version < 0) throw new BackupFileError(file, 'no valid format version')
  if (version > NATIVE_FILE.formatVersion) throw new BackupFileError(file, 'saved by a newer version of the app')
  const workbook = parsed.workbook
  const { sheetOrder, sheets } = workbook
  if (!Array.isArray(sheetOrder) || !sheetOrder.length || sheetOrder.length > 10_000 || !sheetOrder.every((id) => typeof id === 'string') || !isRecord(sheets)) {
    throw new BackupFileError(file, 'the workbook has no valid list of sheets')
  }
  const names: string[] = []
  for (const id of sheetOrder as string[]) {
    const sheet = Object.hasOwn(sheets, id) ? sheets[id] : undefined
    if (!isRecord(sheet)) throw new BackupFileError(file, 'a sheet in the list is missing')
    names.push(typeof sheet.name === 'string' ? sheet.name.slice(0, 100) : id)
  }
  return { data: workbook as Partial<IWorkbookData>, json: JSON.stringify(workbook), sheets: names }
}

/** Reads and checks one version. Throws BackupFileError with a short reason for a bad file. */
export async function readBackupVersion(folder: BackupFolder, workbook: RestoreWorkbook, version: RestoreVersion): Promise<OpenedVersion> {
  const path = `${workbook.folder}/${version.file}`
  let bytes: Uint8Array | null
  try {
    bytes = await folder.read(workbook.folder, version.file, MAX_VERSION_BYTES)
  } catch (error) {
    throw new BackupFileError(path, messageOf(error))
  }
  if (!bytes) throw new BackupFileError(path, 'missing (deleted, or not synced yet)')
  const sha = version.sha256 ? await sha256Hex(bytes) : null
  const parsed = parseSheetFile(bytes, path)
  return { data: parsed.data, json: parsed.json, bytes: bytes.byteLength, changed: !!version.sha256 && sha !== version.sha256, sheets: parsed.sheets }
}

/** Where imported versions go (Version History in IndexedDB). */
export interface ImportTarget {
  /** SHA-256 of the .sheet bytes of every version already stored for this document. */
  existingShas(docKey: string): Promise<Set<string>>
  add(version: VersionInput): Promise<void>
}

export interface ImportResult {
  imported: number
  duplicates: number
  problems: Problem[]
}

/**
 * Adds every version of a workbook to Version History, skipping those already there (same
 * SHA-256 of the .sheet bytes) and reporting the files that could not be read.
 */
export async function importWorkbook(folder: BackupFolder, workbook: RestoreWorkbook, target: ImportTarget): Promise<ImportResult> {
  const result: ImportResult = { imported: 0, duplicates: 0, problems: [] }
  const known = await target.existingShas(workbook.docKey)
  // Oldest first, so Version History's own limit keeps the newest.
  for (const version of [...workbook.versions].reverse()) {
    try {
      const opened = await readBackupVersion(folder, workbook, version)
      const sha = await sha256Hex(versionBytes(opened.json))
      if (known.has(sha)) {
        result.duplicates++
        continue
      }
      await target.add({ docKey: workbook.docKey, name: workbook.name, savedAt: version.savedAt, kind: historyKindOf(version.kind), data: opened.json, ...(version.branch ? { branch: version.branch.id, branchName: version.branch.name } : {}) })
      known.add(sha)
      result.imported++
      if (opened.changed) result.problems.push({ file: `${workbook.folder}/${version.file}`, message: 'changed since it was backed up (imported anyway)' })
    } catch (error) {
      result.problems.push({ file: error instanceof BackupFileError ? error.file : `${workbook.folder}/${version.file}`, message: messageOf(error) })
    }
  }
  return result
}

function messageOf(error: unknown): string {
  if (error instanceof Error) return error.message
  return typeof error === 'string' ? error : 'could not be read'
}

