/**
 * index.json (one per workbook folder) and manifest.json (top of the backup folder): building
 * them, and reading them back strictly. Pure.
 *
 * Whatever is read from the folder is untrusted: another computer, an older or newer version
 * of the app, a sync conflict or a person may have changed it. So the parsers check every
 * field, cap sizes and counts, ignore fields they don't know, drop entries that don't fit
 * (each one reported), and never throw.
 */
import { BACKUP_KINDS, type BackupKind, isSafeSegment, SHEET_EXTENSION } from './layout'

export const INDEX_FORMAT = 'spreadsheet-app-backup-index'
export const MANIFEST_FORMAT = 'spreadsheet-app-backup'
export const FORMAT_VERSION = 1

/** Largest index.json / manifest.json read (bytes of text). */
export const MAX_JSON_BYTES = 4 * 1024 * 1024
/** Most versions listed for one workbook, and most workbooks in a manifest. */
export const MAX_INDEX_VERSIONS = 10_000
export const MAX_MANIFEST_WORKBOOKS = 5_000
/** Largest .sheet file read back (the app holds it in memory). */
export const MAX_VERSION_BYTES = 512 * 1024 * 1024
const MAX_NAME = 300

export interface IndexVersion {
  /** File name in the workbook's folder. */
  file: string
  /** ISO 8601, UTC. */
  savedAt: string
  kind: BackupKind
  /** Bytes of the file. */
  size: number
  /** SHA-256 of the file, lower-case hex. */
  sha256: string
  /**
   * The workbook branch (src/branches) for versions not on the main line. Optional and additive:
   * readers that don't know it (format version 1) ignore it and see an ordinary version.
   */
  branch?: { id: string; name: string }
}

export interface WorkbookIndex {
  format: typeof INDEX_FORMAT
  formatVersion: number
  /** Short id, the end of the folder name. */
  id: string
  /** Version History's key for the document (`doc:<name>`). */
  docKey: string
  name: string
  updatedAt: string
  /** Oldest first. */
  versions: IndexVersion[]
}

export interface ManifestWorkbook {
  id: string
  name: string
  /** The workbook's folder name. */
  folder: string
  versions: number
  bytes: number
  lastSavedAt: string
}

export interface Manifest {
  format: typeof MANIFEST_FORMAT
  formatVersion: number
  appVersion: string
  updatedAt: string
  workbooks: ManifestWorkbook[]
}

export interface Problem {
  /** Folder/file it concerns, relative to the backup folder. */
  file: string
  message: string
}

export interface Parsed<T> {
  value: T | null
  problems: Problem[]
}

const iso = (time: number) => new Date(time).toISOString()

export function emptyIndex(id: string, docKey: string, name: string, now: number): WorkbookIndex {
  return { format: INDEX_FORMAT, formatVersion: FORMAT_VERSION, id, docKey, name, updatedAt: iso(now), versions: [] }
}

/** Sorts oldest first and stamps the time. */
export function finishIndex(index: WorkbookIndex, now: number): WorkbookIndex {
  return { ...index, updatedAt: iso(now), versions: [...index.versions].sort((a, b) => Date.parse(a.savedAt) - Date.parse(b.savedAt) || a.file.localeCompare(b.file)) }
}

export function manifestEntry(index: WorkbookIndex, folder: string): ManifestWorkbook {
  const last = index.versions.reduce((max, v) => Math.max(max, Date.parse(v.savedAt)), 0)
  return { id: index.id, name: index.name, folder, versions: index.versions.length, bytes: index.versions.reduce((sum, v) => sum + v.size, 0), lastSavedAt: iso(last) }
}

/** The manifest with one workbook's entry added or replaced (by folder), sorted by name. */
export function updateManifest(current: Manifest | null, entry: ManifestWorkbook | null, folder: string, appVersion: string, now: number): Manifest {
  const others = (current?.workbooks ?? []).filter((w) => w.folder !== folder)
  const workbooks = entry ? [...others, entry] : others
  workbooks.sort((a, b) => a.name.localeCompare(b.name) || a.folder.localeCompare(b.folder))
  return { format: MANIFEST_FORMAT, formatVersion: FORMAT_VERSION, appVersion, updatedAt: iso(now), workbooks }
}

export function manifestTotals(manifest: Manifest | null): { workbooks: number; versions: number; bytes: number } {
  const list = manifest?.workbooks ?? []
  return { workbooks: list.length, versions: list.reduce((n, w) => n + w.versions, 0), bytes: list.reduce((n, w) => n + w.bytes, 0) }
}

export const toJson = (value: unknown) => `${JSON.stringify(value, null, 2)}\n`

// ------------------------------------------------------------------ strict reading

const isRecord = (value: unknown): value is Record<string, unknown> => typeof value === 'object' && value !== null && !Array.isArray(value)
// eslint-disable-next-line no-control-regex
const clean = (text: string) => text.replace(/[\u0000-\u001f\u007f‪-‮⁦-⁩]/g, '').trim()

function text(value: unknown, max = MAX_NAME): string | null {
  if (typeof value !== 'string' || value.length > max) return null
  return clean(value)
}

function isoTime(value: unknown): string | null {
  if (typeof value !== 'string' || value.length > 40 || !/^\d{4}-\d{2}-\d{2}T\d{2}:\d{2}:\d{2}(\.\d{1,3})?Z$/.test(value)) return null
  const time = Date.parse(value)
  return Number.isFinite(time) ? new Date(time).toISOString() : null
}

const count = (value: unknown, max: number) => (typeof value === 'number' && Number.isSafeInteger(value) && value >= 0 && value <= max ? value : null)

/** JSON text → value, or a problem (too big, not JSON). */
function parseJson(source: string | Uint8Array, file: string): { json: unknown } | { problem: Problem } {
  const size = typeof source === 'string' ? source.length : source.byteLength
  if (size > MAX_JSON_BYTES) return { problem: { file, message: `too large (over ${MAX_JSON_BYTES / 1024 / 1024} MB)` } }
  try {
    const textValue = typeof source === 'string' ? source : new TextDecoder('utf-8', { fatal: true }).decode(source)
    return { json: JSON.parse(textValue) }
  } catch {
    return { problem: { file, message: 'not valid JSON' } }
  }
}

function checkFormat(json: Record<string, unknown>, format: string, file: string): Problem | null {
  if (json.format !== format) return { file, message: 'not a backup file of this app' }
  const version = json.formatVersion
  if (typeof version !== 'number' || !Number.isInteger(version) || version < 1) return { file, message: 'no valid format version' }
  if (version > FORMAT_VERSION) return { file, message: 'written by a newer version of the app' }
  return null
}

/** index.json of one workbook folder. Versions that don't fit are dropped and reported. */
export function parseIndex(source: string | Uint8Array, file: string): Parsed<WorkbookIndex> {
  const parsed = parseJson(source, file)
  if ('problem' in parsed) return { value: null, problems: [parsed.problem] }
  const json = parsed.json
  if (!isRecord(json)) return { value: null, problems: [{ file, message: 'not a backup index' }] }
  const formatProblem = checkFormat(json, INDEX_FORMAT, file)
  if (formatProblem) return { value: null, problems: [formatProblem] }
  const id = text(json.id, 40)
  const docKey = text(json.docKey, MAX_NAME + 10)
  const name = text(json.name)
  if (!id || !/^[0-9a-f]{8}$/.test(id) || !docKey || name === null) return { value: null, problems: [{ file, message: 'the workbook id or name is missing or invalid' }] }
  if (!Array.isArray(json.versions)) return { value: null, problems: [{ file, message: 'no list of versions' }] }
  const problems: Problem[] = []
  if (json.versions.length > MAX_INDEX_VERSIONS) problems.push({ file, message: `lists ${json.versions.length} versions; only the first ${MAX_INDEX_VERSIONS} are read` })
  const versions: IndexVersion[] = []
  const seen = new Set<string>()
  for (const raw of json.versions.slice(0, MAX_INDEX_VERSIONS)) {
    const version = parseIndexVersion(raw)
    if (!version) {
      problems.push({ file, message: 'skipped a version entry that is not valid' })
      continue
    }
    if (seen.has(version.file)) {
      problems.push({ file, message: `lists ${version.file} twice` })
      continue
    }
    seen.add(version.file)
    versions.push(version)
  }
  return { value: { format: INDEX_FORMAT, formatVersion: FORMAT_VERSION, id, docKey, name: name || 'Untitled', updatedAt: isoTime(json.updatedAt) ?? new Date(0).toISOString(), versions }, problems }
}

function parseIndexVersion(raw: unknown): IndexVersion | null {
  if (!isRecord(raw)) return null
  const file = typeof raw.file === 'string' ? raw.file : ''
  if (!isSafeSegment(file, 'file') || !file.endsWith(SHEET_EXTENSION)) return null
  const savedAt = isoTime(raw.savedAt)
  const kind = typeof raw.kind === 'string' && (BACKUP_KINDS as readonly string[]).includes(raw.kind) ? (raw.kind as BackupKind) : null
  const size = count(raw.size, MAX_VERSION_BYTES * 4)
  const sha256 = typeof raw.sha256 === 'string' && /^[0-9a-f]{64}$/.test(raw.sha256) ? raw.sha256 : null
  if (!savedAt || !kind || size === null || !sha256) return null
  const version: IndexVersion = { file, savedAt, kind, size, sha256 }
  if (isRecord(raw.branch)) {
    const id = typeof raw.branch.id === 'string' && /^[A-Za-z0-9_-]{1,64}$/.test(raw.branch.id) ? raw.branch.id : null
    const name = text(raw.branch.name, 60)
    if (id && id !== 'main' && name) version.branch = { id, name }
  }
  return version
}

/** manifest.json. Workbook entries that don't fit are dropped and reported. */
export function parseManifest(source: string | Uint8Array, file: string): Parsed<Manifest> {
  const parsed = parseJson(source, file)
  if ('problem' in parsed) return { value: null, problems: [parsed.problem] }
  const json = parsed.json
  if (!isRecord(json)) return { value: null, problems: [{ file, message: 'not a backup manifest' }] }
  const formatProblem = checkFormat(json, MANIFEST_FORMAT, file)
  if (formatProblem) return { value: null, problems: [formatProblem] }
  if (!Array.isArray(json.workbooks)) return { value: null, problems: [{ file, message: 'no list of workbooks' }] }
  const problems: Problem[] = []
  const workbooks: ManifestWorkbook[] = []
  const seen = new Set<string>()
  for (const raw of json.workbooks.slice(0, MAX_MANIFEST_WORKBOOKS)) {
    const entry = parseManifestWorkbook(raw)
    if (!entry || seen.has(entry.folder)) {
      problems.push({ file, message: 'skipped a workbook entry that is not valid' })
      continue
    }
    seen.add(entry.folder)
    workbooks.push(entry)
  }
  if (json.workbooks.length > MAX_MANIFEST_WORKBOOKS) problems.push({ file, message: `lists ${json.workbooks.length} workbooks; only the first ${MAX_MANIFEST_WORKBOOKS} are read` })
  return {
    value: { format: MANIFEST_FORMAT, formatVersion: FORMAT_VERSION, appVersion: text(json.appVersion, 40) ?? 'unknown', updatedAt: isoTime(json.updatedAt) ?? new Date(0).toISOString(), workbooks },
    problems,
  }
}

function parseManifestWorkbook(raw: unknown): ManifestWorkbook | null {
  if (!isRecord(raw)) return null
  const id = text(raw.id, 40)
  const name = text(raw.name)
  const folder = typeof raw.folder === 'string' ? raw.folder : ''
  const versions = count(raw.versions, MAX_INDEX_VERSIONS)
  const bytes = count(raw.bytes, Number.MAX_SAFE_INTEGER)
  const lastSavedAt = isoTime(raw.lastSavedAt)
  if (!id || !/^[0-9a-f]{8}$/.test(id) || name === null || !isSafeSegment(folder, 'dir') || versions === null || bytes === null || !lastSavedAt) return null
  return { id, name: name || 'Untitled', folder, versions, bytes, lastSavedAt }
}
