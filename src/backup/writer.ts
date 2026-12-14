/**
 * Writes versions into the backup folder: one .sheet file per version, the workbook's
 * index.json, pruning to the per-workbook limit, the top-level manifest.json and README.txt.
 *
 * Incremental and idempotent: a version whose file (by SHA-256) is already in the workbook's
 * index is skipped, so "Back up now" after a reconnect writes only what is missing. Files go in
 * before the index that lists them, and old files are deleted only after the new index is
 * written, so an interrupted run never leaves an index pointing at a missing new file.
 *
 * No DOM, no IndexedDB: tests/backup/writer.test.ts drives it with an in-memory folder.
 */
import { encodeNativeJson } from '../io'
import { backupKindOf, type HistoryKind, INDEX_FILE, MANIFEST_FILE, README_FILE, readmeText, shortId, versionFileName, workbookFolder } from './layout'
import { emptyIndex, finishIndex, type IndexVersion, type Manifest, manifestEntry, parseIndex, parseManifest, type Problem, toJson, updateManifest, type WorkbookIndex, MAX_JSON_BYTES } from './manifest'
import type { BackupFolder } from './folder'
import { backupsToPrune } from './prune'

/** A version as Version History stores it (src/workbook/versions/feature.ts VersionRecord). */
export interface VersionInput {
  docKey: string
  name: string
  savedAt: number
  kind: HistoryKind
  /** The workbook as JSON (`JSON.stringify(workbook.save())`). */
  data: string
  /** A workbook branch's id and name (src/branches); absent on the main line. */
  branch?: string
  branchName?: string
}

export interface WriteResult {
  written: number
  skipped: number
  pruned: number
  /** Workbooks and total bytes listed in the manifest afterwards. */
  workbooks: number
  bytes: number
  problems: Problem[]
}

export async function sha256Hex(bytes: Uint8Array): Promise<string> {
  const digest = await crypto.subtle.digest('SHA-256', bytes.slice())
  return [...new Uint8Array(digest)].map((b) => b.toString(16).padStart(2, '0')).join('')
}

/** The .sheet file for a stored version: what Save writes. */
export const versionBytes = (data: string) => encodeNativeJson(data)

const decode = (bytes: Uint8Array | null) => (bytes ? new TextDecoder().decode(bytes) : null)
const encode = (text: string) => new TextEncoder().encode(text)

export interface WriterOptions {
  keep: () => number
  appVersion: string
  now?: () => number
}

export class BackupWriter {
  private readonly now: () => number

  constructor(private readonly folder: BackupFolder, private readonly options: WriterOptions) {
    this.now = options.now ?? Date.now
  }

  /** Backs up these versions (any number, any workbooks). */
  async write(versions: readonly VersionInput[]): Promise<WriteResult> {
    const result: WriteResult = { written: 0, skipped: 0, pruned: 0, workbooks: 0, bytes: 0, problems: [] }
    const byDoc = new Map<string, VersionInput[]>()
    for (const version of versions) {
      const list = byDoc.get(version.docKey) ?? []
      list.push(version)
      byDoc.set(version.docKey, list)
    }
    let manifest = await this.readManifest(result.problems)
    for (const [docKey, list] of byDoc) {
      const name = list[list.length - 1].name
      const folderName = workbookFolder(name, docKey)
      const index = await this.writeWorkbook(folderName, docKey, name, list, result)
      manifest = updateManifest(manifest, manifestEntry(index, folderName), folderName, this.options.appVersion, this.now())
    }
    if (!manifest) manifest = updateManifest(null, null, '', this.options.appVersion, this.now())
    await this.folder.write('', MANIFEST_FILE, encode(toJson(manifest)))
    if (!(await this.folder.list('')).some((e) => e.name === README_FILE)) await this.folder.write('', README_FILE, encode(readmeText(this.options.appVersion)))
    result.workbooks = manifest.workbooks.length
    result.bytes = manifest.workbooks.reduce((n, w) => n + w.bytes, 0)
    return result
  }

  private async readManifest(problems: Problem[]): Promise<Manifest | null> {
    const parsed = parseManifest(decode(await this.folder.read('', MANIFEST_FILE, MAX_JSON_BYTES).catch(() => null)) ?? '', MANIFEST_FILE)
    // A missing manifest is normal the first time; a damaged one is rebuilt as workbooks are written.
    if (parsed.value) problems.push(...parsed.problems)
    return parsed.value
  }

  private async readIndex(folderName: string, docKey: string, name: string, problems: Problem[]): Promise<WorkbookIndex> {
    const id = shortId(docKey)
    const fresh = emptyIndex(id, docKey, name, this.now())
    let bytes: Uint8Array | null = null
    try {
      bytes = await this.folder.read(folderName, INDEX_FILE, MAX_JSON_BYTES)
    } catch (error) {
      problems.push({ file: `${folderName}/${INDEX_FILE}`, message: error instanceof Error ? error.message : 'could not be read' })
    }
    if (!bytes) return fresh
    const parsed = parseIndex(bytes, `${folderName}/${INDEX_FILE}`)
    problems.push(...parsed.problems)
    // An index for another document (a name collision on the 8-digit id) or a damaged one starts again; its files stay.
    if (!parsed.value || parsed.value.docKey !== docKey) return fresh
    return { ...parsed.value, name }
  }

  private async writeWorkbook(folderName: string, docKey: string, name: string, versions: VersionInput[], result: WriteResult): Promise<WorkbookIndex> {
    const index = await this.readIndex(folderName, docKey, name, result.problems)
    const shas = new Set(index.versions.map((v) => v.sha256))
    const taken = new Set(index.versions.map((v) => v.file))
    for (const existing of await this.folder.list(folderName)) taken.add(existing.name)
    // New files first (named, hashed, not yet written)…
    const fresh: Array<IndexVersion & { bytes: Uint8Array }> = []
    for (const version of [...versions].sort((a, b) => a.savedAt - b.savedAt)) {
      const bytes = versionBytes(version.data)
      const sha256 = await sha256Hex(bytes)
      if (shas.has(sha256)) {
        result.skipped++
        continue
      }
      const kind = backupKindOf(version.kind)
      const branchName = version.branch ? version.branchName || version.branch : undefined
      const file = versionFileName(version.savedAt, kind, taken, branchName)
      taken.add(file)
      shas.add(sha256)
      fresh.push({ file, savedAt: new Date(version.savedAt).toISOString(), kind, size: bytes.byteLength, sha256, ...(version.branch && branchName ? { branch: { id: version.branch, name: branchName } } : {}), bytes })
    }
    // …then pruning over old and new together, so a version that would be deleted at once is never written.
    const all = [...index.versions, ...fresh]
    const drop = new Set(backupsToPrune(all.map((v) => ({ file: v.file, savedAt: Date.parse(v.savedAt), kind: v.kind })), this.options.keep()))
    const kept: IndexVersion[] = []
    for (const version of index.versions) if (!drop.has(version.file)) kept.push(version)
    for (const { bytes, ...version } of fresh) {
      if (drop.has(version.file)) {
        result.skipped++
        continue
      }
      await this.folder.write(folderName, version.file, bytes)
      kept.push(version)
      result.written++
    }
    const next = finishIndex({ ...index, versions: kept }, this.now())
    await this.folder.write(folderName, INDEX_FILE, encode(toJson(next)))
    for (const version of index.versions) {
      if (!drop.has(version.file)) continue
      try {
        await this.folder.remove(folderName, version.file)
        result.pruned++
      } catch (error) {
        result.problems.push({ file: `${folderName}/${version.file}`, message: `could not be deleted: ${error instanceof Error ? error.message : String(error)}` })
      }
    }
    return next
  }
}
