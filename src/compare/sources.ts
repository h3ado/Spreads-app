/**
 * Where the two sides of a compare come from: the open workbook, a file read
 * through src/io (.xlsx, .csv, .sheet and the legacy formats), or a version
 * saved by Version History (IndexedDB, src/workbook/versions).
 */
import type { FUniver, IWorkbookData } from '@univerjs/presets'
import { appActions } from '../app/documents'
import { openFile } from '../app/files'
import { decodeFile } from '../io'
import type { Snapshot } from '../workbook/diff'
import { idbAll, idbAvailable, idbGet, STORES } from '../workbook/idb'
import { docKeyOf, type VersionRecord } from '../workbook/versions/feature'

export interface CompareSource {
  /** Shown in the dialog and the report: "Open workbook", a file name, or a version's time. */
  label: string
  /** `snapshot`: given by another feature (a workbook branch, a merge preview). */
  kind: 'open' | 'file' | 'version' | 'snapshot'
  snapshot: Snapshot
}

export interface VersionInfo {
  id: string
  name: string
  savedAt: number
  kind: string
}

export function openWorkbookSource(api: FUniver): CompareSource | null {
  const workbook = api.getActiveWorkbook()
  if (!workbook) return null
  const name = appActions()?.info().name ?? workbook.getWorkbook().name ?? 'Untitled'
  return { label: `${name} (open)`, kind: 'open', snapshot: workbook.save() as unknown as Snapshot }
}

/** Reads a file's bytes as a compare side. */
export async function fileSource(name: string, bytes: Uint8Array): Promise<CompareSource> {
  const data = await decodeFile(name, bytes)
  return { label: name, kind: 'file', snapshot: data as Snapshot }
}

/** Asks for a file; null when the user cancels. */
export async function pickFileSource(): Promise<CompareSource | null> {
  const file = await openFile()
  return file ? fileSource(file.name, file.bytes) : null
}

/** Saved versions of the open document, newest first. */
export async function listVersions(api: FUniver): Promise<VersionInfo[]> {
  if (!idbAvailable()) return []
  const name = appActions()?.info().name ?? api.getActiveWorkbook()?.getWorkbook().name ?? 'Untitled'
  const all = await idbAll<VersionRecord>(STORES.versions, { name: 'docKey', value: docKeyOf(name) }).catch(() => [] as VersionRecord[])
  return all.sort((a, b) => b.savedAt - a.savedAt).map(({ id, name: label, savedAt, kind }) => ({ id, name: label, savedAt, kind }))
}

export async function versionSource(id: string): Promise<CompareSource | null> {
  const record = await idbGet<VersionRecord>(STORES.versions, id)
  if (!record) return null
  const data = JSON.parse(record.data) as Partial<IWorkbookData>
  return { label: `${record.name}, version of ${new Date(record.savedAt).toLocaleString()}`, kind: 'version', snapshot: data as Snapshot }
}
