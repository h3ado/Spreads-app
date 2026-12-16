/**
 * Signing off a version, and checking one later. The snapshot goes into Version History as a
 * pinned record (`kind: 'signoff'`, never thinned, backed up to the backup folder like every
 * version); the workbook keeps only the record (hash + metadata) in its audit-trail resource,
 * so a .sheet carries the chain but not the snapshots.
 *
 * This is a local record, not a cryptographic signature from an identity: anyone with the
 * file could write such a record. What it does prove is narrower and still useful: the saved
 * version still hashes to what was recorded (Verify), and whether the workbook changed since
 * (superseded).
 *
 * Storage is injectable (tests use a Map).
 */
import { idbAll, idbAvailable, idbGet, idbPut, STORES } from '../workbook/idb'
import { emitVersionAdded } from '../workbook/versions/events'
import type { VersionRecord } from '../workbook/versions/feature'
import { type AuditState, cleanText, latestSignOff, newId, type Role, type SignOff, type VerifyResult } from './model'
import { contentSha256, fileSha256 } from './snapshot'

export interface SignOffStorage {
  get(id: string): Promise<VersionRecord | undefined>
  put(record: VersionRecord): Promise<void>
  all(docKey: string): Promise<VersionRecord[]>
}

export const idbSignOffStorage: SignOffStorage = {
  get: (id) => (idbAvailable() ? idbGet<VersionRecord>(STORES.versions, id) : Promise.resolve(undefined)),
  put: async (record) => {
    if (!idbAvailable()) throw new Error('This browser has no storage for versions, so the signed version cannot be kept.')
    await idbPut(STORES.versions, record)
  },
  all: (docKey) => (idbAvailable() ? idbAll<VersionRecord>(STORES.versions, { name: 'docKey', value: docKey }) : Promise.resolve([])),
}

export interface SignOffInput {
  /** The workbook now, as `workbook.save()` gives it. */
  snapshot: Record<string, unknown>
  docKey: string
  docName: string
  label: string
  reviewer: string
  role: Role
  note: string
  /** Sheets the change report wrote (left out of the content hash). */
  excludeSheets?: readonly string[]
  now?: number
}

export const signedLabel = (name: string): string => `${name.replace(/\s+—\s+signed off$/i, '').trim() || 'Workbook'} — signed off`

/**
 * Stores the signed version (or reuses the previous sign-off's, when the content is the same:
 * a chain) and returns the record to add to the workbook. Nothing is written to the workbook here.
 */
export async function createSignOff(input: SignOffInput, state: AuditState, storage: SignOffStorage = idbSignOffStorage, emit: typeof emitVersionAdded = emitVersionAdded): Promise<SignOff> {
  const reviewer = cleanText(input.reviewer, 100).trim()
  if (!reviewer) throw new Error('Enter the reviewer’s name.')
  const at = input.now ?? Date.now()
  const data = JSON.stringify(input.snapshot)
  const contentSha = await contentSha256(input.snapshot, input.excludeSheets)
  const previous = latestSignOff(state)
  const label = cleanText(input.label).trim() || signedLabel(input.docName)
  let versionId = ''
  let sha256 = ''
  let size = 0
  if (previous && previous.contentSha === contentSha) {
    // Same content: reuse the version already signed, so the chain is on one hash.
    const record = await storage.get(previous.versionId).catch(() => undefined)
    if (record && (await fileSha256(record.data)) === previous.sha256) {
      versionId = record.id
      sha256 = previous.sha256
      size = previous.size
    }
  }
  if (!versionId) {
    const record: VersionRecord = {
      id: newId(at),
      docKey: input.docKey,
      name: input.docName,
      savedAt: at,
      size: data.length,
      kind: 'signoff',
      keep: true,
      pinned: true,
      label,
      data,
    }
    await storage.put(record)
    emit(record)
    versionId = record.id
    sha256 = await fileSha256(data)
    size = data.length
  }
  return {
    id: newId(at),
    at,
    label,
    reviewer,
    role: input.role,
    note: cleanText(input.note, 2000),
    sha256,
    contentSha,
    size,
    versionId,
    docName: cleanText(input.docName),
    ...(previous && previous.contentSha === contentSha ? { prev: previous.id } : {}),
  }
}

/** The signed version's record, by id or (copied from a backup, with a new id) by its hash. */
export async function findSignedVersion(signoff: SignOff, docKey: string, storage: SignOffStorage = idbSignOffStorage): Promise<VersionRecord | null> {
  const direct = await storage.get(signoff.versionId).catch(() => undefined)
  if (direct) return direct
  for (const record of await storage.all(docKey).catch(() => [] as VersionRecord[])) {
    if (record.kind !== 'signoff' && record.kind !== 'save') continue
    if ((await fileSha256(record.data)) === signoff.sha256) return record
  }
  return null
}

/** Re-hashes the signed version's bytes: ok, mismatch (changed since), or missing (not on this computer). */
export async function verifySignOff(signoff: SignOff, docKey: string, storage: SignOffStorage = idbSignOffStorage, now = Date.now()): Promise<VerifyResult> {
  const record = await findSignedVersion(signoff, docKey, storage)
  if (!record) return { at: now, result: 'missing' }
  const bytes = await fileSha256(record.data)
  return { at: now, result: bytes === signoff.sha256 ? 'ok' : 'mismatch' }
}
