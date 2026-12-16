/**
 * Branch snapshots in Version History's IndexedDB store (src/workbook/versions): written as
 * ordinary version records tagged with the branch (`branch`, `branchName`; main has none) and
 * `pinned`, so thinning never drops a branch's base or the latest state of a line that is not
 * current. Backups to a folder follow them through `onVersionAdded` like any version.
 *
 * Reading is strict: a record is used only when it belongs to this document and to the
 * branch the metadata says (a workbook from a file can name any id), and a base is checked
 * against the SHA-256 in the metadata when there is one. Snapshots embedded in the opened
 * .sheet (src/io/branch-embed.ts) are found too, and stored on first use.
 *
 * Storage is injectable for tests (`VersionStorage`).
 */
import { embeddedSnapshot } from '../io/branch-embed'
import { idbAll, idbAvailable, idbGet, idbPut, STORES } from '../workbook/idb'
import { emitVersionAdded } from '../workbook/versions/events'
import type { VersionRecord } from '../workbook/versions/feature'
import { MAIN } from './model'

export interface VersionStorage {
  get(id: string): Promise<VersionRecord | undefined>
  put(record: VersionRecord): Promise<void>
  all(docKey: string): Promise<VersionRecord[]>
}

export const idbVersionStorage: VersionStorage = {
  get: (id) => (idbAvailable() ? idbGet<VersionRecord>(STORES.versions, id) : Promise.resolve(undefined)),
  put: async (record) => {
    if (!idbAvailable()) throw new Error('This browser has no storage for versions.')
    await idbPut(STORES.versions, record)
  },
  all: (docKey) => (idbAvailable() ? idbAll<VersionRecord>(STORES.versions, { name: 'docKey', value: docKey }) : Promise.resolve([])),
}

export async function sha256(text: string): Promise<string> {
  const digest = await crypto.subtle.digest('SHA-256', new TextEncoder().encode(text))
  return [...new Uint8Array(digest)].map((b) => b.toString(16).padStart(2, '0')).join('')
}

const tagOf = (line: string) => (line === MAIN ? undefined : line)

export interface SavedSnapshot {
  record: VersionRecord
  sha256: string
}

export class BranchVersions {
  constructor(private readonly storage: VersionStorage = idbVersionStorage, private readonly emit: typeof emitVersionAdded = emitVersionAdded) {}

  /** Stores a pinned snapshot of `line` (`main` or a branch id). */
  async save(entry: { docKey: string; name: string; line: string; lineName: string; data: string; savedAt?: number; label?: string; pinned?: boolean }): Promise<SavedSnapshot> {
    const savedAt = entry.savedAt ?? Date.now()
    const branch = tagOf(entry.line)
    const record: VersionRecord = {
      id: `${savedAt.toString(36)}-${Math.random().toString(36).slice(2, 8)}`,
      docKey: entry.docKey,
      name: entry.name,
      savedAt,
      size: entry.data.length,
      kind: 'save',
      keep: true,
      ...(entry.pinned === false ? {} : { pinned: true }),
      ...(branch ? { branch, branchName: entry.lineName } : {}),
      ...(entry.label ? { label: entry.label } : {}),
      data: entry.data,
    }
    await this.storage.put(record)
    this.emit(record)
    return { record, sha256: await sha256(entry.data) }
  }

  /**
   * A snapshot by id, if it belongs to `docKey` and `line` (`main` or a branch id; `any`
   * accepts a branch's base, which was taken on its parent line). Falls back to a snapshot
   * embedded in the opened file (stored here on first use). `expectSha` checks the content.
   */
  async load(id: string, docKey: string, line: string | 'any', expectSha = ''): Promise<string | null> {
    let record = await this.storage.get(id).catch(() => undefined)
    if (record && (record.docKey !== docKey || (line !== 'any' && (record.branch ?? MAIN) !== line))) record = undefined
    if (!record) {
      const embedded = embeddedSnapshot(id)
      if (!embedded || (line !== 'any' && (embedded.branch ?? MAIN) !== line)) return null
      if (expectSha && (await sha256(embedded.data)) !== expectSha) return null
      record = { id, docKey, name: docKey.replace(/^doc:/, ''), savedAt: embedded.savedAt, size: embedded.data.length, kind: 'save', keep: true, pinned: true, ...(embedded.branch ? { branch: embedded.branch, branchName: embedded.branchName ?? embedded.branch } : {}), data: embedded.data }
      await this.storage.put(record).catch(() => undefined)
      return record.data
    }
    if (expectSha && (await sha256(record.data)) !== expectSha) return null
    return record.data
  }

  /** The record without checks (for embedding: the caller names ids from the workbook's own metadata). */
  async record(id: string, docKey: string): Promise<VersionRecord | null> {
    const record = await this.storage.get(id).catch(() => undefined)
    if (record && record.docKey === docKey) return record
    const embedded = embeddedSnapshot(id)
    return embedded ? { id, docKey, name: docKey, savedAt: embedded.savedAt, size: embedded.data.length, kind: 'save', ...(embedded.branch ? { branch: embedded.branch, branchName: embedded.branchName } : {}), data: embedded.data } : null
  }

  /**
   * Moves the named snapshots to `docKey` (the document was saved under a new name: Version
   * History keys versions by name). `fromDocKey` is the name they were stored under.
   */
  async adopt(ids: Iterable<string>, fromDocKey: string, docKey: string): Promise<number> {
    if (fromDocKey === docKey) return 0
    let moved = 0
    for (const id of ids) {
      const record = await this.storage.get(id).catch(() => undefined)
      if (!record || record.docKey !== fromDocKey) continue
      await this.storage.put({ ...record, docKey, name: docKey.replace(/^doc:/, '') })
      moved++
    }
    return moved
  }

  /**
   * Keeps exactly the snapshots the metadata still needs pinned: pinned records of this
   * document not in `needed` are unpinned (thinning may then drop them like any version).
   */
  async repin(docKey: string, needed: ReadonlySet<string>): Promise<number> {
    let changed = 0
    for (const record of await this.storage.all(docKey).catch(() => [] as VersionRecord[])) {
      // Signed-off versions (src/audit-trail) stay pinned whatever the branches need.
      if (!record.pinned || needed.has(record.id) || record.kind === 'signoff') continue
      const { pinned: _pinned, ...rest } = record
      void _pinned
      await this.storage.put(rest)
      changed++
    }
    return changed
  }
}
