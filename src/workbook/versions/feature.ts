/**
 * Autosave and version history, in IndexedDB on this device.
 *
 * Every `interval` seconds (and when the tab is hidden or closed) a workbook
 * with unsaved changes made since the last autosave is written twice: as a
 * version of its document (thinned: see thinning.ts) and as the recovery copy.
 * An explicit Save adds a kept version and clears the recovery copy, so a
 * recovery copy found at startup is work that was never saved.
 *
 * Each window (desktop app) or tab keeps its own recovery copy, keyed by a session id, and
 * holds a Web Lock of the same name while it is open. At startup only copies whose lock is
 * free are offered: their window closed or crashed. Copies of windows still open are theirs.
 */
import type { FUniver, IDisposable, IWorkbookData } from '@univerjs/presets'
import { CommandType } from '@univerjs/presets'
import { appActions, documentOpener, onDocumentEvent } from '../../app/documents'
import { whenStill } from '../../app/motion'
import { idbAll, idbAvailable, idbDelete, idbGet, idbPut, STORES } from '../idb'
import { currentVersionBranch, emitVersionAdded, setVersionImporter } from './events'
import { versionsToDropTagged } from './thinning'

/** `signoff`: a version signed off in Review › Sign Off (src/audit-trail): pinned, never thinned. */
export type VersionKind = 'auto' | 'save' | 'before-restore' | 'signoff'

export interface VersionRecord {
  id: string
  docKey: string
  name: string
  savedAt: number
  size: number
  kind: VersionKind
  keep?: boolean
  /**
   * The workbook branch this version belongs to (src/branches); absent for the main line,
   * so records written before branches existed stay valid. Thinned per branch.
   */
  branch?: string
  /** The branch's name when the version was written (backups name files with it). */
  branchName?: string
  /** Never thinned: a branch's base or head, needed for merging while the branch exists. */
  pinned?: boolean
  /** What the version marks ("Merged what-if", "Before switching to main"), shown in Version History. */
  label?: string
  data: string
}

export interface RecoveryRecord {
  docKey: string
  name: string
  savedAt: number
  size: number
  data: string
}

/** The single slot used before recovery copies were kept per window; still read as orphaned work. */
const LEGACY_RECOVERY_KEY = 'current'
const RECOVERY_PREFIX = 'session:'
const LOCK_PREFIX = 'spreads-recovery:'

/** This window's recovery key, and the Web Lock it holds while open. */
const SESSION_ID = `${Date.now().toString(36)}-${Math.random().toString(36).slice(2, 10)}`
const RECOVERY_KEY = `${RECOVERY_PREFIX}${SESSION_ID}`

interface LockManagerLike {
  request(name: string, callback: () => Promise<unknown>): Promise<unknown>
  query(): Promise<{ held?: Array<{ name?: string }> }>
}
const lockManager = (): LockManagerLike | null => (globalThis.navigator as { locks?: LockManagerLike } | undefined)?.locks ?? null

let sessionLockHeld = false
/** Holds this window's lock until the page goes away, so other windows know its copy is live. */
function holdSessionLock(): void {
  const locks = lockManager()
  if (!locks || sessionLockHeld) return
  sessionLockHeld = true
  void locks.request(`${LOCK_PREFIX}${SESSION_ID}`, () => new Promise(() => undefined)).catch(() => undefined)
}

/**
 * The newest recovery copy left by a window that is no longer open. Without the Web Locks API
 * there is no way to tell, so every other window's copy counts (the old behaviour).
 */
export async function findOrphanedRecovery(records: RecoveryRecord[], ownKey: string, locks: LockManagerLike | null): Promise<RecoveryRecord | null> {
  let live = new Set<string>()
  if (locks) {
    try {
      const state = await locks.query()
      live = new Set((state.held ?? []).map((lock) => lock.name ?? '').filter((name) => name.startsWith(LOCK_PREFIX)).map((name) => `${RECOVERY_PREFIX}${name.slice(LOCK_PREFIX.length)}`))
    } catch {
      // Treat every other copy as orphaned.
    }
  }
  const orphans = records.filter((record) => record.docKey !== ownKey && (record.docKey === LEGACY_RECOVERY_KEY || record.docKey.startsWith(RECOVERY_PREFIX)) && !live.has(record.docKey))
  return orphans.sort((a, b) => b.savedAt - a.savedAt)[0] ?? null
}
export const DEFAULT_AUTOSAVE_SECONDS = 30
const INTERVAL_KEY = 'spreadsheet.autosaveSeconds'

export const docKeyOf = (name: string) => `doc:${name}`

export class VersionsFeature {
  private readonly disposables: IDisposable[] = []
  private timer: ReturnType<typeof setInterval> | null = null
  /** Mutations since the last autosave. */
  private changes = 0
  private loads = 0
  private saving: Promise<void> | null = null
  /** A timed autosave waiting for the user to stop scrolling or dragging. */
  private waiting: (() => void) | null = null
  /** The recovery copy found at startup, before this session wrote anything. */
  readonly startupRecovery: Promise<RecoveryRecord | null>
  lastAutosave: number | null = null
  lastError: string | null = null

  constructor(private readonly api: FUniver) {
    holdSessionLock()
    this.startupRecovery = idbAvailable()
      ? idbAll<RecoveryRecord>(STORES.recovery).then((records) => findOrphanedRecovery(records, RECOVERY_KEY, lockManager())).catch(() => null)
      : Promise.resolve(null)
    this.disposables.push(api.addEvent(api.Event.CommandExecuted, ({ type, options }) => {
      if (type === CommandType.MUTATION && !options?.onlyLocal) this.changes++
    }))
    const offDocuments = onDocumentEvent((event) => {
      if (event.type === 'saved') void this.recordSave()
      else {
        this.changes = 0
        // The first load is the blank workbook at startup: keep the recovery copy for the prompt.
        if (this.loads++ > 0) void this.clearRecovery()
      }
    })
    this.disposables.push({ dispose: offDocuments })
    const onHidden = () => {
      if (document.visibilityState === 'hidden') void this.autosave()
    }
    const onUnload = () => void this.autosave()
    document.addEventListener('visibilitychange', onHidden)
    window.addEventListener('pagehide', onUnload)
    window.addEventListener('beforeunload', onUnload)
    this.disposables.push({
      dispose: () => {
        document.removeEventListener('visibilitychange', onHidden)
        window.removeEventListener('pagehide', onUnload)
        window.removeEventListener('beforeunload', onUnload)
      },
    })
    this.setInterval(this.interval())
    // Restoring from a backup folder (src/backup) adds versions through the same path; they are
    // kept through the hourly/daily thinning (still within the overall limit).
    setVersionImporter((version) => this.addVersion({ ...version, branch: version.branch?.id, branchName: version.branch?.name }, true).then(() => undefined))
  }

  interval(): number {
    const stored = Number(globalThis.localStorage?.getItem(INTERVAL_KEY))
    return Number.isFinite(stored) && stored >= 5 ? stored : DEFAULT_AUTOSAVE_SECONDS
  }

  /** Autosave period in seconds (0 turns autosave off). */
  setInterval(seconds: number): void {
    if (this.timer) clearInterval(this.timer)
    this.timer = null
    if (seconds > 0) {
      globalThis.localStorage?.setItem(INTERVAL_KEY, String(seconds))
      // Copying a big workbook takes a few hundred ms: the timed save waits until the user is not
      // scrolling or dragging and the page is idle, so it never lands as a hitch mid-gesture.
      // Saves when the page is hidden or closed (above) still happen at once.
      this.timer = setInterval(() => {
        if (this.waiting) return
        this.waiting = whenStill(() => {
          this.waiting = null
          void this.autosave()
        })
      }, seconds * 1000)
    }
  }

  private snapshot(): { name: string; data: string } | null {
    const workbook = this.api.getActiveWorkbook()
    const info = appActions()?.info()
    if (!workbook) return null
    return { name: info?.name ?? workbook.getWorkbook().name ?? 'Untitled', data: JSON.stringify(workbook.save()) }
  }

  /** Writes a version and the recovery copy if there are unsaved changes since the last autosave. */
  async autosave(force = false): Promise<boolean> {
    if (!idbAvailable()) return false
    const info = appActions()?.info()
    if (!force && (!this.changes || (info && !info.dirty))) return false
    if (this.saving) await this.saving
    const snap = this.snapshot()
    if (!snap) return false
    this.changes = 0
    const now = Date.now()
    const docKey = docKeyOf(snap.name)
    this.saving = (async () => {
      try {
        await idbPut<RecoveryRecord>(STORES.recovery, { docKey: RECOVERY_KEY, name: snap.name, savedAt: now, size: snap.data.length, data: snap.data })
        await this.addVersion({ docKey, name: snap.name, kind: 'auto', data: snap.data, savedAt: now })
        this.lastAutosave = now
        this.lastError = null
      } catch (error) {
        this.lastError = error instanceof Error ? error.message : String(error)
      }
    })()
    await this.saving
    this.saving = null
    return !this.lastError
  }

  private async addVersion(entry: { docKey: string; name: string; kind: VersionKind; data: string; savedAt: number; branch?: string; branchName?: string }, keep = entry.kind !== 'auto'): Promise<VersionRecord> {
    // Versions written while a branch is current belong to that branch (imports say so themselves).
    const tag = 'branch' in entry ? (entry.branch ? { branch: entry.branch, branchName: entry.branchName ?? entry.branch } : {}) : currentVersionBranch()
    const { branch: _branch, branchName: _branchName, ...rest } = entry
    void _branch
    void _branchName
    const record: VersionRecord = { id: `${entry.savedAt.toString(36)}-${Math.random().toString(36).slice(2, 8)}`, size: entry.data.length, ...(keep ? { keep: true } : {}), ...(entry.kind === 'signoff' ? { pinned: true } : {}), ...rest, ...tag }
    await idbPut(STORES.versions, record)
    // Backups to a folder follow new versions through this event (they run later, off this path).
    emitVersionAdded(record)
    const all = await idbAll<VersionRecord>(STORES.versions, { name: 'docKey', value: entry.docKey })
    for (const id of versionsToDropTagged(all, Date.now())) await idbDelete(STORES.versions, id)
    return record
  }

  private async recordSave(): Promise<void> {
    const snap = this.snapshot()
    this.changes = 0
    if (!snap || !idbAvailable()) return
    try {
      await this.addVersion({ docKey: docKeyOf(snap.name), name: snap.name, kind: 'save', data: snap.data, savedAt: Date.now() })
      await this.clearRecovery()
    } catch {
      // Storage full or unavailable: saving the file itself already worked.
    }
  }

  /** Deletes this window's recovery copy, or another one by its key (a recovered or discarded orphan). */
  async clearRecovery(key: string = RECOVERY_KEY): Promise<void> {
    if (idbAvailable()) await idbDelete(STORES.recovery, key).catch(() => undefined)
  }

  /** Versions of the open document, newest first, without their data. */
  async list(): Promise<Array<Omit<VersionRecord, 'data'>>> {
    const name = appActions()?.info().name ?? this.api.getActiveWorkbook()?.getWorkbook().name ?? 'Untitled'
    const all = await idbAll<VersionRecord>(STORES.versions, { name: 'docKey', value: docKeyOf(name) })
    return all.sort((a, b) => b.savedAt - a.savedAt).map(({ data: _data, ...rest }) => {
      void _data
      return rest
    })
  }

  async load(id: string): Promise<Partial<IWorkbookData> | null> {
    const record = await idbGet<VersionRecord>(STORES.versions, id)
    return record ? (JSON.parse(record.data) as Partial<IWorkbookData>) : null
  }

  /** The open workbook's snapshot (for Compare). */
  current(): Partial<IWorkbookData> | null {
    return (this.api.getActiveWorkbook()?.save() as Partial<IWorkbookData> | undefined) ?? null
  }

  /**
   * Restores a version into the open document. The current contents are kept
   * first as a "before restore" version, so restoring can itself be undone
   * from the history.
   */
  async restore(id: string): Promise<boolean> {
    const data = await this.load(id)
    const snap = this.snapshot()
    const actions = appActions()
    if (!data || !actions) return false
    if (snap) await this.addVersion({ docKey: docKeyOf(snap.name), name: snap.name, kind: 'before-restore', data: snap.data, savedAt: Date.now() })
    return actions.replaceContents(data)
  }

  async openAsCopy(id: string, label: string): Promise<boolean> {
    const data = await this.load(id)
    const open = documentOpener()
    if (!data || !open) return false
    return open(data, label)
  }

  async remove(id: string): Promise<void> {
    await idbDelete(STORES.versions, id)
  }

  dispose(): void {
    this.waiting?.()
    this.waiting = null
    setVersionImporter(null)
    if (this.timer) clearInterval(this.timer)
    this.disposables.forEach((d) => d.dispose())
  }
}
