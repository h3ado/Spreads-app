/**
 * Backups to a folder the user chose: the glue between Version History (new versions arrive as
 * events, all of them are read for "Back up now"), the folder (browser handle or desktop
 * shell), the writer, the queue and the status the app shows. A lazy chunk: loaded once a
 * folder is configured (when the page is idle) or the Backup dialog opens.
 *
 * Workbook data goes only to the chosen folder (or a .zip the user saves): never anywhere else,
 * never over the network.
 */
import { saveFileAs } from '../app/files'
import { noteHandledError, recordError } from '../diagnostics'
import { APP_VERSION } from '../diagnostics/log'
import { idbAll, idbAvailable, STORES } from '../workbook/idb'
import type { VersionRecord } from '../workbook/versions/feature'
import { versionImporter } from '../workbook/versions/events'
import { backupRootIn, type BackupFolder, desktopFolder, type DesktopBackupBridge, type DirectoryHandleLike, folderPermission, handleFolder, memoryFolder, zipFolder, zipOf } from './folder'
import { formatAgo, formatBytes } from './layout'
import { type Problem } from './manifest'
import { BackupQueue } from './queue'
import { importWorkbook, type ImportResult, readBackupVersion, type RestoreScan, type RestoreVersion, type RestoreWorkbook, scanBackup } from './restore'
import { type BackupStats, getBackupSettings, getBackupStatus, setBackupSettings, setBackupStatus, setReconnectHandler } from './settings'
import { BackupWriter, sha256Hex, type VersionInput, versionBytes } from './writer'

/** The browser's folder picker (Chromium), if there is one. Univer's typings declare it as always present. */
type DirectoryPicker = (options?: { mode?: 'read' | 'readwrite'; id?: string }) => Promise<DirectoryHandleLike>
const directoryPicker = (): DirectoryPicker | null => {
  const picker = typeof window !== 'undefined' ? (window as unknown as { showDirectoryPicker?: unknown }).showDirectoryPicker : undefined
  return typeof picker === 'function' ? (picker.bind(window) as DirectoryPicker) : null
}

// ------------------------------------------------------------------ the folder handle, kept in IndexedDB

const HANDLE_DB = 'spreadsheet-backup'
const HANDLE_STORE = 'handles'
const HANDLE_KEY = 'folder'

function handleDb(): Promise<IDBDatabase> {
  return new Promise((resolve, reject) => {
    const request = indexedDB.open(HANDLE_DB, 1)
    request.onupgradeneeded = () => {
      if (!request.result.objectStoreNames.contains(HANDLE_STORE)) request.result.createObjectStore(HANDLE_STORE)
    }
    request.onsuccess = () => resolve(request.result)
    request.onerror = () => reject(request.error ?? new Error('Could not open browser storage.'))
  })
}

async function handleOp<T>(mode: IDBTransactionMode, op: (store: IDBObjectStore) => IDBRequest<T>): Promise<T> {
  const db = await handleDb()
  try {
    return await new Promise<T>((resolve, reject) => {
      const tx = db.transaction(HANDLE_STORE, mode)
      const request = op(tx.objectStore(HANDLE_STORE))
      tx.oncomplete = () => resolve(request.result)
      tx.onerror = () => reject(tx.error ?? new Error('Browser storage failed.'))
      tx.onabort = () => reject(tx.error ?? new Error('Browser storage failed.'))
    })
  } finally {
    db.close()
  }
}

const loadHandle = () => (idbAvailable() ? handleOp<DirectoryHandleLike | undefined>('readonly', (s) => s.get(HANDLE_KEY) as IDBRequest<DirectoryHandleLike | undefined>).catch(() => undefined) : Promise.resolve(undefined))
const storeHandle = (handle: DirectoryHandleLike | null) => handleOp<unknown>('readwrite', (s) => (handle ? s.put(handle, HANDLE_KEY) : s.delete(HANDLE_KEY)) as IDBRequest<unknown>)

// ------------------------------------------------------------------ platform

const desktopBridge = (): DesktopBackupBridge | null => (typeof window !== 'undefined' ? ((window.desktop as unknown as { backup?: DesktopBackupBridge } | undefined)?.backup ?? null) : null)

const isAbort = (error: unknown) => error instanceof DOMException && error.name === 'AbortError'

/** A short, path-free message for the user and the error log (the log scrubs paths again). */
function messageOf(error: unknown): string {
  if (error instanceof DOMException) {
    if (error.name === 'NotAllowedError' || error.name === 'SecurityError') return 'The browser no longer allows writing to the backup folder.'
    if (error.name === 'NotFoundError') return 'The backup folder was moved or deleted.'
    if (error.name === 'QuotaExceededError') return 'The disk is full.'
    if (error.name === 'NoModificationAllowedError' || error.name === 'InvalidStateError') return 'The backup folder is busy or read only; try again.'
  }
  return error instanceof Error ? error.message : String(error)
}

export interface StatusLine {
  text: string
  kind: 'info' | 'warning' | 'error'
}

/** "Last backup: 2 min ago · 14 workbooks · 37 MB", or what is wrong. */
export function statusLine(now = Date.now()): StatusLine {
  const status = getBackupStatus()
  const settings = getBackupSettings()
  if (status.state === 'unsupported') return { kind: 'warning', text: "Your browser can't write to folders; use the desktop app or Chrome/Edge." }
  if (status.state === 'paused') return { kind: 'warning', text: 'Backup paused — the browser needs your permission again. Click Reconnect.' }
  if (status.state === 'error') return { kind: 'error', text: `Backup failed: ${status.message ?? 'unknown error'}` }
  if (status.state === 'working') return { kind: 'info', text: 'Backing up…' }
  if (!settings.target) return { kind: 'info', text: 'No backup folder chosen.' }
  const last = settings.last
  if (!last) return { kind: 'info', text: 'No backup yet.' }
  return { kind: 'info', text: `Last backup: ${formatAgo(last.at, now)} · ${last.workbooks} workbook${last.workbooks === 1 ? '' : 's'} · ${formatBytes(last.bytes)}` }
}

/** All versions in Version History, as the writer takes them. */
async function allVersions(): Promise<VersionInput[]> {
  if (!idbAvailable()) return []
  const records = await idbAll<VersionRecord>(STORES.versions)
  return records.map(({ docKey, name, savedAt, kind, data, branch, branchName }) => ({ docKey, name, savedAt, kind, data, ...(branch ? { branch, branchName } : {}) }))
}

export class BackupService {
  private handle: DirectoryHandleLike | null = null
  private folder: BackupFolder | null = null
  private readonly queue = new BackupQueue({ flush: (batch) => this.flush(batch) })
  private started: Promise<void> | null = null
  /** The folder picked for a restore (read only; may be the backup folder). */
  private restoreFolder: { folder: BackupFolder; label: string } | null = null

  /** Whether this browser (or the desktop app) can write to a folder. */
  supported(): boolean {
    return !!desktopBridge() || !!directoryPicker() || !!this.handle
  }

  isDesktop(): boolean {
    return !!desktopBridge()
  }

  /** Reads the stored folder and checks permission without asking (no click needed). */
  start(): Promise<void> {
    this.started ??= this.load()
    return this.started
  }

  private async load(): Promise<void> {
    setReconnectHandler(() => this.reconnect())
    const settings = getBackupSettings()
    const bridge = desktopBridge()
    if (settings.target === 'desktop' && bridge) {
      const folder = await bridge.folder().catch(() => null)
      if (folder) {
        this.folder = desktopFolder(bridge)
        setBackupStatus({ state: 'ready' })
        return
      }
      setBackupSettings({ target: null, folderName: null })
    } else if (settings.target === 'web') {
      const handle = await loadHandle()
      if (handle) {
        this.handle = handle
        await this.checkPermission(false)
        return
      }
      setBackupSettings({ target: null, folderName: null })
    }
    setBackupStatus({ state: this.supported() ? 'off' : 'unsupported' })
  }

  /** Permission for the stored handle; asks only inside a click (`ask`). */
  private async checkPermission(ask: boolean): Promise<boolean> {
    if (!this.handle) return !!this.folder
    let permission: PermissionState
    try {
      permission = await folderPermission(this.handle, ask)
    } catch {
      permission = 'prompt'
    }
    if (permission !== 'granted') {
      this.folder = null
      this.queue.clear()
      setBackupStatus({ state: 'paused' })
      return false
    }
    try {
      const root = await backupRootIn(this.handle, true)
      this.folder = handleFolder(root!)
    } catch (error) {
      this.fail(error)
      return false
    }
    if (getBackupStatus().state === 'paused' || getBackupStatus().state === 'off') setBackupStatus({ state: 'ready' })
    return true
  }

  /** Browser: the system folder picker; desktop: the native one. Then backs up everything. */
  async chooseFolder(): Promise<boolean> {
    await this.start()
    const bridge = desktopBridge()
    if (bridge) {
      const chosen = await bridge.chooseFolder({ purpose: 'backup' })
      if (!chosen) return false
      this.handle = null
      this.folder = desktopFolder(bridge)
      setBackupSettings({ target: 'desktop', folderName: chosen.name, auto: true })
      setBackupStatus({ state: 'ready' })
      await this.backupNow()
      return true
    }
    const picker = directoryPicker()
    if (!picker) return false
    let handle: DirectoryHandleLike
    try {
      handle = await picker({ mode: 'readwrite', id: 'spreadsheet-backup' })
    } catch (error) {
      if (isAbort(error)) return false
      throw error
    }
    await this.useHandle(handle)
    return true
  }

  /** A folder handle to back up to (the picker's, or the e2e tests' private-storage folder). */
  async useHandle(handle: DirectoryHandleLike): Promise<void> {
    await this.start()
    this.handle = handle
    await storeHandle(handle).catch((error: unknown) => recordError('backup', error, { prefix: 'Backup folder could not be remembered:' }))
    setBackupSettings({ target: 'web', folderName: handle.name || 'Folder', auto: true })
    setBackupStatus({ state: 'ready' })
    if (await this.checkPermission(true)) await this.backupNow()
  }

  /** "Backup paused — click to reconnect": asks the browser again (inside the click), then catches up. */
  async reconnect(): Promise<void> {
    if (!this.handle) return
    if (await this.checkPermission(true)) await this.backupNow()
  }

  /** Stops backing up to the folder (its files stay). */
  async forget(): Promise<void> {
    this.queue.clear()
    this.handle = null
    this.folder = null
    await storeHandle(null).catch(() => undefined)
    setBackupSettings({ target: null, folderName: null, last: null })
    setBackupStatus({ state: this.supported() ? 'off' : 'unsupported' })
  }

  /** A version Version History just stored. */
  enqueue(version: VersionInput): void {
    const settings = getBackupSettings()
    if (!settings.target || !settings.auto) return
    if (getBackupStatus().state === 'paused') return
    this.queue.push(version)
  }

  /** Writes what is pending now (page being hidden). */
  flushPending(): Promise<void> {
    return this.queue.flushNow()
  }

  /** Every version in Version History that is not in the folder yet. */
  async backupNow(): Promise<boolean> {
    await this.start()
    this.queue.clear()
    try {
      await this.flush(await allVersions(), true)
    } catch {
      return false
    }
    return getBackupStatus().state === 'ready'
  }

  private async flush(batch: VersionInput[], rethrow = false): Promise<void> {
    if (!(await this.checkPermission(false)) || !this.folder) return
    setBackupStatus({ state: 'working' })
    try {
      const writer = new BackupWriter(this.folder, { keep: () => getBackupSettings().keep, appVersion: APP_VERSION })
      const result = await writer.write(batch)
      const last: BackupStats = { at: Date.now(), workbooks: result.workbooks, bytes: result.bytes }
      setBackupSettings({ last })
      setBackupStatus({ state: 'ready' })
      if (result.problems.length) recordError('backup', new Error(`Backup finished with ${result.problems.length} problem(s): ${result.problems.slice(0, 3).map((p) => p.message).join('; ')}`), { handled: true })
    } catch (error) {
      this.fail(error)
      if (rethrow) throw error
    }
  }

  private fail(error: unknown): void {
    const message = messageOf(error)
    if (error instanceof DOMException && (error.name === 'NotAllowedError' || error.name === 'SecurityError') && this.handle) {
      this.folder = null
      setBackupStatus({ state: 'paused' })
    } else setBackupStatus({ state: 'error', message })
    // The status line tells the user; the log keeps it (scrubbed) for a problem report.
    recordError('backup', error instanceof Error ? error : new Error(message), { prefix: 'Backup failed:' })
    noteHandledError()
  }

  setKeep(keep: number): void {
    setBackupSettings({ keep })
  }

  setAuto(auto: boolean): void {
    setBackupSettings({ auto })
  }

  async openFolder(): Promise<boolean> {
    return (await desktopBridge()?.openFolder()) ?? false
  }

  /** Firefox/Safari: every version in Version History as one .zip with the folder layout, saved where the user chooses. */
  async exportZip(): Promise<string | null> {
    const memory = memoryFolder()
    await new BackupWriter(memory, { keep: () => getBackupSettings().keep, appVersion: APP_VERSION }).write(await allVersions())
    const date = new Date()
    const two = (n: number) => String(n).padStart(2, '0')
    const name = `spreadsheet-backup-${date.getFullYear()}-${two(date.getMonth() + 1)}-${two(date.getDate())}.zip`
    const saved = await saveFileAs(name, await zipOf(memory), 'zip')
    return saved?.name ?? null
  }

  // ------------------------------------------------------------------ restore

  /** The folder to restore from: the backup folder, or one the user picks now (read only). */
  async pickRestoreFolder(source: 'configured' | 'pick'): Promise<string | null> {
    await this.start()
    const bridge = desktopBridge()
    if (source === 'configured') {
      if (bridge && getBackupSettings().target === 'desktop') {
        this.restoreFolder = { folder: desktopFolder(bridge, 'backup'), label: getBackupSettings().folderName ?? 'Backup folder' }
        return this.restoreFolder.label
      }
      if (!this.handle) return null
      if (!(await this.checkPermission(true)) || !this.folder) return null
      this.restoreFolder = { folder: this.folder, label: this.handle.name }
      return this.restoreFolder.label
    }
    if (bridge) {
      const chosen = await bridge.chooseFolder({ purpose: 'restore' })
      if (!chosen) return null
      this.restoreFolder = { folder: desktopFolder(bridge, 'restore'), label: chosen.name }
      return chosen.name
    }
    const picker = directoryPicker()
    if (!picker) return null
    let handle: DirectoryHandleLike
    try {
      handle = await picker({ mode: 'read', id: 'spreadsheet-backup' })
    } catch (error) {
      if (isAbort(error)) return null
      throw error
    }
    return this.useRestoreHandle(handle)
  }

  /** A folder handle to restore from (also the e2e tests' private-storage folder). */
  async useRestoreHandle(handle: DirectoryHandleLike): Promise<string | null> {
    const root = await backupRootIn(handle, false)
    if (!root) throw new Error('There are no backups in that folder.')
    this.restoreFolder = { folder: handleFolder(root), label: handle.name }
    return handle.name
  }

  /** A backup .zip (from Export all versions as .zip) to restore from. */
  async useRestoreZip(name: string, bytes: Uint8Array): Promise<string> {
    this.restoreFolder = { folder: await zipFolder(bytes), label: name }
    return name
  }

  async scan(): Promise<RestoreScan> {
    if (!this.restoreFolder) throw new Error('Choose a backup folder first.')
    try {
      return await scanBackup(this.restoreFolder.folder)
    } catch (error) {
      recordError('backup', error, { prefix: 'Reading the backup folder failed:', handled: true })
      throw new Error(messageOf(error))
    }
  }

  async readVersion(workbook: RestoreWorkbook, version: RestoreVersion) {
    if (!this.restoreFolder) throw new Error('Choose a backup folder first.')
    return readBackupVersion(this.restoreFolder.folder, workbook, version)
  }

  /** Adds all of a workbook's versions to Version History, skipping those already there. */
  async importAll(workbook: RestoreWorkbook): Promise<ImportResult> {
    if (!this.restoreFolder) throw new Error('Choose a backup folder first.')
    const importer = versionImporter()
    if (!importer) throw new Error('Version History is not available.')
    return importWorkbook(this.restoreFolder.folder, workbook, {
      existingShas: async (docKey) => {
        const records = idbAvailable() ? await idbAll<VersionRecord>(STORES.versions, { name: 'docKey', value: docKey }) : []
        const shas = new Set<string>()
        for (const record of records) shas.add(await sha256Hex(versionBytes(record.data)))
        return shas
      },
      add: ({ branch, branchName, ...version }) => importer({ ...version, ...(branch ? { branch: { id: branch, name: branchName ?? branch } } : {}) }),
    })
  }

  restoreLabel(): string | null {
    return this.restoreFolder?.label ?? null
  }

  dispose(): void {
    this.queue.dispose()
    setReconnectHandler(null)
  }
}

export type { Problem }

let service: BackupService | null = null

export function backupService(): BackupService {
  service ??= new BackupService()
  return service
}

/** Whether the browser has a folder picker (Chromium) or this is the desktop app. */
export const canPickFolder = () => !!desktopBridge() || !!directoryPicker()
