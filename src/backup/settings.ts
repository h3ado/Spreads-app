/**
 * Backup preferences and what the file bar shows about backups. Tiny and in the start-up
 * chunk: the rest of src/backup loads only once a folder is chosen or the dialog opens.
 *
 * Kept per browser in localStorage (`spreadsheet.backup`); the folder itself is a handle in
 * IndexedDB (browser) or a path the desktop shell keeps in its own settings file: never here.
 */
import { clampKeep, DEFAULT_KEEP } from './prune'

export interface BackupStats {
  at: number
  workbooks: number
  bytes: number
}

export interface BackupSettings {
  /** Where the folder is held: a browser handle, the desktop shell, or none chosen. */
  target: 'web' | 'desktop' | null
  /** The folder's own name, for display. */
  folderName: string | null
  /** Back up each new version automatically (on once a folder is chosen). */
  auto: boolean
  /** Versions kept per workbook in the folder (prune.ts). */
  keep: number
  last: BackupStats | null
}

export const BACKUP_SETTINGS_KEY = 'spreadsheet.backup'
export const DEFAULT_BACKUP_SETTINGS: Readonly<BackupSettings> = Object.freeze({ target: null, folderName: null, auto: true, keep: DEFAULT_KEEP, last: null })

const listeners = new Set<() => void>()
let cached: BackupSettings | null = null

function storage(): Pick<Storage, 'getItem' | 'setItem'> | null {
  try {
    return typeof localStorage === 'undefined' ? null : localStorage
  } catch {
    return null
  }
}

/** Stored text → settings; anything odd falls back to the default. */
export function parseBackupSettings(text: string | null): BackupSettings {
  let raw: unknown = null
  try {
    raw = text ? JSON.parse(text) : null
  } catch {
    raw = null
  }
  const r = (typeof raw === 'object' && raw !== null ? raw : {}) as Record<string, unknown>
  const target = r.target === 'web' || r.target === 'desktop' ? r.target : null
  const last = typeof r.last === 'object' && r.last !== null ? (r.last as Record<string, unknown>) : null
  const num = (v: unknown) => (typeof v === 'number' && Number.isFinite(v) && v >= 0 ? v : null)
  return {
    target,
    folderName: target && typeof r.folderName === 'string' ? r.folderName.slice(0, 255) : null,
    auto: typeof r.auto === 'boolean' ? r.auto : true,
    keep: r.keep === undefined ? DEFAULT_KEEP : clampKeep(r.keep),
    last: last && num(last.at) !== null && num(last.workbooks) !== null && num(last.bytes) !== null ? { at: last.at as number, workbooks: last.workbooks as number, bytes: last.bytes as number } : null,
  }
}

export function getBackupSettings(): BackupSettings {
  cached ??= parseBackupSettings(storage()?.getItem(BACKUP_SETTINGS_KEY) ?? null)
  return cached
}

export function setBackupSettings(patch: Partial<BackupSettings>): BackupSettings {
  cached = { ...getBackupSettings(), ...patch }
  cached.keep = clampKeep(cached.keep)
  try {
    storage()?.setItem(BACKUP_SETTINGS_KEY, JSON.stringify(cached))
  } catch {
    // Storage full or blocked: kept for this session.
  }
  for (const listener of [...listeners]) listener()
  return cached
}

export function subscribeBackupSettings(listener: () => void): () => void {
  listeners.add(listener)
  return () => listeners.delete(listener)
}

// ------------------------------------------------------------------ status

/**
 * - off: no folder chosen; unsupported: this browser can't write to folders;
 * - ready: backing up (or idle); working: writing now;
 * - paused: the browser's permission for the folder lapsed: a click reconnects;
 * - error: the last backup failed (message says why).
 */
export type BackupState = 'off' | 'unsupported' | 'ready' | 'working' | 'paused' | 'error'

export interface BackupStatus {
  state: BackupState
  message?: string
}

let status: BackupStatus = { state: 'off' }
const statusListeners = new Set<() => void>()

export function getBackupStatus(): BackupStatus {
  return status
}

export function setBackupStatus(next: BackupStatus): void {
  if (next.state === status.state && next.message === status.message) return
  status = next
  for (const listener of [...statusListeners]) listener()
}

export function subscribeBackupStatus(listener: () => void): () => void {
  statusListeners.add(listener)
  return () => statusListeners.delete(listener)
}

let reconnectHandler: (() => Promise<void>) | null = null

/** The service registers how to ask for the folder again (must run inside the click that asks). */
export function setReconnectHandler(handler: typeof reconnectHandler): void {
  reconnectHandler = handler
}

export function reconnectBackup(): Promise<void> {
  return reconnectHandler ? reconnectHandler() : Promise.resolve()
}
