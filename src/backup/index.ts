/**
 * Backups of Version History to a folder the user chooses (iCloud Drive, Dropbox, any folder),
 * and restoring from one. This module is in the start-up path and stays tiny: it follows new
 * versions (an event from src/workbook/versions, not polling) and loads the rest
 * (./service.ts and its writer) only when a folder is configured — when the page is idle — or
 * when the Backup dialog opens. Layout and rules: ./layout.ts, ./prune.ts, README.txt.
 */
import { onVersionAdded } from '../workbook/versions/events'
import { getBackupSettings, getBackupStatus, setBackupStatus } from './settings'

export { openBackupDialog, onOpenBackupDialog, type BackupTab } from './open'

type Service = import('./service').BackupService
let loading: Promise<Service> | null = null

/** The backup service (a lazy chunk). */
export function loadBackupService(): Promise<Service> {
  loading ??= import('./service').then((m) => {
    const service = m.backupService()
    void service.start()
    return service
  })
  return loading
}

const whenIdle = (run: () => void) => {
  const ric = (globalThis as { requestIdleCallback?: (cb: () => void, o?: { timeout: number }) => number }).requestIdleCallback
  if (ric) ric(run, { timeout: 10_000 })
  else setTimeout(run, 2_000)
}

/** Called once after the grid starts (src/workbook/index.ts). Returns the uninstaller. */
export function installBackup(): () => void {
  const offVersion = onVersionAdded((version) => {
    const settings = getBackupSettings()
    if (!settings.target || !settings.auto) return
    const { docKey, name, savedAt, kind, data, branch, branchName } = version
    void loadBackupService().then((service) => service.enqueue({ docKey, name, savedAt, kind, data, ...(branch ? { branch, branchName } : {}) }))
  })
  // A folder from an earlier session: check (without asking) that the browser still lets us write there.
  if (getBackupSettings().target) whenIdle(() => void loadBackupService())
  else if (typeof window !== 'undefined' && !window.desktop && typeof (window as { showDirectoryPicker?: unknown }).showDirectoryPicker !== 'function') setBackupStatus({ state: 'unsupported' })
  const onHidden = () => {
    if (document.visibilityState === 'hidden' && loading) void loading.then((service) => service.flushPending())
  }
  document.addEventListener('visibilitychange', onHidden)

  if (import.meta.env.DEV) {
    ;(window as unknown as { __backup?: unknown }).__backup = {
      service: loadBackupService,
      status: getBackupStatus,
      settings: getBackupSettings,
      /**
       * Tests only: back up to a folder in the origin-private file system (a real
       * FileSystemDirectoryHandle; Playwright's Chromium can't show the folder picker).
       */
      useFakeFolder: async (name = 'fake-backup-folder') => {
        const root = await navigator.storage.getDirectory()
        const handle = await root.getDirectoryHandle(name, { create: true })
        const service = await loadBackupService()
        await service.useHandle(handle as never)
        return handle.name
      },
      /** Tests only: restore from that folder. */
      useFakeRestoreFolder: async (name = 'fake-backup-folder') => {
        const root = await navigator.storage.getDirectory()
        const handle = await root.getDirectoryHandle(name, { create: true })
        return (await loadBackupService()).useRestoreHandle(handle as never)
      },
      /** Tests only: a file's text in that folder (`dir` '' for the backup root). */
      readFake: async (dir: string, file: string, name = 'fake-backup-folder') => {
        const root = await navigator.storage.getDirectory()
        let folder = await (await root.getDirectoryHandle(name)).getDirectoryHandle('Spreadsheet Backups')
        if (dir) folder = await folder.getDirectoryHandle(dir)
        return (await (await folder.getFileHandle(file)).getFile()).text()
      },
      /** Tests only: names in that folder. */
      listFake: async (dir: string, name = 'fake-backup-folder') => {
        const root = await navigator.storage.getDirectory()
        let folder = await (await root.getDirectoryHandle(name)).getDirectoryHandle('Spreadsheet Backups')
        if (dir) folder = await folder.getDirectoryHandle(dir)
        const names: string[] = []
        for await (const key of (folder as unknown as { keys(): AsyncIterable<string> }).keys()) names.push(key)
        return names.sort()
      },
      /** Tests only: writes what is pending now instead of after the quiet period. */
      flush: async () => (await loadBackupService()).flushPending(),
    }
  }

  return () => {
    offVersion()
    document.removeEventListener('visibilitychange', onHidden)
  }
}
