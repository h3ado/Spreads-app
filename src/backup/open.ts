/**
 * Opens the Backup dialog from anywhere (Help tab, command palette, Customise, the file bar's
 * status) without importing it: the app shell listens and loads the dialog's chunk.
 */
export type BackupTab = 'backup' | 'restore'

type Listener = (tab: BackupTab) => void
const listeners = new Set<Listener>()

export function openBackupDialog(tab: BackupTab = 'backup'): void {
  for (const listener of [...listeners]) listener(tab)
}

export function onOpenBackupDialog(listener: Listener): () => void {
  listeners.add(listener)
  return () => listeners.delete(listener)
}
