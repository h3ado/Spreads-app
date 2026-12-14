/**
 * Opens the Report a Problem dialog from anywhere (Help tab, command palette, the status
 * hint, the error screen) without importing it: the app shell listens and loads the dialog's
 * chunk the first time.
 */
export type ReportTab = 'report' | 'log'

type Listener = (tab: ReportTab) => void
const listeners = new Set<Listener>()

export function openReportDialog(tab: ReportTab = 'report'): void {
  for (const listener of [...listeners]) listener(tab)
}

export function onOpenReportDialog(listener: Listener): () => void {
  listeners.add(listener)
  return () => listeners.delete(listener)
}
