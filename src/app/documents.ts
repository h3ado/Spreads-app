/**
 * How a feature opens a workbook as a new document without knowing about the app
 * shell: the shell (App.tsx) registers an opener that runs its own document
 * lifecycle (unsaved-changes prompt, replacing the workbook, dirty tracking, title).
 */
import type { IWorkbookData } from '@univerjs/presets'

/** Opens `data` as a new, unsaved document named `name`. Returns false if the user kept the current one. */
export type DocumentOpener = (data: Partial<IWorkbookData>, name: string) => boolean

let opener: DocumentOpener | null = null

export function setDocumentOpener(next: DocumentOpener | null): void {
  opener = next
}

/** Null when no shell is listening (a test, a bare grid). */
export function documentOpener(): DocumentOpener | null {
  return opener
}
