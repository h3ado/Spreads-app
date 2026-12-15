/**
 * How a feature opens a workbook as a new document without knowing about the app
 * shell: the shell (App.tsx) registers an opener that runs its own document
 * lifecycle (unsaved-changes prompt, replacing the workbook, dirty tracking, title).
 */
import type { IWorkbookData } from '@univerjs/presets'

/**
 * Opens `data` as a new, unsaved document named `name`. Returns false if the user kept the
 * current one. `status` is the message shown after opening (templates say so by default).
 */
export type DocumentOpener = (data: Partial<IWorkbookData>, name: string, status?: string) => boolean

let opener: DocumentOpener | null = null

export function setDocumentOpener(next: DocumentOpener | null): void {
  opener = next
}

/** Null when no shell is listening (a test, a bare grid). */
export function documentOpener(): DocumentOpener | null {
  return opener
}

/** What the shell is showing, for features that keep versions or templates of it. */
export interface DocumentInfo {
  name: string
  dirty: boolean
  /** True once the document has a native file that Save writes back to. */
  saved: boolean
  /** A shared workbook (live collaboration): saved by the server. */
  shared?: boolean
}

/** Shell actions other features (command palette, shortcuts, version history, file handling) can run. */
export interface AppActions {
  newWorkbook(): void
  open(): void
  save(): void
  saveAs(): void
  exportAs(format: 'xlsx' | 'xlsx-password' | 'xlsm' | 'csv' | 'ods' | 'md' | 'md-all' | 'html' | 'parquet'): void
  /** Opens a file's bytes as if picked in Open (used for files the OS hands the installed app). */
  openBytes(name: string, bytes: Uint8Array): Promise<void>
  /** Replaces the open document's contents, keeping its name and file, and marks it unsaved. */
  replaceContents(data: Partial<IWorkbookData>): boolean
  /**
   * Shows a shared workbook (src/collab): `unitId` is the id every collaborator
   * gives it. It is saved by the collaboration server, so it is never marked
   * unsaved. Called again on a resync with the server's state.
   */
  openShared(data: Partial<IWorkbookData>, options: { name: string; unitId: string }): void
  /** Asks before replacing a document with unsaved changes; true to go ahead. */
  confirmDiscard(): boolean
  info(): DocumentInfo
}

export type DocumentEvent = { type: 'loaded' | 'saved'; name: string; shared?: boolean }

let actions: AppActions | null = null
const documentListeners = new Set<(event: DocumentEvent) => void>()

export function setAppActions(next: AppActions | null): void {
  actions = next
}

/** Null when no shell is listening. */
export function appActions(): AppActions | null {
  return actions
}

export function emitDocumentEvent(event: DocumentEvent): void {
  for (const listener of [...documentListeners]) listener(event)
}

export function onDocumentEvent(listener: (event: DocumentEvent) => void): () => void {
  documentListeners.add(listener)
  return () => documentListeners.delete(listener)
}
