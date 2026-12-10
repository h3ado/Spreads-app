/**
 * Shared state of the workbook-management features on the UI thread: the
 * engine, which dialog is open, and a change signal for the React host.
 */
import type { FUniver, Univer } from '@univerjs/presets'
import { notify } from '../audit/sheet'

export interface Engine {
  univer: Univer
  univerAPI: FUniver
}

export type DialogState =
  | { kind: 'cellStyles' }
  | { kind: 'newCellStyle' }
  | { kind: 'themes' }
  | { kind: 'protectSheet' }
  | { kind: 'protectWorkbook' }
  | { kind: 'allowEditRanges' }
  | { kind: 'password'; title: string; message: string; submit: (password: string) => Promise<string | null> }
  | { kind: 'versions' }
  | { kind: 'templates' }
  | { kind: 'saveTemplate' }
  | { kind: 'customViews' }
  | { kind: 'palette' }
  | { kind: 'shortcuts' }
  | { kind: 'recovery'; savedAt: number; name: string; restore: () => void; discard: () => void }

export class WorkbookController {
  dialog: DialogState | null = null
  private version = 0
  private readonly listeners = new Set<() => void>()

  constructor(readonly engine: Engine) {}

  get api(): FUniver {
    return this.engine.univerAPI
  }

  get injector() {
    return this.engine.univer.__getInjector()
  }

  /** The active workbook's unit id, or null. */
  unitId(): string | null {
    return this.api.getActiveWorkbook()?.getId() ?? null
  }

  open(dialog: DialogState): void {
    this.dialog = dialog
    this.changed()
  }

  close(): void {
    if (!this.dialog) return
    this.dialog = null
    this.changed()
  }

  notify(text: string, kind: 'success' | 'info' | 'warning' | 'error' = 'info'): void {
    notify(this.engine, text, kind)
  }

  readonly subscribe = (listener: () => void): (() => void) => {
    this.listeners.add(listener)
    return () => this.listeners.delete(listener)
  }

  readonly getVersion = (): number => this.version

  changed(): void {
    this.version++
    for (const listener of [...this.listeners]) listener()
  }

  dispose(): void {
    this.listeners.clear()
  }
}
