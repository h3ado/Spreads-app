/**
 * Opening and closing the audit dialogs through Univer's dialog service.
 * Excel's auditing dialogs are modeless: the user keeps clicking cells while
 * they are open. So no backdrop, and every dialog can be dragged out of the way.
 */
import { IDialogService } from '@univerjs/preset-sheets-core'
import type { Injector } from '@univerjs/presets'

export type DialogName =
  | 'go-to' | 'evaluate' | 'error-checking' | 'error-options' | 'name-manager' | 'name-edit' | 'create-names' | 'apply-names'
  | 'calc-options' | 'circular' | 'go-to-special'

export const DIALOGS: Record<DialogName, { key: string; title: string; width: number }> = {
  'go-to': { key: 'sheet-audit-go-to', title: 'Go To', width: 320 },
  evaluate: { key: 'sheet-audit-evaluate', title: 'Evaluate Formula', width: 520 },
  'error-checking': { key: 'sheet-audit-error-checking', title: 'Error Checking', width: 500 },
  'error-options': { key: 'sheet-audit-error-options', title: 'Error Checking Options', width: 420 },
  'name-manager': { key: 'sheet-audit-name-manager', title: 'Name Manager', width: 640 },
  'name-edit': { key: 'sheet-audit-name-edit', title: 'Name', width: 400 },
  'create-names': { key: 'sheet-audit-create-names', title: 'Create Names from Selection', width: 320 },
  'apply-names': { key: 'sheet-audit-apply-names', title: 'Apply Names', width: 340 },
  'calc-options': { key: 'sheet-audit-calc-options', title: 'Calculation Options', width: 380 },
  circular: { key: 'sheet-audit-circular', title: 'Circular References', width: 360 },
  'go-to-special': { key: 'sheet-audit-go-to-special', title: 'Go To Special', width: 440 },
}

export class DialogHost {
  /** Open dialogs, by name, with the id each was opened under. */
  private readonly opened = new Map<DialogName, string>()
  private count = 0
  private readonly closeListeners = new Set<(name: DialogName) => void>()

  constructor(private readonly injector: Injector) {}

  open(name: DialogName, title?: string): void {
    if (this.opened.has(name)) return
    const { key, title: defaultTitle, width } = DIALOGS[name]
    // A fresh id per opening: Univer keeps a closed dialog's contents mounted under its id, and a
    // reopened dialog must start from the current cell, not from where it was left.
    const id = `${key}-${++this.count}`
    this.opened.set(name, id)
    const service = this.injector.get(IDialogService)
    service.open({
      id,
      title: { title: title ?? defaultTitle },
      children: { label: key },
      width,
      draggable: true,
      mask: false,
      onClose: () => this.close(name),
    })
    // Univer 1.6.3 adds a dialog to the list it already published, so a second dialog opened while
    // another is showing (New from the Name Manager) is never rendered. Closing nothing publishes a
    // fresh copy of the list, which is.
    service.close('')
  }

  close(name: DialogName): void {
    const id = this.opened.get(name)
    if (!id) return
    this.opened.delete(name)
    this.injector.get(IDialogService).close(id)
    for (const listener of [...this.closeListeners]) listener(name)
  }

  closeAll(): void {
    for (const name of [...this.opened.keys()]) this.close(name)
  }

  isOpen(name: DialogName): boolean {
    return this.opened.has(name)
  }

  onClose(listener: (name: DialogName) => void): () => void {
    this.closeListeners.add(listener)
    return () => this.closeListeners.delete(listener)
  }
}
