/**
 * Whether the notebook page is showing, which notebook, and read/edit mode.
 * Per window, never saved. Tiny and eager (the ribbon button and the sheet-bar
 * tab read it); the page itself is lazy.
 */
export interface NotebookUi {
  open: boolean
  /** The workbook the page belongs to. */
  unitId: string | null
  /** Notebook shown; null: the workbook's first notebook. */
  notebookId: string | null
  mode: 'read' | 'edit'
  /** The page is hidden while the user selects a range on a sheet for a block. */
  picking: boolean
}

export class NotebookUiState {
  state: NotebookUi = { open: false, unitId: null, notebookId: null, mode: 'edit', picking: false }
  private readonly listeners = new Set<() => void>()

  subscribe = (listener: () => void): (() => void) => {
    this.listeners.add(listener)
    return () => this.listeners.delete(listener)
  }

  set(patch: Partial<NotebookUi>): void {
    this.state = { ...this.state, ...patch }
    for (const listener of [...this.listeners]) listener()
  }

  open(notebookId?: string | null): void {
    this.set({ open: true, picking: false, ...(notebookId !== undefined ? { notebookId } : {}) })
  }

  close(): void {
    if (this.state.open || this.state.picking) this.set({ open: false, picking: false })
  }
}
