/**
 * Where notebooks live while a workbook is open: the `SHEET_NOTEBOOK_PLUGIN`
 * resource, changed only through the mutation registered here. Each mutation
 * carries the workbook's `unitId` (so a change marks the document unsaved,
 * undo can replay it and collaboration sends it) and writes ONE notebook as a
 * whole (`key` is the notebook id, so concurrent edits of different notebooks
 * merge and edits of the same one are last-writer-wins; src/collab/ot/keyed.ts).
 * Same pattern as src/checks/store.ts. Stored references follow structure changes
 * (src/notebook/refs.ts through src/refs/follow.ts).
 */
import type { IDisposable, Injector } from '@univerjs/presets'
import { CommandType, ICommandService, IResourceManagerService, IUndoRedoService, UniverInstanceType } from '@univerjs/presets'
import { followReferences } from '../refs/follow'
import { emptyNotebooks, LIMITS, type Notebook, NOTEBOOK_RESOURCE, type NotebooksState, readNotebook, readNotebooks } from './model'
import { moveNotebookRefs } from './refs'

export const SET_NOTEBOOK_MUTATION = 'notebook.mutation.set-notebook'

export interface SetNotebookParams {
  unitId: string
  /** The notebook id. */
  key: string
  /** The notebook as a whole; null deletes it. */
  notebook: Notebook | null
  /** Position among the workbook's notebooks (new or moved notebooks). */
  index?: number
}

export type NotebookStoreEvent = { type: 'changed' | 'loaded' | 'unloaded'; unitId: string; notebookId?: string }

export class NotebookStore {
  private readonly states = new Map<string, NotebooksState>()
  private readonly listeners = new Set<(event: NotebookStoreEvent) => void>()
  private readonly disposables: IDisposable[] = []
  private readonly commands: ICommandService
  private readonly undoRedo: IUndoRedoService

  constructor(injector: Injector) {
    this.commands = injector.get(ICommandService)
    this.undoRedo = injector.get(IUndoRedoService)
    this.disposables.push(
      this.commands.registerCommand({
        id: SET_NOTEBOOK_MUTATION,
        type: CommandType.MUTATION,
        handler: (_accessor, params?: SetNotebookParams) => {
          if (!params?.unitId || typeof params.key !== 'string') return false
          this.apply(params)
          this.emit({ type: 'changed', unitId: params.unitId, notebookId: params.key })
          return true
        },
      }),
      injector.get(IResourceManagerService).registerPluginResource<NotebooksState>({
        pluginName: NOTEBOOK_RESOURCE,
        businesses: [UniverInstanceType.UNIVER_SHEET],
        toJson: (unitId) => {
          const state = this.states.get(unitId)
          return state?.notebooks.length ? JSON.stringify(state) : ''
        },
        parseJson: (json) => {
          try {
            return readNotebooks(json ? JSON.parse(json) : null)
          } catch {
            return emptyNotebooks()
          }
        },
        onLoad: (unitId, value) => {
          this.states.set(unitId, readNotebooks(value))
          this.emit({ type: 'loaded', unitId })
        },
        onUnLoad: (unitId) => {
          this.states.delete(unitId)
          this.emit({ type: 'unloaded', unitId })
        },
      }),
      // References follow inserted/deleted/moved rows, columns and cells, renamed and deleted
      // sheets and renamed tables and columns, in the same undo step as the change (refs.ts).
      followReferences(injector, (event) => {
        const state = this.states.get(event.unitId)
        if (!state?.notebooks.length) return null
        const ctx = event.context(event.workbook.getSheets()[0]?.getSheetId() ?? null)
        const redos: Array<{ id: string; params: SetNotebookParams }> = []
        const undos: Array<{ id: string; params: SetNotebookParams }> = []
        for (const notebook of state.notebooks) {
          const next = moveNotebookRefs(notebook, event.changes, ctx)
          if (next === notebook) continue
          redos.push({ id: SET_NOTEBOOK_MUTATION, params: { unitId: event.unitId, key: notebook.id, notebook: next } })
          undos.push({ id: SET_NOTEBOOK_MUTATION, params: { unitId: event.unitId, key: notebook.id, notebook } })
        }
        return redos.length ? { redos, undos } : null
      }),
    )
  }

  /** Applies a set-notebook mutation (from this session, undo, or a collaborator). */
  private apply(params: SetNotebookParams): void {
    const state = this.get(params.unitId)
    const notebooks = state.notebooks.filter((n) => n.id !== params.key)
    const at = state.notebooks.findIndex((n) => n.id === params.key)
    const next = params.notebook ? readNotebook({ ...params.notebook, id: params.key }) : null
    if (next && notebooks.length < LIMITS.notebooks) {
      const index = typeof params.index === 'number' && Number.isInteger(params.index) ? params.index : at >= 0 ? at : notebooks.length
      notebooks.splice(Math.max(0, Math.min(notebooks.length, index)), 0, next)
    }
    this.states.set(params.unitId, { version: 1, notebooks })
  }

  get(unitId: string): NotebooksState {
    return this.states.get(unitId) ?? emptyNotebooks()
  }

  notebook(unitId: string, notebookId: string): Notebook | null {
    return this.get(unitId).notebooks.find((n) => n.id === notebookId) ?? null
  }

  /**
   * Writes one notebook (null deletes it) as one undo step (`undoable: false`:
   * no undo entry). Returns false when nothing changes.
   */
  set(unitId: string, notebookId: string, notebook: Notebook | null, options: { index?: number; undoable?: boolean } = {}): boolean {
    const state = this.get(unitId)
    const index = state.notebooks.findIndex((n) => n.id === notebookId)
    const before = index >= 0 ? state.notebooks[index] : null
    const after = notebook ? readNotebook({ ...notebook, id: notebookId }) : null
    if (JSON.stringify(before) === JSON.stringify(after) && (options.index === undefined || options.index === index)) return false
    const redo = { id: SET_NOTEBOOK_MUTATION, params: { unitId, key: notebookId, notebook: after, ...(options.index !== undefined ? { index: options.index } : {}) } satisfies SetNotebookParams }
    const undo = { id: SET_NOTEBOOK_MUTATION, params: { unitId, key: notebookId, notebook: before, ...(index >= 0 ? { index } : {}) } satisfies SetNotebookParams }
    const ok = this.commands.syncExecuteCommand(redo.id, redo.params)
    if (ok && options.undoable !== false) this.undoRedo.pushUndoRedo({ unitID: unitId, undoMutations: [undo], redoMutations: [redo] })
    return ok
  }

  subscribe(listener: (event: NotebookStoreEvent) => void): () => void {
    this.listeners.add(listener)
    return () => this.listeners.delete(listener)
  }

  private emit(event: NotebookStoreEvent): void {
    for (const listener of [...this.listeners]) listener(event)
  }

  dispose(): void {
    this.disposables.forEach((d) => d.dispose())
    this.disposables.length = 0
    this.listeners.clear()
    this.states.clear()
  }
}
