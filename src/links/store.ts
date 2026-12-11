/**
 * Where the link cache lives while a workbook is open: the `SHEET_LINKS_PLUGIN`
 * resource, changed only through the mutation registered here (with the
 * workbook's `unitId`, so a change marks the document unsaved and undo can
 * replay it). Same pattern as src/print/store.ts.
 */
import type { IDisposable, Injector } from '@univerjs/presets'
import { CommandType, ICommandService, IResourceManagerService, IUndoRedoService, UniverInstanceType } from '@univerjs/presets'
import { emptyLinks, LINKS_RESOURCE, type LinksState, readLinks } from './model'

export const SET_LINKS_MUTATION = 'links.mutation.set-state'

export interface SetLinksParams {
  unitId: string
  state: LinksState
}

export type LinksStoreEvent = { type: 'changed' | 'loaded' | 'unloaded'; unitId: string }

export class LinksStore {
  private readonly states = new Map<string, LinksState>()
  private readonly listeners = new Set<(event: LinksStoreEvent) => void>()
  private readonly disposables: IDisposable[] = []
  private readonly commands: ICommandService
  private readonly undoRedo: IUndoRedoService

  constructor(injector: Injector) {
    this.commands = injector.get(ICommandService)
    this.undoRedo = injector.get(IUndoRedoService)
    this.disposables.push(
      this.commands.registerCommand({
        id: SET_LINKS_MUTATION,
        type: CommandType.MUTATION,
        handler: (_accessor, params?: SetLinksParams) => {
          if (!params?.unitId) return false
          this.states.set(params.unitId, readLinks(params.state))
          this.emit({ type: 'changed', unitId: params.unitId })
          return true
        },
      }),
      injector.get(IResourceManagerService).registerPluginResource<LinksState>({
        pluginName: LINKS_RESOURCE,
        businesses: [UniverInstanceType.UNIVER_SHEET],
        toJson: (unitId) => {
          const state = this.states.get(unitId)
          return state?.books.length ? JSON.stringify(state) : ''
        },
        parseJson: (json) => {
          try {
            return readLinks(json ? JSON.parse(json) : null)
          } catch {
            return emptyLinks()
          }
        },
        onLoad: (unitId, value) => {
          this.states.set(unitId, readLinks(value))
          this.emit({ type: 'loaded', unitId })
        },
        onUnLoad: (unitId) => {
          this.states.delete(unitId)
          this.emit({ type: 'unloaded', unitId })
        },
      }),
    )
  }

  get(unitId: string): LinksState {
    return this.states.get(unitId) ?? emptyLinks()
  }

  /** Every open workbook's links (the formula engine's cache holds them all). */
  all(): LinksState[] {
    return [...this.states.values()]
  }

  /**
   * Replaces a workbook's links. `undoable: false` applies the change without an undo
   * entry (a link entry created because a formula was typed). Returns false when nothing changes.
   */
  set(unitId: string, next: LinksState, options: { undoable?: boolean } = {}): boolean {
    const before = this.get(unitId)
    const after = readLinks(next)
    if (JSON.stringify(before) === JSON.stringify(after)) return false
    const redo = { id: SET_LINKS_MUTATION, params: { unitId, state: after } satisfies SetLinksParams }
    const undo = { id: SET_LINKS_MUTATION, params: { unitId, state: before } satisfies SetLinksParams }
    const ok = this.commands.syncExecuteCommand(redo.id, redo.params)
    if (ok && options.undoable !== false) this.undoRedo.pushUndoRedo({ unitID: unitId, undoMutations: [undo], redoMutations: [redo] })
    return ok
  }

  subscribe(listener: (event: LinksStoreEvent) => void): () => void {
    this.listeners.add(listener)
    return () => this.listeners.delete(listener)
  }

  private emit(event: LinksStoreEvent): void {
    for (const listener of [...this.listeners]) listener(event)
  }

  dispose(): void {
    this.disposables.forEach((d) => d.dispose())
    this.disposables.length = 0
    this.listeners.clear()
    this.states.clear()
  }
}
