/**
 * Where a workbook's scripts live while it is open: the `SHEET_SCRIPTS_PLUGIN`
 * resource, changed only through the mutation registered here. The mutation
 * carries the workbook's unitId, so a change marks the document unsaved and
 * undo/redo replay it (the same pattern as src/print/store.ts).
 */
import type { IDisposable, Injector } from '@univerjs/presets'
import type { IExecutionOptions } from '@univerjs/presets'
import { CommandType, ICommandService, IResourceManagerService, IUndoRedoService, UniverInstanceType } from '@univerjs/presets'
import { emptyScripts, readScripts, SCRIPTS_RESOURCE, type ScriptsState } from './model'

export const SET_SCRIPTS_MUTATION = 'scripts.mutation.set-state'

export interface SetScriptsParams {
  unitId: string
  state: ScriptsState
}

/**
 * `remote`: the change came from another collaborator (applied with `fromCollab`),
 * not from this user, so permissions given for the old scripts no longer hold.
 */
export type ScriptsStoreEvent = { type: 'changed' | 'loaded' | 'unloaded'; unitId: string; remote?: boolean }

export class ScriptsStore {
  private readonly states = new Map<string, ScriptsState>()
  private readonly listeners = new Set<(event: ScriptsStoreEvent) => void>()
  private readonly disposables: IDisposable[] = []
  private readonly commands: ICommandService
  private readonly undoRedo: IUndoRedoService

  constructor(injector: Injector) {
    this.commands = injector.get(ICommandService)
    this.undoRedo = injector.get(IUndoRedoService)
    this.disposables.push(
      this.commands.registerCommand({
        id: SET_SCRIPTS_MUTATION,
        type: CommandType.MUTATION,
        handler: (_accessor, params?: SetScriptsParams, options?: IExecutionOptions) => {
          if (!params?.unitId || !params.state) return false
          this.states.set(params.unitId, readScripts(params.state))
          this.emit({ type: 'changed', unitId: params.unitId, ...(options?.fromCollab ? { remote: true } : {}) })
          return true
        },
      }),
      injector.get(IResourceManagerService).registerPluginResource<ScriptsState>({
        pluginName: SCRIPTS_RESOURCE,
        businesses: [UniverInstanceType.UNIVER_SHEET],
        toJson: (unitId) => {
          const state = this.states.get(unitId)
          return state && (state.scripts.length || state.timeoutSeconds) ? JSON.stringify(state) : ''
        },
        parseJson: (json) => {
          try {
            return readScripts(json ? JSON.parse(json) : null)
          } catch {
            // A damaged entry loses only the scripts, never the workbook.
            return emptyScripts()
          }
        },
        onLoad: (unitId, value) => {
          this.states.set(unitId, readScripts(value))
          this.emit({ type: 'loaded', unitId })
        },
        onUnLoad: (unitId) => {
          this.states.delete(unitId)
          this.emit({ type: 'unloaded', unitId })
        },
      }),
    )
  }

  get(unitId: string): ScriptsState {
    return this.states.get(unitId) ?? emptyScripts()
  }

  /** Units that have a state (loaded workbooks). */
  units(): string[] {
    return [...this.states.keys()]
  }

  /**
   * Replaces the state as one undoable step. Returns false when nothing
   * changes (no mutation, no undo entry, the document stays saved).
   */
  set(unitId: string, next: ScriptsState): boolean {
    const before = this.get(unitId)
    const after = readScripts(next)
    if (JSON.stringify(before) === JSON.stringify(after)) return false
    const redo = { id: SET_SCRIPTS_MUTATION, params: { unitId, state: after } satisfies SetScriptsParams }
    const undo = { id: SET_SCRIPTS_MUTATION, params: { unitId, state: before } satisfies SetScriptsParams }
    const ok = this.commands.syncExecuteCommand(redo.id, redo.params)
    if (ok) this.undoRedo.pushUndoRedo({ unitID: unitId, undoMutations: [undo], redoMutations: [redo] })
    return ok
  }

  update(unitId: string, change: (current: ScriptsState) => ScriptsState): boolean {
    return this.set(unitId, change(this.get(unitId)))
  }

  subscribe(listener: (event: ScriptsStoreEvent) => void): () => void {
    this.listeners.add(listener)
    return () => this.listeners.delete(listener)
  }

  private emit(event: ScriptsStoreEvent): void {
    for (const listener of [...this.listeners]) listener(event)
  }

  dispose(): void {
    this.disposables.forEach((d) => d.dispose())
    this.disposables.length = 0
    this.listeners.clear()
    this.states.clear()
  }
}
