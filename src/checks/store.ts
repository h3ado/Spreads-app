/**
 * Where spreadsheet-test rules live while a workbook is open: the
 * `SHEET_CHECKS_PLUGIN` resource, changed only through the mutation registered
 * here (with the workbook's `unitId`, so a change marks the document unsaved
 * and undo can replay it). Same pattern as src/print/store.ts.
 */
import type { IDisposable, Injector } from '@univerjs/presets'
import { CommandType, ICommandService, IResourceManagerService, IUndoRedoService, UniverInstanceType } from '@univerjs/presets'
import { followReferences } from '../refs/follow'
import { moveChecks } from './follow'
import { emptyChecks, CHECKS_RESOURCE, type ChecksState, readChecks } from './model'

export const SET_CHECKS_MUTATION = 'checks.mutation.set-state'

export interface SetChecksParams {
  unitId: string
  state: ChecksState
}

export type ChecksStoreEvent = { type: 'changed' | 'loaded' | 'unloaded'; unitId: string }

export class ChecksStore {
  private readonly states = new Map<string, ChecksState>()
  private readonly listeners = new Set<(event: ChecksStoreEvent) => void>()
  private readonly disposables: IDisposable[] = []
  private readonly commands: ICommandService
  private readonly undoRedo: IUndoRedoService

  constructor(injector: Injector) {
    this.commands = injector.get(ICommandService)
    this.undoRedo = injector.get(IUndoRedoService)
    this.disposables.push(
      this.commands.registerCommand({
        id: SET_CHECKS_MUTATION,
        type: CommandType.MUTATION,
        handler: (_accessor, params?: SetChecksParams) => {
          if (!params?.unitId) return false
          this.states.set(params.unitId, readChecks(params.state))
          this.emit({ type: 'changed', unitId: params.unitId })
          return true
        },
      }),
      injector.get(IResourceManagerService).registerPluginResource<ChecksState>({
        pluginName: CHECKS_RESOURCE,
        businesses: [UniverInstanceType.UNIVER_SHEET],
        toJson: (unitId) => {
          const state = this.states.get(unitId)
          return state?.rules.length ? JSON.stringify(state) : ''
        },
        parseJson: (json) => {
          try {
            return readChecks(json ? JSON.parse(json) : null)
          } catch {
            return emptyChecks()
          }
        },
        onLoad: (unitId, value) => {
          this.states.set(unitId, readChecks(value))
          this.emit({ type: 'loaded', unitId })
        },
        onUnLoad: (unitId) => {
          this.states.delete(unitId)
          this.emit({ type: 'unloaded', unitId })
        },
      }),
      // Rule references follow structure changes in the same undo step (follow.ts).
      followReferences(injector, (event) => {
        const state = this.states.get(event.unitId)
        if (!state?.rules.length) return null
        const next = moveChecks(state, event.changes, (home) => event.context(home))
        if (next === state) return null
        return {
          redos: [{ id: SET_CHECKS_MUTATION, params: { unitId: event.unitId, state: next } satisfies SetChecksParams }],
          undos: [{ id: SET_CHECKS_MUTATION, params: { unitId: event.unitId, state } satisfies SetChecksParams }],
        }
      }),
    )
  }

  get(unitId: string): ChecksState {
    return this.states.get(unitId) ?? emptyChecks()
  }

  /** Every open workbook's rules. */
  all(): ChecksState[] {
    return [...this.states.values()]
  }

  /**
   * Replaces a workbook's rules as one undo step (`undoable: false`: no undo entry).
   * Returns false when nothing changes.
   */
  set(unitId: string, next: ChecksState, options: { undoable?: boolean } = {}): boolean {
    const before = this.get(unitId)
    const after = readChecks(next)
    if (JSON.stringify(before) === JSON.stringify(after)) return false
    const redo = { id: SET_CHECKS_MUTATION, params: { unitId, state: after } satisfies SetChecksParams }
    const undo = { id: SET_CHECKS_MUTATION, params: { unitId, state: before } satisfies SetChecksParams }
    const ok = this.commands.syncExecuteCommand(redo.id, redo.params)
    if (ok && options.undoable !== false) this.undoRedo.pushUndoRedo({ unitID: unitId, undoMutations: [undo], redoMutations: [redo] })
    return ok
  }

  subscribe(listener: (event: ChecksStoreEvent) => void): () => void {
    this.listeners.add(listener)
    return () => this.listeners.delete(listener)
  }

  private emit(event: ChecksStoreEvent): void {
    for (const listener of [...this.listeners]) listener(event)
  }

  dispose(): void {
    this.disposables.forEach((d) => d.dispose())
    this.disposables.length = 0
    this.listeners.clear()
    this.states.clear()
  }
}
