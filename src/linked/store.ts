/**
 * Where linked entities live while a workbook is open: the
 * `SHEET_LINKED_DATA_PLUGIN` resource, changed only through the mutation
 * registered here. It carries the workbook's `unitId` (so a change marks the
 * document unsaved and undo can replay it), the sheet as `subUnitId` and the
 * changed cells as `key` (so collaboration treats concurrent edits of
 * different cells as independent; src/collab/ot/keyed.ts).
 *
 * A change is a patch: `cells` maps `row_column` to the new entity, or to null
 * to unlink. `replace: true` sets the whole sheet (rows and columns inserted
 * or deleted, see index.ts).
 */
import type { IDisposable, IMutationInfo, Injector } from '@univerjs/presets'
import { CommandType, ICommandService, IResourceManagerService, IUndoRedoService, UniverInstanceType } from '@univerjs/presets'
import {
  emptyLinkedState, isEmptyLinkedState, LINKED_RESOURCE, type LinkedEntity, type LinkedState, readEntity, readLinkedState,
  readSheetEntities, type SheetEntities,
} from './model'

export const SET_LINKED_CELLS_MUTATION = 'linked.mutation.set-cells'

export interface SetLinkedCellsParams {
  unitId: string
  subUnitId: string
  /** The cells changed, comma-separated `row_column` keys (`*` for a whole sheet). */
  key: string
  cells: Record<string, LinkedEntity | null>
  replace?: boolean
}

export type LinkedStoreEvent = { type: 'changed' | 'loaded' | 'unloaded'; unitId: string; sheetId?: string }

export class LinkedStore {
  private readonly states = new Map<string, LinkedState>()
  private readonly listeners = new Set<(event: LinkedStoreEvent) => void>()
  private readonly disposables: IDisposable[] = []
  private readonly commands: ICommandService
  private readonly undoRedo: IUndoRedoService

  constructor(injector: Injector) {
    this.commands = injector.get(ICommandService)
    this.undoRedo = injector.get(IUndoRedoService)
    this.disposables.push(
      this.commands.registerCommand({
        id: SET_LINKED_CELLS_MUTATION,
        type: CommandType.MUTATION,
        handler: (_accessor, params?: SetLinkedCellsParams) => {
          if (!params?.unitId || !params.subUnitId || !params.cells) return false
          this.apply(params)
          return true
        },
      }),
      injector.get(IResourceManagerService).registerPluginResource<LinkedState>({
        pluginName: LINKED_RESOURCE,
        businesses: [UniverInstanceType.UNIVER_SHEET],
        toJson: (unitId) => {
          const state = this.states.get(unitId)
          return state && !isEmptyLinkedState(state) ? JSON.stringify(state) : ''
        },
        parseJson: (json) => {
          try {
            return readLinkedState(json ? JSON.parse(json) : null)
          } catch {
            // A damaged resource costs the links, not the workbook: the cells keep their text.
            return emptyLinkedState()
          }
        },
        onLoad: (unitId, value) => {
          this.states.set(unitId, readLinkedState(value))
          this.emit({ type: 'loaded', unitId })
        },
        onUnLoad: (unitId) => {
          this.states.delete(unitId)
          this.emit({ type: 'unloaded', unitId })
        },
      }),
    )
  }

  private apply(params: SetLinkedCellsParams): void {
    const state = this.states.get(params.unitId) ?? emptyLinkedState()
    const sheet: SheetEntities = params.replace ? {} : { ...(state.sheets[params.subUnitId] ?? {}) }
    const incoming = params.replace ? readSheetEntities(params.cells) : params.cells
    for (const [key, raw] of Object.entries(incoming)) {
      const entity = raw ? readEntity(raw) : null
      if (entity) sheet[key] = entity
      else delete sheet[key]
    }
    const sheets = { ...state.sheets }
    if (Object.keys(sheet).length) sheets[params.subUnitId] = sheet
    else delete sheets[params.subUnitId]
    this.states.set(params.unitId, { version: 1, sheets })
    this.emit({ type: 'changed', unitId: params.unitId, sheetId: params.subUnitId })
  }

  get(unitId: string): LinkedState {
    return this.states.get(unitId) ?? emptyLinkedState()
  }

  sheet(unitId: string, sheetId: string): SheetEntities {
    return this.states.get(unitId)?.sheets[sheetId] ?? {}
  }

  entity(unitId: string, sheetId: string, key: string): LinkedEntity | undefined {
    return this.states.get(unitId)?.sheets[sheetId]?.[key]
  }

  /** Every open workbook's entities (the formula engine's copy holds them all). */
  all(): Record<string, LinkedState> {
    return Object.fromEntries(this.states)
  }

  /** The redo and undo mutations for a patch of one sheet; null when nothing would change. */
  patch(unitId: string, sheetId: string, cells: Record<string, LinkedEntity | null>): { redo: IMutationInfo<SetLinkedCellsParams>; undo: IMutationInfo<SetLinkedCellsParams> } | null {
    const current = this.sheet(unitId, sheetId)
    const after: Record<string, LinkedEntity | null> = {}
    const before: Record<string, LinkedEntity | null> = {}
    for (const [key, entity] of Object.entries(cells)) {
      const old = current[key] ?? null
      if (JSON.stringify(old) === JSON.stringify(entity)) continue
      after[key] = entity
      before[key] = old
    }
    const keys = Object.keys(after).sort().join(',')
    if (!keys) return null
    return {
      redo: { id: SET_LINKED_CELLS_MUTATION, params: { unitId, subUnitId: sheetId, key: keys, cells: after } },
      undo: { id: SET_LINKED_CELLS_MUTATION, params: { unitId, subUnitId: sheetId, key: keys, cells: before } },
    }
  }

  /** The redo and undo mutations that set a whole sheet. */
  replace(unitId: string, sheetId: string, cells: SheetEntities): { redo: IMutationInfo<SetLinkedCellsParams>; undo: IMutationInfo<SetLinkedCellsParams> } {
    return {
      redo: { id: SET_LINKED_CELLS_MUTATION, params: { unitId, subUnitId: sheetId, key: '*', cells, replace: true } },
      undo: { id: SET_LINKED_CELLS_MUTATION, params: { unitId, subUnitId: sheetId, key: '*', cells: this.sheet(unitId, sheetId), replace: true } },
    }
  }

  /**
   * Links or unlinks cells of one sheet as one undo step (unless `undoable: false`).
   * Returns false when nothing changes.
   */
  set(unitId: string, sheetId: string, cells: Record<string, LinkedEntity | null>, options: { undoable?: boolean } = {}): boolean {
    const change = this.patch(unitId, sheetId, cells)
    if (!change) return false
    const ok = this.commands.syncExecuteCommand(change.redo.id, change.redo.params)
    if (ok && options.undoable !== false) this.undoRedo.pushUndoRedo({ unitID: unitId, undoMutations: [change.undo], redoMutations: [change.redo] })
    return ok
  }

  subscribe(listener: (event: LinkedStoreEvent) => void): () => void {
    this.listeners.add(listener)
    return () => this.listeners.delete(listener)
  }

  private emit(event: LinkedStoreEvent): void {
    for (const listener of [...this.listeners]) listener(event)
  }

  dispose(): void {
    this.disposables.forEach((d) => d.dispose())
    this.disposables.length = 0
    this.listeners.clear()
    this.states.clear()
  }
}
