/**
 * Where data connections live while a workbook is open, and how they get into
 * and out of its file: the `SHEET_CONNECTIONS_PLUGIN` resource, changed only
 * through the one mutation registered here. The mutation carries the workbook's
 * `unitId`, which marks the document unsaved and lets undo replay it (same
 * pattern as src/print/store.ts).
 */
import type { IDisposable, IExecutionOptions, IMutationInfo, Injector } from '@univerjs/presets'
import { CommandType, ICommandService, IResourceManagerService, IUndoRedoService, UniverInstanceType } from '@univerjs/presets'
import { type Connection, CONNECTIONS_RESOURCE, type ConnectionsResource, definitionKey, emptyResource, readResource } from './model'

export const SET_CONNECTION_MUTATION = 'connections.mutation.set'

export interface SetConnectionParams {
  unitId: string
  id: string
  /** null removes the connection. */
  connection: Connection | null
  /** Position when adding (default: at the end). */
  index?: number
}

export type ConnectionStoreEvent =
  /**
   * `remote`: applied from another collaborator. `definitionChanged`: what it fetches or
   * runs changed (not only its refresh status), see `definitionKey`.
   */
  | { type: 'changed'; unitId: string; id: string; remote?: boolean; definitionChanged?: boolean }
  | { type: 'loaded' | 'unloaded'; unitId: string }

export class ConnectionStore {
  private readonly states = new Map<string, ConnectionsResource>()
  private readonly listeners = new Set<(event: ConnectionStoreEvent) => void>()
  private readonly disposables: IDisposable[] = []
  private readonly commands: ICommandService
  private readonly undoRedo: IUndoRedoService

  constructor(injector: Injector) {
    this.commands = injector.get(ICommandService)
    this.undoRedo = injector.get(IUndoRedoService)
    this.disposables.push(
      this.commands.registerCommand({
        id: SET_CONNECTION_MUTATION,
        type: CommandType.MUTATION,
        handler: (_accessor, params?: SetConnectionParams, options?: IExecutionOptions) => {
          if (!params?.unitId || !params.id) return false
          const state = this.get(params.unitId)
          const connections = [...state.connections]
          const at = connections.findIndex((c) => c.id === params.id)
          const before = at >= 0 ? definitionKey(connections[at]) : null
          if (params.connection) {
            const next = { ...params.connection, id: params.id }
            if (at >= 0) connections[at] = next
            else connections.splice(Math.min(params.index ?? connections.length, connections.length), 0, next)
          } else if (at >= 0) connections.splice(at, 1)
          this.states.set(params.unitId, { version: 1, connections })
          const after = params.connection ? definitionKey({ ...params.connection, id: params.id }) : null
          this.emit({ type: 'changed', unitId: params.unitId, id: params.id, ...(options?.fromCollab ? { remote: true } : {}), definitionChanged: before !== after })
          return true
        },
      }),
      injector.get(IResourceManagerService).registerPluginResource<ConnectionsResource>({
        pluginName: CONNECTIONS_RESOURCE,
        businesses: [UniverInstanceType.UNIVER_SHEET],
        toJson: (unitId) => {
          const state = this.states.get(unitId)
          return state?.connections.length ? JSON.stringify(state) : ''
        },
        parseJson: (json) => {
          try {
            return readResource(json ? JSON.parse(json) : null)
          } catch {
            // A damaged entry loses only the connections, never the workbook.
            return emptyResource()
          }
        },
        onLoad: (unitId, value) => {
          this.states.set(unitId, readResource(value))
          this.emit({ type: 'loaded', unitId })
        },
        onUnLoad: (unitId) => {
          this.states.delete(unitId)
          this.emit({ type: 'unloaded', unitId })
        },
      }),
    )
  }

  get(unitId: string): ConnectionsResource {
    return this.states.get(unitId) ?? emptyResource()
  }

  list(unitId: string): Connection[] {
    return this.get(unitId).connections
  }

  connection(unitId: string, id: string): Connection | null {
    return this.get(unitId).connections.find((c) => c.id === id) ?? null
  }

  /** The mutations that change one connection (for callers that bundle them with cell edits in one undo step). */
  mutations(unitId: string, id: string, next: Connection | null): { redo: IMutationInfo<SetConnectionParams>; undo: IMutationInfo<SetConnectionParams> } {
    const state = this.get(unitId)
    const index = state.connections.findIndex((c) => c.id === id)
    const before = index >= 0 ? state.connections[index] : null
    return {
      redo: { id: SET_CONNECTION_MUTATION, params: { unitId, id, connection: next } },
      undo: { id: SET_CONNECTION_MUTATION, params: { unitId, id, connection: before, ...(index >= 0 ? { index } : {}) } },
    }
  }

  /**
   * Replaces (or adds, or with null removes) a connection. With `undoable` (the
   * default) it is one undo step; without, it still marks the workbook unsaved
   * (status updates of a failed timed refresh). Returns false when nothing changes.
   */
  set(unitId: string, id: string, next: Connection | null, options: { undoable?: boolean } = {}): boolean {
    const before = this.connection(unitId, id)
    if (JSON.stringify(before) === JSON.stringify(next)) return false
    const { redo, undo } = this.mutations(unitId, id, next)
    const ok = this.commands.syncExecuteCommand(redo.id, redo.params)
    if (ok && options.undoable !== false) this.undoRedo.pushUndoRedo({ unitID: unitId, undoMutations: [undo], redoMutations: [redo] })
    return ok
  }

  update(unitId: string, id: string, change: Partial<Connection>, options: { undoable?: boolean } = {}): boolean {
    const current = this.connection(unitId, id)
    if (!current) return false
    return this.set(unitId, id, { ...current, ...change }, options)
  }

  subscribe(listener: (event: ConnectionStoreEvent) => void): () => void {
    this.listeners.add(listener)
    return () => this.listeners.delete(listener)
  }

  private emit(event: ConnectionStoreEvent): void {
    for (const listener of [...this.listeners]) listener(event)
  }

  dispose(): void {
    this.disposables.forEach((d) => d.dispose())
    this.disposables.length = 0
    this.listeners.clear()
    this.states.clear()
  }
}
