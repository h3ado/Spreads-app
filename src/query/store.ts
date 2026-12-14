/**
 * Where queries live while a workbook is open, and how they get into
 * and out of its file: the `SHEET_QUERIES_PLUGIN` resource, changed only
 * through the one mutation registered here. The mutation carries the workbook's
 * `unitId`, which marks the document unsaved and lets undo replay it (same
 * pattern as src/print/store.ts).
 */
import type { IDisposable, IExecutionOptions, IMutationInfo, Injector } from '@univerjs/presets'
import { CommandType, ICommandService, IResourceManagerService, IUndoRedoService, UniverInstanceType } from '@univerjs/presets'
import { definitionKey } from '../connections/model'
import { type Query, QUERIES_RESOURCE, type QueriesResource, emptyResource, readResource } from './model'

export const SET_QUERY_MUTATION = 'query.mutation.set'

export interface SetQueryParams {
  unitId: string
  id: string
  /** null removes the query. */
  query: Query | null
  /** Position when adding (default: at the end). */
  index?: number
}

export type QueryStoreEvent =
  /**
   * `remote`: applied from another collaborator. `definitionChanged`: what it fetches or
   * runs changed (not only its refresh status), see `definitionKey`.
   */
  | { type: 'changed'; unitId: string; id: string; remote?: boolean; definitionChanged?: boolean }
  | { type: 'loaded' | 'unloaded'; unitId: string }

export class QueryStore {
  private readonly states = new Map<string, QueriesResource>()
  private readonly listeners = new Set<(event: QueryStoreEvent) => void>()
  private readonly disposables: IDisposable[] = []
  private readonly commands: ICommandService
  private readonly undoRedo: IUndoRedoService

  constructor(injector: Injector) {
    this.commands = injector.get(ICommandService)
    this.undoRedo = injector.get(IUndoRedoService)
    this.disposables.push(
      this.commands.registerCommand({
        id: SET_QUERY_MUTATION,
        type: CommandType.MUTATION,
        handler: (_accessor, params?: SetQueryParams, options?: IExecutionOptions) => {
          if (!params?.unitId || !params.id) return false
          const state = this.get(params.unitId)
          const queries = [...state.queries]
          const at = queries.findIndex((c) => c.id === params.id)
          const before = at >= 0 ? definitionKey(queries[at]) : null
          if (params.query) {
            const next = { ...params.query, id: params.id }
            if (at >= 0) queries[at] = next
            else queries.splice(Math.min(params.index ?? queries.length, queries.length), 0, next)
          } else if (at >= 0) queries.splice(at, 1)
          this.states.set(params.unitId, { version: 1, queries })
          const after = params.query ? definitionKey({ ...params.query, id: params.id }) : null
          this.emit({ type: 'changed', unitId: params.unitId, id: params.id, ...(options?.fromCollab ? { remote: true } : {}), definitionChanged: before !== after })
          return true
        },
      }),
      injector.get(IResourceManagerService).registerPluginResource<QueriesResource>({
        pluginName: QUERIES_RESOURCE,
        businesses: [UniverInstanceType.UNIVER_SHEET],
        toJson: (unitId) => {
          const state = this.states.get(unitId)
          return state?.queries.length ? JSON.stringify(state) : ''
        },
        parseJson: (json) => {
          try {
            return readResource(json ? JSON.parse(json) : null)
          } catch {
            // A damaged entry loses only the queries, never the workbook.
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

  get(unitId: string): QueriesResource {
    return this.states.get(unitId) ?? emptyResource()
  }

  list(unitId: string): Query[] {
    return this.get(unitId).queries
  }

  query(unitId: string, id: string): Query | null {
    return this.get(unitId).queries.find((c) => c.id === id) ?? null
  }

  /** The mutations that change one query (for callers that bundle them with cell edits in one undo step). */
  mutations(unitId: string, id: string, next: Query | null): { redo: IMutationInfo<SetQueryParams>; undo: IMutationInfo<SetQueryParams> } {
    const state = this.get(unitId)
    const index = state.queries.findIndex((c) => c.id === id)
    const before = index >= 0 ? state.queries[index] : null
    return {
      redo: { id: SET_QUERY_MUTATION, params: { unitId, id, query: next } },
      undo: { id: SET_QUERY_MUTATION, params: { unitId, id, query: before, ...(index >= 0 ? { index } : {}) } },
    }
  }

  /**
   * Replaces (or adds, or with null removes) a query. With `undoable` (the
   * default) it is one undo step; without, it still marks the workbook unsaved
   * (status updates after a refresh). Returns false when nothing changes.
   */
  set(unitId: string, id: string, next: Query | null, options: { undoable?: boolean } = {}): boolean {
    const before = this.query(unitId, id)
    if (JSON.stringify(before) === JSON.stringify(next)) return false
    const { redo, undo } = this.mutations(unitId, id, next)
    const ok = this.commands.syncExecuteCommand(redo.id, redo.params)
    if (ok && options.undoable !== false) this.undoRedo.pushUndoRedo({ unitID: unitId, undoMutations: [undo], redoMutations: [redo] })
    return ok
  }

  update(unitId: string, id: string, change: Partial<Query>, options: { undoable?: boolean } = {}): boolean {
    const current = this.query(unitId, id)
    if (!current) return false
    return this.set(unitId, id, { ...current, ...change }, options)
  }

  subscribe(listener: (event: QueryStoreEvent) => void): () => void {
    this.listeners.add(listener)
    return () => this.listeners.delete(listener)
  }

  private emit(event: QueryStoreEvent): void {
    for (const listener of [...this.listeners]) listener(event)
  }

  dispose(): void {
    this.disposables.forEach((d) => d.dispose())
    this.disposables.length = 0
    this.listeners.clear()
    this.states.clear()
  }
}
