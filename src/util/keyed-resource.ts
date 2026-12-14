/**
 * A workbook resource holding a map of items by id (`{ version: 1, items: { [id]: T } }`),
 * changed only through one mutation that sets or removes a single item. The mutation carries
 * the workbook's `unitId` (marks the document unsaved, lets undo replay it) and the item `id`,
 * so collaboration treats each item as one keyed value (src/collab/ot/keyed.ts: the mutation
 * id's prefix must be listed there). Used by schedules (src/schedule) and alerts (src/alerts).
 */
import type { IDisposable, IExecutionOptions, Injector } from '@univerjs/presets'
import { CommandType, ICommandService, IResourceManagerService, IUndoRedoService, UniverInstanceType } from '@univerjs/presets'
import { nameUndoEntry } from '../history/undo/recorder'

export interface KeyedResourceOptions<T> {
  resource: `SHEET_${string}_PLUGIN`
  /** e.g. `schedules.mutation.set` */
  mutation: string
  /** Validates one stored item (from a file, a collaborator or undo); null drops it. */
  read(raw: unknown, id: string): T | null
  /** Which fields are definition (not status): a remote change of these is reported as `definitionChanged`. */
  definition(item: T | null): string
  /** At most this many items are kept from a file. */
  max?: number
}

export interface SetItemParams<T> {
  unitId: string
  id: string
  /** null removes it. */
  value: T | null
}

export type KeyedStoreEvent =
  | { type: 'changed'; unitId: string; id: string; remote: boolean; definitionChanged: boolean }
  | { type: 'loaded' | 'unloaded'; unitId: string }

interface Stored<T> {
  version: 1
  items: Record<string, T>
}

const isObject = (value: unknown): value is Record<string, unknown> => typeof value === 'object' && value !== null && !Array.isArray(value)
const ID = /^[A-Za-z0-9_:.-]{1,200}$/

export class KeyedResourceStore<T> {
  private readonly states = new Map<string, Map<string, T>>()
  private readonly listeners = new Set<(event: KeyedStoreEvent) => void>()
  private readonly disposables: IDisposable[] = []
  private readonly commands: ICommandService
  private readonly undoRedo: IUndoRedoService

  constructor(injector: Injector, private readonly options: KeyedResourceOptions<T>) {
    this.commands = injector.get(ICommandService)
    this.undoRedo = injector.get(IUndoRedoService)
    this.disposables.push(
      this.commands.registerCommand({
        id: options.mutation,
        type: CommandType.MUTATION,
        handler: (_accessor, params?: SetItemParams<T>, execution?: IExecutionOptions) => {
          if (!params?.unitId || typeof params.id !== 'string' || !ID.test(params.id)) return false
          const items = this.states.get(params.unitId) ?? new Map<string, T>()
          const before = items.get(params.id) ?? null
          const next = params.value === null || params.value === undefined ? null : options.read(params.value, params.id)
          if (next) items.set(params.id, next)
          else items.delete(params.id)
          this.states.set(params.unitId, items)
          this.emit({
            type: 'changed',
            unitId: params.unitId,
            id: params.id,
            remote: !!execution?.fromCollab,
            definitionChanged: options.definition(before) !== options.definition(next),
          })
          return true
        },
      }),
      injector.get(IResourceManagerService).registerPluginResource<Stored<T>>({
        pluginName: options.resource,
        businesses: [UniverInstanceType.UNIVER_SHEET],
        toJson: (unitId) => {
          const items = this.states.get(unitId)
          return items?.size ? JSON.stringify({ version: 1, items: Object.fromEntries(items) }) : ''
        },
        parseJson: (json) => {
          try {
            return this.parse(json ? JSON.parse(json) : null)
          } catch {
            // A damaged entry loses only this feature's items, never the workbook.
            return { version: 1, items: {} }
          }
        },
        onLoad: (unitId, value) => {
          this.states.set(unitId, new Map(Object.entries(this.parse(value).items)))
          this.emit({ type: 'loaded', unitId })
        },
        onUnLoad: (unitId) => {
          this.states.delete(unitId)
          this.emit({ type: 'unloaded', unitId })
        },
      }),
    )
  }

  /** Validates a stored resource (also used by tests). */
  parse(raw: unknown): Stored<T> {
    const out: Record<string, T> = {}
    const items = isObject(raw) && isObject(raw.items) ? raw.items : {}
    let count = 0
    for (const [id, value] of Object.entries(items)) {
      if (count >= (this.options.max ?? 500)) break
      if (!ID.test(id)) continue
      const item = this.options.read(value, id)
      if (!item) continue
      out[id] = item
      count++
    }
    return { version: 1, items: out }
  }

  list(unitId: string): Array<[string, T]> {
    return [...(this.states.get(unitId) ?? new Map<string, T>())]
  }

  get(unitId: string, id: string): T | null {
    return this.states.get(unitId)?.get(id) ?? null
  }

  /**
   * Sets (or with null removes) one item. `undoable` (default) makes it one undo step named
   * `label`; without, it still marks the workbook unsaved (status after a run). Returns false
   * when nothing changes.
   */
  set(unitId: string, id: string, value: T | null, options: { undoable?: boolean; label?: string } = {}): boolean {
    const before = this.get(unitId, id)
    if (JSON.stringify(before) === JSON.stringify(value)) return false
    const redo = { id: this.options.mutation, params: { unitId, id, value } satisfies SetItemParams<T> }
    const undo = { id: this.options.mutation, params: { unitId, id, value: before } satisfies SetItemParams<T> }
    const ok = this.commands.syncExecuteCommand(redo.id, redo.params)
    if (ok && options.undoable !== false) {
      const item = { unitID: unitId, undoMutations: [undo], redoMutations: [redo] }
      this.undoRedo.pushUndoRedo(item)
      if (options.label) nameUndoEntry(item, options.label)
    }
    return ok
  }

  subscribe(listener: (event: KeyedStoreEvent) => void): () => void {
    this.listeners.add(listener)
    return () => this.listeners.delete(listener)
  }

  private emit(event: KeyedStoreEvent): void {
    for (const listener of [...this.listeners]) listener(event)
  }

  dispose(): void {
    this.disposables.forEach((d) => d.dispose())
    this.disposables.length = 0
    this.listeners.clear()
    this.states.clear()
  }
}
