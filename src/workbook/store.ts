/**
 * One workbook-level setting kept in a Univer plugin resource (cell styles,
 * theme, protection, custom views): read from and written to the workbook
 * snapshot, changed only through one mutation that carries the workbook's
 * `unitId`. That mutation is what marks the document unsaved and what
 * undo/redo replays (the same pattern as src/print/store.ts).
 *
 * The mutation replaces the whole value; settings here are small.
 */
import type { IDisposable, Injector } from '@univerjs/presets'
import { CommandType, ICommandService, IResourceManagerService, IUndoRedoService, UniverInstanceType } from '@univerjs/presets'

export interface ResourceStoreOptions<T> {
  /** Resource name inside saved files: never rename. */
  name: `SHEET_${string}_PLUGIN`
  mutationId: string
  empty: () => T
  /** Reads a saved value defensively (a file is input). */
  read: (raw: unknown) => T
  /** Empty values are not written into the snapshot. */
  isEmpty: (value: T) => boolean
}

export interface SetResourceParams<T> {
  unitId: string
  value: T
}

export interface Mutation {
  id: string
  params: object
}

export class ResourceStore<T> {
  private readonly states = new Map<string, T>()
  private readonly listeners = new Set<(unitId: string) => void>()
  private readonly disposables: IDisposable[] = []
  private readonly commands: ICommandService
  private readonly undoRedo: IUndoRedoService

  constructor(injector: Injector, readonly options: ResourceStoreOptions<T>) {
    this.commands = injector.get(ICommandService)
    this.undoRedo = injector.get(IUndoRedoService)
    this.disposables.push(
      this.commands.registerCommand({
        id: options.mutationId,
        type: CommandType.MUTATION,
        handler: (_accessor, params?: SetResourceParams<T>) => {
          if (!params?.unitId) return false
          this.states.set(params.unitId, options.read(params.value))
          this.emit(params.unitId)
          return true
        },
      }),
      injector.get(IResourceManagerService).registerPluginResource<T>({
        pluginName: options.name,
        businesses: [UniverInstanceType.UNIVER_SHEET],
        toJson: (unitId) => {
          const state = this.states.get(unitId)
          return state === undefined || options.isEmpty(state) ? '' : JSON.stringify(state)
        },
        parseJson: (json) => {
          try {
            return options.read(json ? JSON.parse(json) : null)
          } catch {
            // A damaged entry loses only this setting, never the workbook.
            return options.empty()
          }
        },
        onLoad: (unitId, value) => {
          this.states.set(unitId, options.read(value))
          this.emit(unitId)
        },
        onUnLoad: (unitId) => {
          this.states.delete(unitId)
          this.emit(unitId)
        },
      }),
    )
  }

  get(unitId: string): T {
    return this.states.get(unitId) ?? this.options.empty()
  }

  /** Sets the value without a mutation (seeding from imported data; not an edit). */
  seed(unitId: string, value: T): void {
    this.states.set(unitId, value)
    this.emit(unitId)
  }

  /** The redo and undo mutations that would change the value to `next`. */
  mutations(unitId: string, next: T): { redo: Mutation; undo: Mutation } {
    const before = this.get(unitId)
    return {
      redo: { id: this.options.mutationId, params: { unitId, value: next } satisfies SetResourceParams<T> },
      undo: { id: this.options.mutationId, params: { unitId, value: before } satisfies SetResourceParams<T> },
    }
  }

  /** Replaces the value as one undoable step. False when nothing changes. */
  set(unitId: string, next: T): boolean {
    if (JSON.stringify(this.get(unitId)) === JSON.stringify(next)) return false
    const { redo, undo } = this.mutations(unitId, next)
    const ok = this.commands.syncExecuteCommand(redo.id, redo.params)
    if (ok) this.undoRedo.pushUndoRedo({ unitID: unitId, undoMutations: [undo], redoMutations: [redo] })
    return ok
  }

  update(unitId: string, change: (current: T) => T): boolean {
    return this.set(unitId, change(this.get(unitId)))
  }

  subscribe(listener: (unitId: string) => void): () => void {
    this.listeners.add(listener)
    return () => this.listeners.delete(listener)
  }

  private emit(unitId: string): void {
    for (const listener of [...this.listeners]) listener(unitId)
  }

  dispose(): void {
    this.disposables.forEach((d) => d.dispose())
    this.disposables.length = 0
    this.listeners.clear()
    this.states.clear()
  }
}

/** Runs several mutations as one undo step. */
export function runAsOneStep(injector: Injector, unitId: string, steps: Array<{ redo: Mutation[]; undo: Mutation[] }>): boolean {
  const commands = injector.get(ICommandService)
  const redo = steps.flatMap((step) => step.redo)
  const undo = steps.flatMap((step) => step.undo).reverse()
  if (!redo.length) return false
  for (const mutation of redo) commands.syncExecuteCommand(mutation.id, mutation.params)
  injector.get(IUndoRedoService).pushUndoRedo({ unitID: unitId, undoMutations: undo, redoMutations: redo })
  return true
}
