/**
 * Plugins that travel with a workbook: the `SHEET_PLUGINS_PLUGIN` resource, changed only
 * through the mutation registered here (it carries the unitId, so a change marks the
 * document unsaved, undo/redo replay it, and collaboration keys it under `plugins.`).
 *
 * Every manifest read from a workbook is checked again (src/plugins/manifest.ts); a bad one
 * is dropped, never the workbook. Nothing here says a plugin may run: that is decided per
 * session (src/plugins/permissions.ts, PluginTrust), never by the file.
 *
 * Eager (it must claim the resource before a workbook loads) and small: the plugin runtime
 * itself is a lazy chunk.
 */
import type { IDisposable, IExecutionOptions, Injector } from '@univerjs/presets'
import { CommandType, ICommandService, IResourceManagerService, IUndoRedoService, UniverInstanceType } from '@univerjs/presets'
import { type PluginManifest, validateManifest } from './manifest'

export const PLUGINS_RESOURCE = 'SHEET_PLUGINS_PLUGIN'
export const SET_PLUGINS_MUTATION = 'plugins.mutation.set-state'
/** Plugins one workbook may carry. */
export const MAX_WORKBOOK_PLUGINS = 20

export interface WorkbookPlugin {
  manifest: PluginManifest
  enabled: boolean
}

export interface WorkbookPluginsState {
  version: 1
  plugins: WorkbookPlugin[]
}

export const emptyPlugins = (): WorkbookPluginsState => ({ version: 1, plugins: [] })

/** Reads the resource's value: every manifest re-validated, unknown fields dropped, duplicates removed. */
export function readPlugins(value: unknown): WorkbookPluginsState {
  const out = emptyPlugins()
  const list = value && typeof value === 'object' && Array.isArray((value as { plugins?: unknown }).plugins) ? (value as { plugins: unknown[] }).plugins : []
  for (const entry of list.slice(0, MAX_WORKBOOK_PLUGINS)) {
    if (!entry || typeof entry !== 'object') continue
    const checked = validateManifest((entry as { manifest?: unknown }).manifest)
    if (!checked.ok || out.plugins.some((p) => p.manifest.id === checked.manifest.id)) continue
    out.plugins.push({ manifest: checked.manifest, enabled: (entry as { enabled?: unknown }).enabled !== false })
  }
  return out
}

export interface SetPluginsParams {
  unitId: string
  state: WorkbookPluginsState
}

export type PluginsStoreEvent = { type: 'changed' | 'loaded' | 'unloaded'; unitId: string; remote?: boolean }

export class WorkbookPluginsStore {
  private readonly states = new Map<string, WorkbookPluginsState>()
  private readonly listeners = new Set<(event: PluginsStoreEvent) => void>()
  private readonly disposables: IDisposable[] = []
  private readonly commands: ICommandService
  private readonly undoRedo: IUndoRedoService

  constructor(injector: Injector) {
    this.commands = injector.get(ICommandService)
    this.undoRedo = injector.get(IUndoRedoService)
    this.disposables.push(
      this.commands.registerCommand({
        id: SET_PLUGINS_MUTATION,
        type: CommandType.MUTATION,
        handler: (_accessor, params?: SetPluginsParams, options?: IExecutionOptions) => {
          if (!params?.unitId || !params.state) return false
          this.states.set(params.unitId, readPlugins(params.state))
          this.emit({ type: 'changed', unitId: params.unitId, ...(options?.fromCollab ? { remote: true } : {}) })
          return true
        },
      }),
      injector.get(IResourceManagerService).registerPluginResource<WorkbookPluginsState>({
        pluginName: PLUGINS_RESOURCE,
        businesses: [UniverInstanceType.UNIVER_SHEET],
        toJson: (unitId) => {
          const state = this.states.get(unitId)
          return state?.plugins.length ? JSON.stringify(state) : ''
        },
        parseJson: (json) => {
          try {
            return readPlugins(json ? JSON.parse(json) : null)
          } catch {
            return emptyPlugins()
          }
        },
        onLoad: (unitId, value) => {
          this.states.set(unitId, readPlugins(value))
          this.emit({ type: 'loaded', unitId })
        },
        onUnLoad: (unitId) => {
          this.states.delete(unitId)
          this.emit({ type: 'unloaded', unitId })
        },
      }),
    )
  }

  get(unitId: string): WorkbookPluginsState {
    return this.states.get(unitId) ?? emptyPlugins()
  }

  /** Whether any loaded workbook carries plugins (decides whether the runtime chunk is needed). */
  anyPlugins(): boolean {
    for (const state of this.states.values()) if (state.plugins.length) return true
    return false
  }

  /** Replaces a workbook's plugins as one undoable step. False when nothing changes. */
  set(unitId: string, next: WorkbookPluginsState): boolean {
    const before = this.get(unitId)
    const after = readPlugins(next)
    if (JSON.stringify(before) === JSON.stringify(after)) return false
    const redo = { id: SET_PLUGINS_MUTATION, params: { unitId, state: after } satisfies SetPluginsParams }
    const undo = { id: SET_PLUGINS_MUTATION, params: { unitId, state: before } satisfies SetPluginsParams }
    const ok = this.commands.syncExecuteCommand(redo.id, redo.params)
    if (ok) this.undoRedo.pushUndoRedo({ unitID: unitId, undoMutations: [undo], redoMutations: [redo] })
    return ok
  }

  update(unitId: string, change: (current: WorkbookPluginsState) => WorkbookPluginsState): boolean {
    return this.set(unitId, change(this.get(unitId)))
  }

  subscribe(listener: (event: PluginsStoreEvent) => void): () => void {
    this.listeners.add(listener)
    return () => this.listeners.delete(listener)
  }

  private emit(event: PluginsStoreEvent): void {
    for (const listener of [...this.listeners]) listener(event)
  }

  dispose(): void {
    this.disposables.forEach((d) => d.dispose())
    this.disposables.length = 0
    this.listeners.clear()
    this.states.clear()
  }
}
