/**
 * Where print settings live while a workbook is open, and how they get into
 * and out of its file.
 *
 * The state is the `SHEET_PRINT_SETTINGS_PLUGIN` resource, in the shape the
 * xlsx converter reads and writes (`{ version: 1, sheets: { [sheetId]:
 * PrintSettings } }`, see src/io/xlsx/print.ts), so a sheet's settings go to
 * Excel and back unchanged. It changes only through the one mutation
 * registered here, which carries the workbook's `unitId`: that is what makes
 * an edit mark the document unsaved and lets undo replay it.
 *
 * Settings that came from a file are kept exactly as read until the user
 * changes that sheet; only an edited sheet's entry is normalised.
 */
import type { IDisposable, Injector } from '@univerjs/presets'
import { CommandType, ICommandService, IResourceManagerService, IUndoRedoService, UniverInstanceType } from '@univerjs/presets'
import { PRINT_RESOURCE } from '../io/xlsx/extras'
import { followReferences } from '../refs/follow'
import { movePrintSettings } from './follow'
import { emptyResource, normalizeSettings, type PrintResource, type PrintSettings, readResource } from './model'

export { PRINT_RESOURCE }
export const SET_PRINT_SETTINGS_MUTATION = 'print.mutation.set-sheet-settings'

export interface SetPrintSettingsParams {
  unitId: string
  subUnitId: string
  /** null removes the sheet's settings. */
  settings: PrintSettings | null
}

export type PrintStoreEvent =
  | { type: 'settings'; unitId: string; sheetId: string }
  | { type: 'loaded' | 'unloaded'; unitId: string }

export class PrintStore {
  private readonly states = new Map<string, PrintResource>()
  private readonly listeners = new Set<(event: PrintStoreEvent) => void>()
  private readonly disposables: IDisposable[] = []
  private readonly commands: ICommandService
  private readonly undoRedo: IUndoRedoService

  constructor(injector: Injector) {
    this.commands = injector.get(ICommandService)
    this.undoRedo = injector.get(IUndoRedoService)
    this.disposables.push(
      this.commands.registerCommand({
        id: SET_PRINT_SETTINGS_MUTATION,
        type: CommandType.MUTATION,
        handler: (_accessor, params?: SetPrintSettingsParams) => {
          if (!params?.unitId || !params.subUnitId) return false
          const state = this.get(params.unitId)
          const sheets = { ...state.sheets }
          if (params.settings) sheets[params.subUnitId] = params.settings
          else delete sheets[params.subUnitId]
          this.states.set(params.unitId, { ...state, sheets })
          this.emit({ type: 'settings', unitId: params.unitId, sheetId: params.subUnitId })
          return true
        },
      }),
      injector.get(IResourceManagerService).registerPluginResource<PrintResource>({
        pluginName: PRINT_RESOURCE,
        businesses: [UniverInstanceType.UNIVER_SHEET],
        toJson: (unitId) => {
          const state = this.states.get(unitId)
          return state && Object.keys(state.sheets).length ? JSON.stringify(state) : ''
        },
        parseJson: (json) => {
          try {
            return readResource(json ? JSON.parse(json) : null)
          } catch {
            // A damaged entry loses only the print settings, never the workbook.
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
      // Print areas, titles and manual breaks follow inserted/deleted/moved rows and columns (follow.ts).
      followReferences(injector, (event) => {
        const state = this.states.get(event.unitId)
        if (!state) return null
        const redos: Array<{ id: string; params: SetPrintSettingsParams }> = []
        const undos: Array<{ id: string; params: SetPrintSettingsParams }> = []
        for (const [sheetId, settings] of Object.entries(state.sheets)) {
          const next = movePrintSettings(settings, sheetId, event.changes, event.context(sheetId))
          if (next === settings) continue
          redos.push({ id: SET_PRINT_SETTINGS_MUTATION, params: { unitId: event.unitId, subUnitId: sheetId, settings: next } })
          undos.push({ id: SET_PRINT_SETTINGS_MUTATION, params: { unitId: event.unitId, subUnitId: sheetId, settings } })
        }
        return redos.length ? { redos, undos } : null
      }),
    )
  }

  get(unitId: string): PrintResource {
    return this.states.get(unitId) ?? emptyResource()
  }

  /** The sheet's settings; an empty object for a sheet that has none. */
  settings(unitId: string, sheetId: string): PrintSettings {
    return this.states.get(unitId)?.sheets[sheetId] ?? {}
  }

  /**
   * Replaces a sheet's settings as one undoable step. Returns false when
   * nothing changes (no mutation, no undo entry, the document stays saved).
   */
  set(unitId: string, sheetId: string, next: PrintSettings | null): boolean {
    const before = this.states.get(unitId)?.sheets[sheetId] ?? null
    const after = normalizeSettings(next)
    if (JSON.stringify(before) === JSON.stringify(after)) return false
    const redo = { id: SET_PRINT_SETTINGS_MUTATION, params: { unitId, subUnitId: sheetId, settings: after } satisfies SetPrintSettingsParams }
    const undo = { id: SET_PRINT_SETTINGS_MUTATION, params: { unitId, subUnitId: sheetId, settings: before } satisfies SetPrintSettingsParams }
    const ok = this.commands.syncExecuteCommand(redo.id, redo.params)
    if (ok) this.undoRedo.pushUndoRedo({ unitID: unitId, undoMutations: [undo], redoMutations: [redo] })
    return ok
  }

  /** Changes part of a sheet's settings as one undoable step. */
  update(unitId: string, sheetId: string, change: Partial<PrintSettings> | ((current: PrintSettings) => PrintSettings)): boolean {
    const current = this.settings(unitId, sheetId)
    const next = typeof change === 'function' ? change(current) : { ...current, ...change }
    return this.set(unitId, sheetId, next)
  }

  subscribe(listener: (event: PrintStoreEvent) => void): () => void {
    this.listeners.add(listener)
    return () => this.listeners.delete(listener)
  }

  private emit(event: PrintStoreEvent): void {
    for (const listener of [...this.listeners]) listener(event)
  }

  dispose(): void {
    this.disposables.forEach((d) => d.dispose())
    this.disposables.length = 0
    this.listeners.clear()
    this.states.clear()
  }
}
