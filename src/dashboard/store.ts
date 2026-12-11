/**
 * The dashboard settings of each open workbook, saved as the
 * SHEET_DASHBOARD_PLUGIN resource and changed only through one mutation (so
 * changes are undoable and reach collaborators).
 */
import type { IDisposable, Injector } from '@univerjs/presets'
import { CommandType, ICommandService, IResourceManagerService, IUndoRedoService, UniverInstanceType } from '@univerjs/presets'
import { DASHBOARD_RESOURCE, type DashboardSettings, DEFAULT_SETTINGS, isDefault, readDashboard } from './model'

export const SET_DASHBOARD_MUTATION = 'dashboard.mutation.set-settings'

interface SetParams {
  unitId: string
  settings: DashboardSettings
}

export class DashboardStore {
  private readonly settings = new Map<string, DashboardSettings>()
  private readonly disposables: IDisposable[] = []
  private readonly listeners = new Set<(event: { type: 'load' | 'change' | 'unload'; unitId: string }) => void>()

  constructor(private readonly injector: Injector) {
    const commands = injector.get(ICommandService)
    this.disposables.push(
      commands.registerCommand({
        id: SET_DASHBOARD_MUTATION,
        type: CommandType.MUTATION,
        handler: (_accessor, params: SetParams) => {
          this.settings.set(params.unitId, readDashboard(params.settings))
          this.emit('change', params.unitId)
          return true
        },
      }),
      injector.get(IResourceManagerService).registerPluginResource<DashboardSettings>({
        pluginName: DASHBOARD_RESOURCE,
        businesses: [UniverInstanceType.UNIVER_SHEET],
        toJson: (unitId) => {
          const value = this.get(unitId)
          return isDefault(value) ? '' : JSON.stringify(value)
        },
        parseJson: (text) => readDashboard(text ? JSON.parse(text) : {}),
        onLoad: (unitId, value) => {
          this.settings.set(unitId, readDashboard(value))
          this.emit('load', unitId)
        },
        onUnLoad: (unitId) => {
          this.settings.delete(unitId)
          this.emit('unload', unitId)
        },
      }),
    )
  }

  dispose(): void {
    this.disposables.forEach((d) => d.dispose())
    this.listeners.clear()
  }

  subscribe(listener: (event: { type: 'load' | 'change' | 'unload'; unitId: string }) => void): () => void {
    this.listeners.add(listener)
    return () => this.listeners.delete(listener)
  }

  private emit(type: 'load' | 'change' | 'unload', unitId: string): void {
    for (const listener of [...this.listeners]) listener({ type, unitId })
  }

  get(unitId: string): DashboardSettings {
    return this.settings.get(unitId) ?? DEFAULT_SETTINGS
  }

  /** Changes a workbook's settings as one undo step. */
  set(unitId: string, next: DashboardSettings): boolean {
    const before = this.get(unitId)
    const clean = readDashboard(next)
    if (JSON.stringify(before) === JSON.stringify(clean)) return false
    const commands = this.injector.get(ICommandService)
    const redo = { id: SET_DASHBOARD_MUTATION, params: { unitId, settings: clean } satisfies SetParams }
    const undo = { id: SET_DASHBOARD_MUTATION, params: { unitId, settings: before } satisfies SetParams }
    if (!commands.syncExecuteCommand(redo.id, redo.params)) return false
    this.injector.get(IUndoRedoService).pushUndoRedo({ unitID: unitId, undoMutations: [undo], redoMutations: [redo] })
    return true
  }
}
