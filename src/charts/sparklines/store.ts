/**
 * Where sparkline groups live while a workbook is open, and how they get into
 * and out of its file.
 *
 * The state is a Univer plugin resource (`SHEET_SPARKLINE_PLUGIN`), so
 * `workbook.save()` includes it and `createWorkbook` hands it back. It changes
 * only through the one mutation registered here, which carries the workbook's
 * `unitId`: that is what makes a change count as an unsaved edit and lets undo
 * replay it. Loaded at startup, so it stays small.
 */
import type { IDisposable, Injector } from '@univerjs/presets'
import { CommandType, ICommandService, IResourceManagerService, UniverInstanceType } from '@univerjs/presets'
import { emptyState, isEmptyState, readGroup, readState, type SparklineGroup, type SparklineState } from './model'

/** Name of the resource inside a saved workbook. Stored in files: never rename. */
export const SPARKLINE_RESOURCE = 'SHEET_SPARKLINE_PLUGIN'
export const SET_SPARKLINES_MUTATION = 'sparkline.mutation.set-groups'

export interface SetSparklinesParams {
  unitId: string
  subUnitId: string
  groups: SparklineGroup[]
}

export type SparklineStoreEvent =
  | { type: 'groups'; unitId: string; sheetId: string }
  | { type: 'loaded' | 'unloaded'; unitId: string }

export class SparklineStore {
  private readonly states = new Map<string, SparklineState>()
  private readonly listeners = new Set<(event: SparklineStoreEvent) => void>()
  private readonly disposables: IDisposable[] = []

  constructor(injector: Injector) {
    const commands = injector.get(ICommandService)
    this.disposables.push(
      commands.registerCommand({
        id: SET_SPARKLINES_MUTATION,
        type: CommandType.MUTATION,
        handler: (_accessor, params?: SetSparklinesParams) => {
          if (!params) return false
          const state = this.get(params.unitId)
          const sheets = { ...state.sheets }
          const groups = params.groups.map(readGroup).filter((g): g is SparklineGroup => g !== null)
          if (groups.length) sheets[params.subUnitId] = groups
          else delete sheets[params.subUnitId]
          this.states.set(params.unitId, { ...state, sheets })
          this.emit({ type: 'groups', unitId: params.unitId, sheetId: params.subUnitId })
          return true
        },
      }),
      injector.get(IResourceManagerService).registerPluginResource<SparklineState>({
        pluginName: SPARKLINE_RESOURCE,
        businesses: [UniverInstanceType.UNIVER_SHEET],
        toJson: (unitId) => {
          const state = this.states.get(unitId)
          return state && !isEmptyState(state) ? JSON.stringify(state) : ''
        },
        parseJson: (json) => {
          try {
            return readState(json ? JSON.parse(json) : null)
          } catch {
            // A damaged resource costs the sparklines, not the workbook.
            return emptyState()
          }
        },
        onLoad: (unitId, state) => {
          this.states.set(unitId, readState(state))
          this.emit({ type: 'loaded', unitId })
        },
        onUnLoad: (unitId) => {
          this.states.delete(unitId)
          this.emit({ type: 'unloaded', unitId })
        },
      }),
    )
  }

  get(unitId: string): SparklineState {
    return this.states.get(unitId) ?? emptyState()
  }

  groups(unitId: string, sheetId: string): SparklineGroup[] {
    return this.states.get(unitId)?.sheets[sheetId] ?? []
  }

  subscribe(listener: (event: SparklineStoreEvent) => void): () => void {
    this.listeners.add(listener)
    return () => this.listeners.delete(listener)
  }

  private emit(event: SparklineStoreEvent): void {
    for (const listener of [...this.listeners]) listener(event)
  }

  dispose(): void {
    this.disposables.forEach((d) => d.dispose())
    this.disposables.length = 0
    this.listeners.clear()
    this.states.clear()
  }
}
