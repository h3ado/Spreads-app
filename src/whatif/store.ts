/**
 * Where data tables and scenarios live while a workbook is open, and how they
 * get into and out of its file.
 *
 * The state is a Univer plugin resource, so `workbook.save()` includes it and
 * `createWorkbook` hands it back. It changes only through the two mutations
 * registered here; both carry the workbook's `unitId`, which is what makes a
 * change count as an unsaved edit. This file is loaded at startup (a workbook
 * opened from a file must find the resource hook in place), so it stays small:
 * no calculation, no UI.
 */
import type { IDisposable, Injector } from '@univerjs/presets'
import { CommandType, ICommandService, IResourceManagerService, UniverInstanceType } from '@univerjs/presets'
import type { DataTable } from './datatable'
import { followStructure } from '../util/follow-structure'
import { emptyState, isEmptyState, readState, type Scenario, shiftScenarios, type WhatIfState } from './state'

/** Name of the resource inside a saved workbook. Stored in files: never rename. */
export const WHATIF_RESOURCE = 'SHEET_WHATIF_PLUGIN'
export const SET_DATA_TABLES_MUTATION = 'whatif.mutation.set-data-tables'
export const SET_SCENARIOS_MUTATION = 'whatif.mutation.set-scenarios'

export interface SetDataTablesParams {
  unitId: string
  subUnitId: string
  tables: DataTable[]
}

export interface SetScenariosParams {
  unitId: string
  subUnitId: string
  scenarios: Scenario[]
}

export type StoreEvent =
  | { type: 'tables' | 'scenarios'; unitId: string; sheetId: string }
  | { type: 'loaded' | 'unloaded'; unitId: string }

export class WhatIfStore {
  private readonly states = new Map<string, WhatIfState>()
  private readonly listeners = new Set<(event: StoreEvent) => void>()
  private readonly disposables: IDisposable[] = []

  constructor(injector: Injector) {
    const commands = injector.get(ICommandService)
    this.disposables.push(
      commands.registerCommand({
        id: SET_DATA_TABLES_MUTATION,
        type: CommandType.MUTATION,
        handler: (_accessor, params?: SetDataTablesParams) => {
          if (!params) return false
          const state = this.get(params.unitId)
          const tables = { ...state.tables }
          if (params.tables.length) tables[params.subUnitId] = params.tables
          else delete tables[params.subUnitId]
          this.states.set(params.unitId, { ...state, tables })
          this.emit({ type: 'tables', unitId: params.unitId, sheetId: params.subUnitId })
          return true
        },
      }),
      commands.registerCommand({
        id: SET_SCENARIOS_MUTATION,
        type: CommandType.MUTATION,
        handler: (_accessor, params?: SetScenariosParams) => {
          if (!params) return false
          const state = this.get(params.unitId)
          const scenarios = { ...state.scenarios }
          if (params.scenarios.length) scenarios[params.subUnitId] = params.scenarios
          else delete scenarios[params.subUnitId]
          this.states.set(params.unitId, { ...state, scenarios })
          this.emit({ type: 'scenarios', unitId: params.unitId, sheetId: params.subUnitId })
          return true
        },
      }),
      injector.get(IResourceManagerService).registerPluginResource<WhatIfState>({
        pluginName: WHATIF_RESOURCE,
        businesses: [UniverInstanceType.UNIVER_SHEET],
        toJson: (unitId) => {
          const state = this.states.get(unitId)
          return state && !isEmptyState(state) ? JSON.stringify(state) : ''
        },
        parseJson: (json) => {
          try {
            return readState(json ? JSON.parse(json) : null)
          } catch {
            // A damaged resource costs the what-if data, not the workbook.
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
    this.followScenarios(injector)
  }

  /** The state of a workbook; an empty one if it has none. Treat as read-only. */
  /**
   * Scenario changing cells follow inserted and deleted rows and columns in the same undo step
   * (src/util/follow-structure.ts). Data tables follow through WhatIfService's mutation listener.
   */
  private followScenarios(injector: Injector): void {
    this.disposables.push(followStructure(injector, (event) => {
      if (event.kind !== 'insert' && event.kind !== 'remove') return null
      const list = this.scenarios(event.unitId, event.sheetId)
      const next = shiftScenarios(list, event.sheetId, event)
      if (next === list) return null
      const params = (scenarios: Scenario[]): SetScenariosParams => ({ unitId: event.unitId, subUnitId: event.sheetId, scenarios })
      return { redos: [{ id: SET_SCENARIOS_MUTATION, params: params(next) }], undos: [{ id: SET_SCENARIOS_MUTATION, params: params(list) }] }
    }))
  }

  get(unitId: string): WhatIfState {
    return this.states.get(unitId) ?? emptyState()
  }

  tables(unitId: string, sheetId: string): DataTable[] {
    return this.states.get(unitId)?.tables[sheetId] ?? []
  }

  scenarios(unitId: string, sheetId: string): Scenario[] {
    return this.states.get(unitId)?.scenarios[sheetId] ?? []
  }

  hasTables(unitId: string): boolean {
    return Object.keys(this.states.get(unitId)?.tables ?? {}).length > 0
  }

  subscribe(listener: (event: StoreEvent) => void): () => void {
    this.listeners.add(listener)
    return () => this.listeners.delete(listener)
  }

  private emit(event: StoreEvent): void {
    for (const listener of [...this.listeners]) listener(event)
  }

  dispose(): void {
    this.disposables.forEach((d) => d.dispose())
    this.disposables.length = 0
    this.listeners.clear()
    this.states.clear()
  }
}
