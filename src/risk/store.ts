/**
 * Where a workbook's Monte Carlo set-up lives while it is open, and how it gets
 * into and out of the file: the `SHEET_RISK_PLUGIN` resource, changed only by
 * `risk.mutation.set-model`, which carries the workbook's `unitId` (so the
 * change is an unsaved edit, undoable, and shared in collaboration).
 * Loaded at startup; no calculation, no UI.
 */
import type { IDisposable, Injector } from '@univerjs/presets'
import { CommandType, ICommandService, IResourceManagerService, UniverInstanceType } from '@univerjs/presets'
import { followStructure } from '../util/follow-structure'
import { emptyModel, isEmptyModel, readModel, type RiskModel, shiftModel } from './model'

/** Name of the resource inside a saved workbook. Stored in files: never rename. */
export const RISK_RESOURCE = 'SHEET_RISK_PLUGIN'
export const SET_RISK_MODEL_MUTATION = 'risk.mutation.set-model'

export interface SetRiskModelParams {
  unitId: string
  model: RiskModel
}

export class RiskStore {
  private readonly models = new Map<string, RiskModel>()
  private readonly listeners = new Set<(unitId: string) => void>()
  private readonly disposables: IDisposable[] = []

  constructor(injector: Injector) {
    this.disposables.push(
      injector.get(ICommandService).registerCommand({
        id: SET_RISK_MODEL_MUTATION,
        type: CommandType.MUTATION,
        handler: (_accessor, params?: SetRiskModelParams) => {
          if (!params?.unitId) return false
          this.models.set(params.unitId, readModel(params.model))
          this.emit(params.unitId)
          return true
        },
      }),
      injector.get(IResourceManagerService).registerPluginResource<RiskModel>({
        pluginName: RISK_RESOURCE,
        businesses: [UniverInstanceType.UNIVER_SHEET],
        toJson: (unitId) => {
          const model = this.models.get(unitId)
          return model && !isEmptyModel(model) ? JSON.stringify(model) : ''
        },
        parseJson: (json) => {
          try {
            return readModel(json ? JSON.parse(json) : null)
          } catch {
            return emptyModel()
          }
        },
        onLoad: (unitId, model) => {
          this.models.set(unitId, readModel(model))
          this.emit(unitId)
        },
        onUnLoad: (unitId) => {
          this.models.delete(unitId)
          this.emit(unitId)
        },
      }),
      // Inputs and outputs follow inserted/deleted rows and columns in the same undo step.
      followStructure(injector, (event) => {
        if (event.kind === 'rename') return null
        const model = this.models.get(event.unitId)
        if (!model) return null
        const next = shiftModel(model, event)
        if (next === model) return null
        return {
          redos: [{ id: SET_RISK_MODEL_MUTATION, params: { unitId: event.unitId, model: next } satisfies SetRiskModelParams }],
          undos: [{ id: SET_RISK_MODEL_MUTATION, params: { unitId: event.unitId, model } satisfies SetRiskModelParams }],
        }
      }),
    )
  }

  /** The set-up of a workbook (an empty one if none). Treat as read-only. */
  get(unitId: string): RiskModel {
    return this.models.get(unitId) ?? emptyModel()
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
    this.models.clear()
  }
}
