/**
 * Where Solver models live while a workbook is open: one per sheet, as Excel
 * keeps them, in the `SHEET_SOLVER_PLUGIN` resource so `.sheet` files carry
 * them. Changes go through one mutation that carries the workbook's unitId,
 * which makes saving a model an undoable edit that marks the file unsaved.
 * In .xlsx they become Excel's hidden `solver_*` names (src/io/xlsx/solver.ts).
 * Loaded at startup, so it stays small: no solving, no UI.
 */
import type { IDisposable, Injector } from '@univerjs/presets'
import type { IMutationInfo, Workbook } from '@univerjs/presets'
import { CommandType, ICommandService, IResourceManagerService, IUndoRedoService, IUniverInstanceService, UniverInstanceType } from '@univerjs/presets'
import { followStructure, type StructureEvent } from '../util/follow-structure'
import { dropSheetInModel, isEmptyModel, readModel, renameSheetInModel, shiftSolverModel, type SolverModel } from './solver/model'

/** Name of the resource inside a saved workbook. Stored in files: never rename. */
export const SOLVER_RESOURCE = 'SHEET_SOLVER_PLUGIN'
export const SET_SOLVER_MODEL_MUTATION = 'analysis.mutation.set-solver-model'

export interface SolverState {
  version: 1
  /** By sheet id. */
  models: Record<string, SolverModel>
}

export interface SetSolverModelParams {
  unitId: string
  subUnitId: string
  /** null removes the sheet's model. */
  model: SolverModel | null
}

export function readSolverState(raw: unknown): SolverState {
  const state: SolverState = { version: 1, models: {} }
  const models = raw && typeof raw === 'object' ? (raw as { models?: unknown }).models : null
  if (models && typeof models === 'object') {
    for (const [sheetId, model] of Object.entries(models as Record<string, unknown>)) state.models[sheetId] = readModel(model)
  }
  return state
}

export class SolverStore {
  private readonly states = new Map<string, SolverState>()
  private readonly disposables: IDisposable[] = []
  private readonly commands: ICommandService

  constructor(private readonly injector: Injector) {
    this.commands = injector.get(ICommandService)
    this.disposables.push(
      this.commands.registerCommand({
        id: SET_SOLVER_MODEL_MUTATION,
        type: CommandType.MUTATION,
        handler: (_accessor, params?: SetSolverModelParams) => {
          if (!params) return false
          const state = this.states.get(params.unitId) ?? { version: 1 as const, models: {} }
          const models = { ...state.models }
          if (params.model && !isEmptyModel(params.model)) models[params.subUnitId] = params.model
          else delete models[params.subUnitId]
          this.states.set(params.unitId, { version: 1, models })
          return true
        },
      }),
      injector.get(IResourceManagerService).registerPluginResource<SolverState>({
        pluginName: SOLVER_RESOURCE,
        businesses: [UniverInstanceType.UNIVER_SHEET],
        toJson: (unitId) => {
          const state = this.states.get(unitId)
          return state && Object.keys(state.models).length ? JSON.stringify(state) : ''
        },
        parseJson: (json) => {
          try {
            return readSolverState(json ? JSON.parse(json) : null)
          } catch {
            // A damaged resource costs the Solver models, not the workbook.
            return readSolverState(null)
          }
        },
        onLoad: (unitId, state) => {
          this.states.set(unitId, readSolverState(state))
        },
        onUnLoad: (unitId) => {
          this.states.delete(unitId)
        },
      }),
      // References follow inserted/deleted rows and columns and renamed sheets, in the same undo step.
      followStructure(injector, (event) => this.follow(event)),
    )
  }

  private follow(event: StructureEvent): { redos: IMutationInfo[]; undos: IMutationInfo[] } | null {
    const state = this.states.get(event.unitId)
    if (!state) return null
    const workbook = this.injector.get(IUniverInstanceService).getUnit<Workbook>(event.unitId, UniverInstanceType.UNIVER_SHEET)
    const sheets = workbook?.getSheets().map((sheet) => ({ id: sheet.getSheetId(), name: sheet.getName() })) ?? []
    const redos: IMutationInfo[] = []
    const undos: IMutationInfo[] = []
    for (const [sheetId, model] of Object.entries(state.models)) {
      let next: SolverModel
      if (event.kind === 'rename') next = renameSheetInModel(model, event.oldName, event.newName)
      else if (event.kind === 'remove-sheet') next = sheetId === event.sheetId ? model : dropSheetInModel(model, event.name)
      else next = shiftSolverModel(model, event, { homeSheetId: sheetId, sheets })
      if (next === model) continue
      redos.push({ id: SET_SOLVER_MODEL_MUTATION, params: { unitId: event.unitId, subUnitId: sheetId, model: next } satisfies SetSolverModelParams })
      undos.push({ id: SET_SOLVER_MODEL_MUTATION, params: { unitId: event.unitId, subUnitId: sheetId, model } satisfies SetSolverModelParams })
    }
    return redos.length ? { redos, undos } : null
  }

  model(unitId: string, sheetId: string): SolverModel | null {
    return this.states.get(unitId)?.models[sheetId] ?? null
  }

  /** Stores a sheet's model as one undoable edit. Nothing happens when it is unchanged. */
  setModel(unitId: string, sheetId: string, model: SolverModel | null): boolean {
    const before = this.model(unitId, sheetId)
    if (JSON.stringify(before) === JSON.stringify(model && !isEmptyModel(model) ? model : null)) return false
    const redo = { id: SET_SOLVER_MODEL_MUTATION, params: { unitId, subUnitId: sheetId, model } satisfies SetSolverModelParams }
    const undo = { id: SET_SOLVER_MODEL_MUTATION, params: { unitId, subUnitId: sheetId, model: before } satisfies SetSolverModelParams }
    this.commands.syncExecuteCommand(redo.id, redo.params)
    this.injector.get(IUndoRedoService).pushUndoRedo({ unitID: unitId, undoMutations: [undo], redoMutations: [redo] })
    return true
  }

  dispose(): void {
    this.disposables.forEach((d) => d.dispose())
    this.disposables.length = 0
    this.states.clear()
  }
}
