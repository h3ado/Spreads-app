/**
 * Writing to the workbook as ONE undo step (shared by budgets and the rolling forecast): every
 * mutation pushed while the step is open joins one Univer undo group (append mode), the first
 * entry carries the step's name in Undo History, and a step started inside an outer group (an AI
 * proposal) joins that one instead.
 */
import type { ICellData, IDisposable, IMutationInfo, Injector, IWorksheetData, Workbook } from '@univerjs/presets'
import { ICommandService, IUndoRedoService, IUniverInstanceService, mergeWorksheetSnapshotWithDefault, UniverInstanceType } from '@univerjs/presets'
import {
  InsertSheetMutation, InsertSheetUndoMutationFactory, type ISetRangeValuesMutationParams, SetRangeValuesMutation, SetRangeValuesUndoMutationFactory,
  SetWorksheetActiveOperation, SetWorksheetHideMutation,
} from '@univerjs/sheets'
import { nameUndoEntry } from '../../history/undo/recorder'

export type CellGrid = Record<number, Record<number, ICellData | null>>

let groups = 0

export class OneStep {
  private first = true
  private readonly commands: ICommandService
  private readonly undo: IUndoRedoService

  constructor(readonly injector: Injector, readonly unitId: string, private readonly label: string) {
    this.commands = injector.get(ICommandService)
    this.undo = injector.get(IUndoRedoService)
  }

  get workbook(): Workbook {
    const workbook = this.injector.get(IUniverInstanceService).getUnit<Workbook>(this.unitId, UniverInstanceType.UNIVER_SHEET)
    if (!workbook) throw new Error('The workbook is not open.')
    return workbook
  }

  push(redos: IMutationInfo[], undos: IMutationInfo[]): void {
    for (const redo of redos) if (!this.commands.syncExecuteCommand(redo.id, redo.params)) throw new Error('The workbook could not be changed (is the sheet protected?).')
    const item = { unitID: this.unitId, undoMutations: undos, redoMutations: redos }
    this.undo.pushUndoRedo(item)
    if (this.first) nameUndoEntry(item, this.label)
    this.first = false
  }

  setCells(sheetId: string, cellValue: CellGrid): void {
    if (!Object.keys(cellValue).length) return
    const params: ISetRangeValuesMutationParams = { unitId: this.unitId, subUnitId: sheetId, cellValue: cellValue as ISetRangeValuesMutationParams['cellValue'] }
    const undoParams = this.injector.invoke((accessor) => SetRangeValuesUndoMutationFactory(accessor, params))
    this.push([{ id: SetRangeValuesMutation.id, params }], [{ id: SetRangeValuesMutation.id, params: undoParams }])
  }

  /** Adds a sheet at the end; the sheet the user is on stays active. */
  insertSheet(sheet: Partial<IWorksheetData> & { id: string; name: string }, index?: number): void {
    const active = this.workbook.getActiveSheet()?.getSheetId()
    const snapshot = mergeWorksheetSnapshotWithDefault(sheet as Partial<IWorksheetData>)
    const params = { unitId: this.unitId, index: index ?? this.workbook.getSheets().length, sheet: snapshot }
    this.push([{ id: InsertSheetMutation.id, params }], [{ id: 'sheet.mutation.remove-sheet', params: InsertSheetUndoMutationFactory(this.injector, params) }])
    if (active && this.workbook.getActiveSheet()?.getSheetId() !== active) this.commands.syncExecuteCommand(SetWorksheetActiveOperation.id, { unitId: this.unitId, subUnitId: active })
  }

  hideSheet(sheetId: string, hidden: boolean): void {
    const before = Number(this.workbook.getSheetBySheetId(sheetId)?.getConfig().hidden) || 0
    if (before === (hidden ? 1 : 0)) return
    this.push([{ id: SetWorksheetHideMutation.id, params: { unitId: this.unitId, subUnitId: sheetId, hidden: hidden ? 1 : 0 } }], [{ id: SetWorksheetHideMutation.id, params: { unitId: this.unitId, subUnitId: sheetId, hidden: before } }])
  }
}

/** Runs `work` as one undo step named `label`. */
export async function oneStep<T>(injector: Injector, unitId: string, label: string, work: (step: OneStep) => T | Promise<T>): Promise<T> {
  const undo = injector.get(IUndoRedoService)
  let group: IDisposable | null = null
  try {
    group = undo.beginUndoRedoGroup(unitId, `planning-${++groups}`, 'append')
  } catch {
    group = null // inside an outer group: join it
  }
  try {
    return await work(new OneStep(injector, unitId, label))
  } finally {
    group?.dispose()
  }
}
