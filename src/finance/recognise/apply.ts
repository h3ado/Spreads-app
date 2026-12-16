/**
 * Recognise Model Structure against the live workbook: the view the detector reads (cells,
 * names, timelines and font colours) and applying the reviewed result as ONE undo step
 * ("Recognise model structure"): timelines registered over the model's own header rows, the
 * `MDL_` names, optional input colouring and the "Model Map" report sheet.
 *
 * No UI imports (headless tests use it).
 */
import type { FUniver, ICellData, IDisposable, IMutationInfo, IStyleData, IWorksheetData, Nullable, Workbook } from '@univerjs/presets'
import { ICommandService, IUndoRedoService, IUniverInstanceService, mergeWorksheetSnapshotWithDefault, UniverInstanceType } from '@univerjs/presets'
import { IDefinedNamesService } from '@univerjs/engine-formula'
import { InsertSheetMutation, InsertSheetUndoMutationFactory, type ISetRangeValuesMutationParams, SetRangeValuesMutation, SetRangeValuesUndoMutationFactory, SetWorksheetActiveOperation } from '@univerjs/sheets'
import { WORKBOOK_SCOPE } from '../../audit/names/logic'
import { nameUndoEntry } from '../../history/undo/recorder'
import { freeSheetName, injectorOf } from '../blocks/common'
import { readIntegrityView } from '../integrity/view'
import { insertTimeline, listTimelines } from '../timeline/api'
import { type DetectedTimeline, type Recognition, type RecogniseWorkbook, recogniseModel } from './detect'
import { colourCells, NAME_COMMENT, plannedNames, type RecognitionChoice, REPORT_SHEET, reportCells, validDefinedName } from './plan'

const SET_NAME_MUTATION = 'formula.mutation.set-defined-name'
const REMOVE_NAME_MUTATION = 'formula.mutation.remove-defined-name'

function workbookOf(api: FUniver, unitId: string): Workbook {
  const workbook = injectorOf(api).get(IUniverInstanceService).getUnit<Workbook>(unitId, UniverInstanceType.UNIVER_SHEET)
  if (!workbook) throw new Error('The workbook is not open.')
  return workbook
}

/** The workbook as the detector reads it. */
export function readRecogniseView(api: FUniver, unitId: string): RecogniseWorkbook {
  const injector = injectorOf(api)
  const view = readIntegrityView(injector, unitId, { maxFormulas: 200_000 })
  if (!view) throw new Error('The workbook is not open.')
  const workbook = workbookOf(api, unitId)
  const styles = workbook.getStyles()
  const colourOf = (s: ICellData['s']): string | null => {
    const style = (typeof s === 'string' ? styles.get(s) : s) as Nullable<IStyleData>
    return style?.cl?.rgb ?? null
  }
  return {
    ...view,
    fontColour: (sheetId, row, column) => colourOf(workbook.getSheetBySheetId(sheetId)?.getCellRaw(row, column)?.s),
    existingTimelines: listTimelines(unitId).map((t) => ({ name: t.name, sheetId: t.sheetId })),
  }
}

export function recogniseWorkbook(api: FUniver, unitId: string): Recognition {
  return recogniseModel(readRecogniseView(api, unitId))
}

export interface ApplyResult {
  timelines: string[]
  names: string[]
  /** Names skipped because the workbook already uses them for something else. */
  skippedNames: string[]
  coloured: number
  reportSheetId: string | null
}

let runs = 0

/** Applies the reviewed recognition as ONE undo step. */
export async function applyRecognition(api: FUniver, unitId: string, recognition: Recognition, choice: RecognitionChoice): Promise<ApplyResult> {
  const injector = injectorOf(api)
  const commands = injector.get(ICommandService)
  const undo = injector.get(IUndoRedoService)
  const workbook = workbookOf(api, unitId)
  const sheetName = (sheetId: string) => workbook.getSheetBySheetId(sheetId)?.getName() ?? null
  for (const t of choice.timelines) {
    if (!sheetName(t.sheetId)) throw new Error(`The sheet of the timeline ${t.name} no longer exists.`)
    if (t.columns[0] < 1) throw new Error(`The header of ${t.sheetName} starts in column A: there is no column left of it for the timeline's labels.`)
  }
  const result: ApplyResult = { timelines: [], names: [], skippedNames: [], coloured: 0, reportSheetId: null }
  let group: IDisposable | null = null
  try {
    group = undo.beginUndoRedoGroup(unitId, `recognise-model-${++runs}`, 'append')
  } catch {
    group = null // inside an outer group: join it
  }
  let first = true
  const push = (redos: IMutationInfo[], undos: IMutationInfo[]) => {
    for (const redo of redos) if (!commands.syncExecuteCommand(redo.id, redo.params)) throw new Error('The model structure could not be written (is the workbook protected?).')
    const item = { unitID: unitId, undoMutations: undos, redoMutations: redos }
    undo.pushUndoRedo(item)
    if (first) nameUndoEntry(item, 'Recognise model structure')
    first = false
  }
  const writeCells = (sheetId: string, cells: Record<number, Record<number, ICellData>>) => {
    const params: ISetRangeValuesMutationParams = { unitId, subUnitId: sheetId, cellValue: cells as ISetRangeValuesMutationParams['cellValue'] }
    const undoParams = injector.invoke((accessor) => SetRangeValuesUndoMutationFactory(accessor, params))
    push([{ id: SetRangeValuesMutation.id, params }], [{ id: SetRangeValuesMutation.id, params: undoParams }])
  }
  try {
    // 1. The report sheet first: its insert names the undo step.
    let reportId: string | null = null
    if (choice.report) {
      reportId = `mdl-map-${Date.now().toString(36)}${Math.random().toString(36).slice(2, 6)}`
      const name = freeSheetName(workbook, REPORT_SHEET)
      const snapshot = mergeWorksheetSnapshotWithDefault({ id: reportId, name, rowCount: 200, columnCount: 12, columnData: { 0: { w: 190 }, 1: { w: 170 }, 2: { w: 120 }, 3: { w: 150 }, 5: { w: 200 } }, showGridlines: 1 } as Partial<IWorksheetData>)
      const params = { unitId, index: workbook.getSheets().length, sheet: snapshot }
      push([{ id: InsertSheetMutation.id, params }], [{ id: 'sheet.mutation.remove-sheet', params: InsertSheetUndoMutationFactory(injector, params) }])
      result.reportSheetId = reportId
    }

    // 2. Timelines over the model's own header rows.
    for (const t of choice.timelines) {
      const resolved = await insertTimeline(unitId, timelineInput(t))
      result.timelines.push(resolved.timeline.name)
    }

    // 3. Names: our earlier names are replaced or removed; names the workbook uses otherwise are left alone.
    const names = injector.get(IDefinedNamesService)
    const stored = () => Object.values((names.getDefinedNameMap(unitId) ?? {}) as Record<string, { id: string; name: string; formulaOrRefString: string; comment?: string; localSheetId?: string }>)
    const planned = plannedNames(choice, sheetName).filter((n) => validDefinedName(n.name))
    const wanted = new Set(planned.map((n) => n.name.toUpperCase()))
    for (const def of planned) {
      const existing = stored().find((item) => item.name.toUpperCase() === def.name.toUpperCase())
      if (existing && existing.comment !== NAME_COMMENT) {
        result.skippedNames.push(def.name)
        continue
      }
      const params = { unitId, id: existing?.id ?? `mdl-name-${runs}-${Math.random().toString(36).slice(2, 10)}`, name: def.name, formulaOrRefString: def.ref, localSheetId: WORKBOOK_SCOPE, comment: def.comment, hidden: false }
      push([{ id: SET_NAME_MUTATION, params }], [existing ? { id: SET_NAME_MUTATION, params: { ...existing, unitId } } : { id: REMOVE_NAME_MUTATION, params }])
      result.names.push(def.name)
    }
    for (const old of stored()) {
      if (old.comment !== NAME_COMMENT || wanted.has(old.name.toUpperCase())) continue
      push([{ id: REMOVE_NAME_MUTATION, params: { ...old, unitId } }], [{ id: SET_NAME_MUTATION, params: { ...old, unitId } }])
    }

    // 4. Input colouring, only when ticked.
    if (choice.colourInputs) {
      for (const [sheetId, cells] of colourCells(recognition)) {
        if (!sheetName(sheetId)) continue
        writeCells(sheetId, cells)
        result.coloured += Object.values(cells).reduce((n, row) => n + Object.keys(row).length, 0)
      }
    }

    // 5. The report's cells.
    if (reportId) {
      const view = (sheetId: string, row: number, column: number) => {
        const v = workbook.getSheetBySheetId(sheetId)?.getCell(row, column)?.v
        return v === undefined ? null : (v as number | string | boolean | null)
      }
      const { cells } = reportCells({ recognition, choice, sheetName: (id) => sheetName(id) ?? id, value: view, when: new Date().toISOString().slice(0, 16).replace('T', ' ') })
      writeCells(reportId, cells)
      commands.syncExecuteCommand(SetWorksheetActiveOperation.id, { unitId, subUnitId: reportId })
    }
  } finally {
    group?.dispose()
  }
  return result
}

export function timelineInput(t: DetectedTimeline) {
  return {
    name: t.name,
    sheetId: t.sheetId,
    anchor: { row: t.headerRow, column: t.columns[0] - 1 },
    firstPeriodStart: t.firstPeriodStart,
    periodicity: t.periodicity,
    count: t.count,
    fiscalYearEndMonth: t.fiscalYearEndMonth,
    ...(t.actualsThrough ? { actualsThrough: t.actualsThrough } : {}),
    adopted: true as const,
  }
}
