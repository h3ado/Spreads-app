/**
 * Writes imported EDGAR statements into the open workbook, each as ONE undo step:
 *
 * - `writeStatementsSheet`: a new sheet ("AAPL financials") from ./layout.ts `planSheet`, with
 *   the label notes (Univer's note mutations). Undo History: "Load SEC financials (AAPL)".
 * - `writeModelActuals`: the historical figures of a three-statement model (its Assumptions
 *   sheet's blue actual cells), from ./layout.ts `planModel`, each written cell with a note naming
 *   its concept and filing. Undo History: "Load SEC actuals into model (AAPL)".
 *
 * `modelTargets` finds the three-statement models of a workbook (by their names and labels,
 * ../templates/linked-model.ts) with the rows and actual columns a plan needs.
 *
 * No UI imports.
 */
import type { FUniver, ICellData, IDisposable, IMutationInfo, IWorksheetData, Workbook } from '@univerjs/presets'
import { ICommandService, IUndoRedoService, mergeWorksheetSnapshotWithDefault } from '@univerjs/presets'
import { InsertSheetMutation, InsertSheetUndoMutationFactory, type ISetRangeValuesMutationParams, SetRangeValuesMutation, SetRangeValuesUndoMutationFactory, SetWorksheetActiveOperation } from '@univerjs/sheets'
import { nameUndoEntry } from '../../history/undo/recorder'
import { freeSheetName } from '../blocks/common'
import { getTimeline } from '../timeline/api'
import { findThreeStatementModels, type LinkedModel, modelUnits } from '../templates/linked-model'
import { injectorOf, newSheetId, workbookOf } from '../templates/valuation-kit'
import { MODEL_LINES, type ModelPlan, type ModelTarget, type SheetPlan } from './layout'

const UPDATE_NOTE = 'sheet.mutation.update-note'
const REMOVE_NOTE = 'sheet.mutation.remove-note'
const NOTE_SIZE = { width: 360, height: 180 }

let runs = 0

/** Whether Univer's notes are installed (they are in the app; headless tests run without them). */
const hasNotes = (api: FUniver) => injectorOf(api).get(ICommandService).hasCommand(UPDATE_NOTE)

/** One undo step around `body`: every mutation it pushes joins the step named `label`. */
function step<T>(api: FUniver, unitId: string, label: string, body: (push: (redos: IMutationInfo[], undos: IMutationInfo[]) => void, workbook: Workbook) => T): T {
  const injector = injectorOf(api)
  const commands = injector.get(ICommandService)
  const undo = injector.get(IUndoRedoService)
  const workbook = workbookOf(injector, unitId)
  let group: IDisposable | null = null
  try {
    group = undo.beginUndoRedoGroup(unitId, `edgar-import-${++runs}`, 'append')
  } catch {
    group = null // inside an outer group: join it
  }
  let first = true
  const push = (redos: IMutationInfo[], undos: IMutationInfo[]) => {
    for (const redo of redos) if (!commands.syncExecuteCommand(redo.id, redo.params)) throw new Error('The figures could not be written (is the workbook protected?).')
    const item = { unitID: unitId, undoMutations: undos, redoMutations: redos }
    undo.pushUndoRedo(item)
    if (first) nameUndoEntry(item, label)
    first = false
  }
  try {
    return body(push, workbook)
  } finally {
    group?.dispose()
  }
}

const noteMutations = (unitId: string, sheetId: string, notes: Array<{ row: number; column: number; text: string }>, existing: (row: number, column: number) => unknown) => {
  const redos: IMutationInfo[] = []
  const undos: IMutationInfo[] = []
  for (const n of notes) {
    const id = `edgar-note-${runs}-${n.row}-${n.column}-${Math.random().toString(36).slice(2, 8)}`
    redos.push({ id: UPDATE_NOTE, params: { unitId, sheetId, row: n.row, col: n.column, note: { id, row: n.row, col: n.column, ...NOTE_SIZE, note: n.text, show: false } } })
    const before = existing(n.row, n.column)
    undos.unshift(before
      ? { id: UPDATE_NOTE, params: { unitId, sheetId, row: n.row, col: n.column, note: before } }
      : { id: REMOVE_NOTE, params: { unitId, sheetId, row: n.row, col: n.column } })
  }
  return { redos, undos }
}

/** Notes already on a sheet (so a model's own notes come back on undo). */
function noteReader(api: FUniver, unitId: string, sheetId: string): (row: number, column: number) => unknown {
  return (row, column) => {
    try {
      const range = api.getWorkbook(unitId)?.getSheetBySheetId(sheetId)?.getRange(row, column) as unknown as { getNote?: () => unknown } | undefined
      return range?.getNote?.() ?? null
    } catch {
      return null
    }
  }
}

/** Adds the statements sheet; returns its id and name. */
export function writeStatementsSheet(api: FUniver, unitId: string, plan: SheetPlan, label: string): { sheetId: string; name: string } {
  const injector = injectorOf(api)
  return step(api, unitId, label, (push, workbook) => {
    const name = freeSheetName(workbook, plan.name)
    const sheetId = newSheetId('edgar', 'sheet')
    const snapshot = mergeWorksheetSnapshotWithDefault({
      id: sheetId,
      name,
      rowCount: plan.rowCount,
      columnCount: plan.columnCount,
      columnData: Object.fromEntries(Object.entries(plan.widths).map(([c, w]) => [c, { w }])),
      freeze: { xSplit: plan.freeze.columns, ySplit: plan.freeze.rows, startRow: plan.freeze.rows, startColumn: plan.freeze.columns },
      showGridlines: 1,
    } as Partial<IWorksheetData>)
    const params = { unitId, index: workbook.getSheets().length, sheet: snapshot }
    push([{ id: InsertSheetMutation.id, params }], [{ id: 'sheet.mutation.remove-sheet', params: InsertSheetUndoMutationFactory(injector, params) }])
    const values: ISetRangeValuesMutationParams = { unitId, subUnitId: sheetId, cellValue: plan.cells as ISetRangeValuesMutationParams['cellValue'] }
    const undoValues = injector.invoke((accessor) => SetRangeValuesUndoMutationFactory(accessor, values))
    push([{ id: SetRangeValuesMutation.id, params: values }], [{ id: SetRangeValuesMutation.id, params: undoValues }])
    const notes = noteMutations(unitId, sheetId, plan.notes, () => null)
    if (notes.redos.length && hasNotes(api)) push(notes.redos, notes.undos)
    injector.get(ICommandService).syncExecuteCommand(SetWorksheetActiveOperation.id, { unitId, subUnitId: sheetId })
    return { sheetId, name }
  })
}

export interface ModelChoice {
  model: LinkedModel
  target: ModelTarget
  sheetId: string
}

const norm = (text: unknown) => (typeof text === 'string' ? text.trim() : '')

/** The three-statement models of a workbook, each ready for `planModel`. */
export function modelTargets(api: FUniver, unitId: string): ModelChoice[] {
  const injector = injectorOf(api)
  let workbook: Workbook
  try {
    workbook = workbookOf(injector, unitId)
  } catch {
    return []
  }
  const out: ModelChoice[] = []
  for (const model of findThreeStatementModels(api, unitId)) {
    const timeline = getTimeline(unitId, model.timelineName)
    const sheet = workbook.getSheetBySheetName(model.sheets.assumptions)
    if (!timeline || !sheet) continue
    const labelColumn = timeline.timeline.anchor.column
    // The historical block: rows after its heading, matched by label.
    const rows: Record<string, number> = {}
    let inBlock = false
    for (let row = 0; row < Math.min(sheet.getRowCount(), 400); row++) {
      const label = norm(sheet.getCellRaw(row, labelColumn)?.v)
      if (/^Historical figures/.test(label)) {
        inBlock = true
        continue
      }
      if (!inBlock) continue
      const line = MODEL_LINES.find((l) => l.label === label)
      if (line && rows[line.key] === undefined) rows[line.key] = row
    }
    if (!Object.keys(rows).length) continue
    const units = modelUnits(workbook, model)
    const actuals = timeline.columns.flatMap((column, i) => (timeline.periods[i].actual
      ? [{ column, end: timeline.dates(i).end, label: timeline.timeline.periodicity === 'year' ? `FY${timeline.periods[i].fiscalYear}` : `${timeline.dates(i).end}` }]
      : []))
    out.push({
      model,
      sheetId: sheet.getSheetId(),
      target: {
        label: model.label,
        currency: units?.currency ?? 'USD',
        scale: units?.units === 'millions' ? 1e6 : 1e3,
        periodicity: timeline.timeline.periodicity,
        actuals,
        rows,
      },
    })
  }
  return out
}

/** Writes a model plan's cells (keeping each cell's style) and their notes. */
export function writeModelActuals(api: FUniver, unitId: string, choice: ModelChoice, plan: ModelPlan, label: string): number {
  if (plan.problem) throw new Error(plan.problem)
  if (!plan.writes.length) throw new Error('There is nothing to write: no EDGAR figure matches the model\'s lines.')
  const injector = injectorOf(api)
  return step(api, unitId, label, (push, workbook) => {
    const sheet = workbook.getSheetBySheetId(choice.sheetId)
    if (!sheet) throw new Error('The model\'s Assumptions sheet is gone.')
    const cells: Record<number, Record<number, ICellData>> = {}
    for (const w of plan.writes) {
      const existing = sheet.getCellRaw(w.row, w.column)
      ;(cells[w.row] ??= {})[w.column] = { v: w.value, t: 2, ...(existing?.s !== undefined ? { s: existing.s } : {}) }
    }
    const values: ISetRangeValuesMutationParams = { unitId, subUnitId: choice.sheetId, cellValue: cells as ISetRangeValuesMutationParams['cellValue'] }
    const undoValues = injector.invoke((accessor) => SetRangeValuesUndoMutationFactory(accessor, values))
    push([{ id: SetRangeValuesMutation.id, params: values }], [{ id: SetRangeValuesMutation.id, params: undoValues }])
    const notes = noteMutations(unitId, choice.sheetId, plan.writes.map((w) => ({
      row: w.row,
      column: w.column,
      text: `${w.label}, ${w.period}: from SEC EDGAR, ${w.source.derived ? `derived — ${w.source.derived}` : `${w.source.concept}, ${w.source.accn} (${w.source.form} filed ${w.source.filed})`}${w.source.restated ? `; restated (first reported ${w.source.restated.value.toLocaleString('en-US')} in ${w.source.restated.accn})` : ''}.`,
    })), noteReader(api, unitId, choice.sheetId))
    if (hasNotes(api)) push(notes.redos, notes.undos)
    injector.get(ICommandService).syncExecuteCommand(SetWorksheetActiveOperation.id, { unitId, subUnitId: choice.sheetId })
    return plan.writes.length
  })
}
