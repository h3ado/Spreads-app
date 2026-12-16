/**
 * Writes a change report (report.ts) into the workbook as ONE undo step: a new "Change Report"
 * sheet (values only: text from the workbook stays text, never a formula), and optionally a
 * notebook page whose blocks show the sheet's sections. Named "Change report" in Undo History.
 */
import type { ICellData, Injector, IWorksheetData, Workbook } from '@univerjs/presets'
import { ICommandService, IUndoRedoService, IUniverInstanceService, mergeWorksheetSnapshotWithDefault, UniverInstanceType } from '@univerjs/presets'
import { InsertSheetMutation, InsertSheetUndoMutationFactory, SetWorksheetActiveOperation } from '@univerjs/sheets'
import { columnLabel } from '../audit/formula/parse'
import { nameUndoEntry } from '../history/undo/recorder'
import { newBlock, newNotebook } from '../notebook/model'
import { SET_NOTEBOOK_MUTATION } from '../notebook/store'
import { quoteSheet } from '../refs/mover'
import type { ReportLayout } from './report'
import { REPORT_SHEET_PREFIX } from './tracker'

const WIDTHS = [150, 80, 140, 140, 110, 150, 260]

export interface WrittenReport {
  sheetId: string
  sheetName: string
  notebookId: string | null
}

function freeName(workbook: Workbook, base: string): string {
  const taken = new Set(workbook.getSheets().map((s) => s.getName().toLowerCase()))
  if (!taken.has(base.toLowerCase())) return base
  for (let i = 2; ; i++) if (!taken.has(`${base} ${i}`.toLowerCase())) return `${base} ${i}`
}

export function writeReport(injector: Injector, unitId: string, layout: ReportLayout, options: { notebook?: boolean; title?: string } = {}): WrittenReport {
  const workbook = injector.get(IUniverInstanceService).getUnit<Workbook>(unitId, UniverInstanceType.UNIVER_SHEET)
  if (!workbook) throw new Error('No workbook is open.')
  const commands = injector.get(ICommandService)
  const undo = injector.get(IUndoRedoService)
  const sheetId = `${REPORT_SHEET_PREFIX}${Date.now().toString(36)}${Math.random().toString(36).slice(2, 6)}`
  const sheetName = freeName(workbook, 'Change Report')
  const headings = new Set(layout.headings)
  const headers = new Set(layout.headers)
  const cellData: Record<number, Record<number, ICellData>> = {}
  layout.rows.forEach((row, r) => {
    row.forEach((value, c) => {
      if (value === null || value === '') return
      const style = r === 0 ? { bl: 1, fs: 16 } : headings.has(r) ? { bl: 1, fs: 12 } : headers.has(r) ? { bl: 1, bg: { rgb: '#EEF2F7' } } : undefined
      // Strings are typed as text (t: 1), so "=…" from a workbook stays text.
      const cell: ICellData = typeof value === 'number' ? { v: value, t: 2 } : { v: value, t: 1 }
      const format = layout.formats?.[r]?.[c]
      if (style || format) cell.s = { ...(style ?? {}), ...(format ? { n: { pattern: format } } : {}) } as ICellData['s']
      ;(cellData[r] ??= {})[c] = cell
    })
  })
  const snapshot = mergeWorksheetSnapshotWithDefault({
    id: sheetId,
    name: sheetName,
    rowCount: Math.max(100, layout.rows.length + 20),
    columnCount: Math.max(12, layout.columns + 2),
    cellData,
    columnData: Object.fromEntries(WIDTHS.map((w, i) => [i, { w }])),
    showGridlines: 1,
  } as Partial<IWorksheetData>)
  const insert = { unitId, index: workbook.getSheets().length, sheet: snapshot }
  const redos = [{ id: InsertSheetMutation.id, params: insert }]
  const undos = [{ id: 'sheet.mutation.remove-sheet', params: InsertSheetUndoMutationFactory(injector, insert) }]
  let notebookId: string | null = null
  if (options.notebook && commands.hasCommand(SET_NOTEBOOK_MUTATION)) {
    const ref = (start: number, end: number, cols: number) => `${quoteSheet(sheetName)}!A${start + 1}:${columnLabel(Math.max(0, cols - 1))}${end + 1}`
    const blocks = [newBlock('text', { text: `## ${options.title ?? 'Change Report'}\n\nThe sections below show the "${sheetName}" sheet. Recorded on this computer; not a legal e-signature.` } as never)]
    for (const [title, span] of Object.entries(layout.sections)) {
      const cols = Math.max(...layout.rows.slice(span.start, span.end + 1).map((r) => r.length), 1)
      blocks.push(newBlock('range', { ref: ref(span.start + 1, span.end, cols), title, maxRows: 50 } as never))
    }
    const notebook = newNotebook((options.title ?? 'Change Report').slice(0, 80), blocks)
    notebookId = notebook.id
    redos.push({ id: SET_NOTEBOOK_MUTATION, params: { unitId, key: notebook.id, notebook } as never })
    undos.unshift({ id: SET_NOTEBOOK_MUTATION, params: { unitId, key: notebook.id, notebook: null } as never })
  }
  for (const redo of redos) {
    if (!commands.syncExecuteCommand(redo.id, redo.params)) throw new Error('The report could not be written (is the workbook protected?).')
  }
  const item = { unitID: unitId, undoMutations: undos, redoMutations: redos }
  undo.pushUndoRedo(item)
  nameUndoEntry(item, 'Change report')
  commands.syncExecuteCommand(SetWorksheetActiveOperation.id, { unitId, subUnitId: sheetId })
  return { sheetId, sheetName, notebookId }
}
