/**
 * What the phone layout's buttons do to the grid. Each one runs the same Univer command the
 * ribbon or the cell menu runs (so undo, protection, dashboard mode's guard and collaboration
 * treat them exactly alike), on the current selection.
 */
import type { FUniver } from '@univerjs/presets'
import { cellDataFor, type EditorResult } from './editor-value'

export type Notify = (text: string, kind?: 'info' | 'error') => void

/** The Univer commands behind the bottom sheet's and the cell actions sheet's buttons. */
export const COMMANDS = {
  undo: 'univer.command.undo',
  redo: 'univer.command.redo',
  copy: 'univer.command.copy',
  cut: 'univer.command.cut',
  paste: 'univer.command.paste',
  bold: 'sheet.command.set-range-bold',
  italic: 'sheet.command.set-range-italic',
  fill: 'sheet.command.set-background-color',
  noFill: 'sheet.command.reset-background-color',
  clear: 'sheet.command.clear-selection-content',
  sortAsc: 'sheet.command.sort-range-asc',
  sortDesc: 'sheet.command.sort-range-desc',
  filter: 'sheet.command.smart-toggle-filter',
  rowAbove: 'sheet.command.insert-row-before',
  rowBelow: 'sheet.command.insert-row-after',
  colLeft: 'sheet.command.insert-col-before',
  colRight: 'sheet.command.insert-col-after',
  deleteRow: 'sheet.command.remove-row',
  deleteCol: 'sheet.command.remove-col',
  comment: 'sheet.operation.show-comment-modal',
  freeze: 'sheet.command.set-selection-frozen',
  unfreeze: 'sheet.command.cancel-frozen',
  notebook: 'notebook.toggle',
  dashboard: 'dashboard.toggle-mode',
  find: 'ui.operation.open-find-dialog',
  assistant: 'ai-assistant.toggle',
  dataPanel: 'sheet-data.open-panel',
} as const

export type CommandName = keyof typeof COMMANDS

/** Number formats offered on the phone (the ribbon has the full list). */
export const NUMBER_FORMATS: ReadonlyArray<{ name: string; pattern: string }> = [
  { name: 'General', pattern: 'General' },
  { name: 'Number', pattern: '#,##0.00' },
  { name: 'Currency', pattern: '$#,##0.00' },
  { name: 'Percent', pattern: '0.00%' },
  { name: 'Date', pattern: 'yyyy-mm-dd' },
  { name: 'Time', pattern: 'hh:mm' },
  { name: 'Text', pattern: '@' },
]

/** Fill colours offered on the phone: light tints that keep black text readable. */
export const FILLS: ReadonlyArray<{ name: string; color: string | null }> = [
  { name: 'No fill', color: null },
  { name: 'Yellow', color: '#fff2a8' },
  { name: 'Green', color: '#c8f0c8' },
  { name: 'Blue', color: '#cfe2ff' },
  { name: 'Red', color: '#ffd0d0' },
  { name: 'Grey', color: '#e3e5e8' },
]

/** Why a command did not run, in words for a status line (Univer's refusals are exceptions). */
function failure(error: unknown): string {
  const message = error instanceof Error ? error.message : String(error ?? '')
  if (/cancel/i.test(message)) return 'That change is not allowed here.'
  return message || 'That did not work.'
}

export async function run(api: FUniver, name: CommandName, params?: object, notify?: Notify): Promise<boolean> {
  try {
    const done = await api.executeCommand(COMMANDS[name], params)
    return done !== false
  } catch (error) {
    notify?.(failure(error), 'error')
    return false
  }
}

export interface ActiveCell {
  sheetName: string
  ref: string
  /** The selection's A1 notation when it is more than one cell. */
  range: string
  value: unknown
  display: string
  formula: string
}

/** The active cell of the active sheet (the top-left one of the selection), or null. */
export function activeCell(api: FUniver): ActiveCell | null {
  try {
    const sheet = api.getActiveWorkbook()?.getActiveSheet()
    const selection = sheet?.getActiveRange()
    if (!sheet || !selection) return null
    const current = (sheet.getSelection?.() as unknown as { getCurrentCell?(): { actualRow: number; actualColumn: number } | null } | null)?.getCurrentCell?.()
    const cell = current ? sheet.getRange(current.actualRow, current.actualColumn) : sheet.getRange(selection.getRow(), selection.getColumn())
    const a1 = cell.getA1Notation()
    const whole = selection.getA1Notation()
    return {
      sheetName: sheet.getSheetName(),
      ref: a1,
      range: selection.getWidth() === 1 && selection.getHeight() === 1 ? a1 : whole,
      value: cell.getValue(),
      display: cell.getDisplayValue(),
      formula: cell.getFormula(),
    }
  } catch {
    return null
  }
}

/** Writes the editor's result into a cell as one undo step. False (with a message) if refused. */
export async function writeCell(api: FUniver, ref: string, result: EditorResult, notify?: Notify): Promise<boolean> {
  const sheet = api.getActiveWorkbook()?.getActiveSheet()
  if (!sheet) return false
  try {
    const done = await (sheet.getRange(ref) as unknown as { setValues(values: unknown[][]): unknown }).setValues([[cellDataFor(result)]])
    return done !== false
  } catch (error) {
    notify?.(failure(error), 'error')
    return false
  }
}

export function setFill(api: FUniver, color: string | null, notify?: Notify): Promise<boolean> {
  return color ? run(api, 'fill', { value: color }, notify) : run(api, 'noFill', undefined, notify)
}

export function setNumberFormat(api: FUniver, pattern: string, notify?: Notify): boolean {
  try {
    const range = api.getActiveWorkbook()?.getActiveSheet().getActiveRange() as unknown as { setNumberFormat?(pattern: string): unknown } | null
    range?.setNumberFormat?.(pattern)
    return !!range
  } catch (error) {
    notify?.(failure(error), 'error')
    return false
  }
}

export function isFrozen(api: FUniver): boolean {
  try {
    const freeze = api.getActiveWorkbook()?.getActiveSheet().getFreeze()
    return !!freeze && (freeze.xSplit > 0 || freeze.ySplit > 0)
  } catch {
    return false
  }
}

export function toggleFreeze(api: FUniver, notify?: Notify): Promise<boolean> {
  return isFrozen(api) ? run(api, 'unfreeze', undefined, notify) : run(api, 'freeze', undefined, notify)
}

type ZoomSheet = { getZoom?(): number; zoom?(ratio: number): unknown }

export function zoomOf(api: FUniver): number {
  try {
    return (api.getActiveWorkbook()?.getActiveSheet() as unknown as ZoomSheet | undefined)?.getZoom?.() ?? 1
  } catch {
    return 1
  }
}

export function setZoom(api: FUniver, ratio: number): void {
  try {
    const clamped = Math.round(Math.min(2, Math.max(0.5, ratio)) * 100) / 100
    ;(api.getActiveWorkbook()?.getActiveSheet() as unknown as ZoomSheet | undefined)?.zoom?.(clamped)
  } catch {
    // No canvas yet.
  }
}

export interface SheetInfo {
  id: string
  name: string
  active: boolean
}

/** The visible sheets in tab order. */
export function sheetList(api: FUniver): SheetInfo[] {
  try {
    const workbook = api.getActiveWorkbook()
    if (!workbook) return []
    const active = workbook.getActiveSheet().getSheetId()
    return workbook.getSheets()
      .filter((sheet) => !sheet.isSheetHidden())
      .map((sheet) => ({ id: sheet.getSheetId(), name: sheet.getSheetName(), active: sheet.getSheetId() === active }))
  } catch {
    return []
  }
}

export function activateSheet(api: FUniver, id: string): void {
  const workbook = api.getActiveWorkbook()
  const sheet = workbook?.getSheetBySheetId(id)
  if (workbook && sheet) workbook.setActiveSheet(sheet)
}
