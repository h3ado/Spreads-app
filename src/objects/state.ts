/**
 * What an object shows, read from a workbook: the state of a form control
 * (its linked cell, its list items) and the layout of a linked picture. Shared
 * by the on-screen frames and printing, so both draw the same thing. Needs a
 * Univer workbook model (no UI).
 */
import type { Injector, Workbook, Worksheet } from '@univerjs/presets'
import { parseSourceRef } from '../charts/ranges'
import type { CellRange } from '../io/a1'
import type { PageLayout, SheetSource } from '../print/layout'
import { readCell } from '../print/cells'
import { liveMetrics } from '../print/metrics'
import { valueOfCell } from '../whatif/refs'
import { optionGroups, type Placed } from './groups'
import { cellNumber, checkboxState, clampValue, type ControlSpec, OBJECT_COMPONENT_KEY, type PictureSpec, readObject } from './model'
import { layoutRange } from './picture'
import type { ControlState } from './svg'

export interface ResolvedRef {
  sheet: Worksheet
  range: CellRange
}

/** A reference typed into a control or picture (`$D$2`, `Sheet2!A1:A5`, `=Sheet1!$A$1`), resolved against its own sheet. */
export function resolveRef(workbook: Workbook, sheetId: string, text: string | undefined): ResolvedRef | null {
  if (!text) return null
  const ref = parseSourceRef(text)
  if (!ref) return null
  const sheet = ref.sheet === null ? workbook.getSheetBySheetId(sheetId) : workbook.getSheetBySheetName(ref.sheet)
  return sheet ? { sheet, range: ref.range } : null
}

export function cellValue(sheet: Worksheet, row: number, column: number): ReturnType<typeof valueOfCell> {
  const cell = sheet.getCell(row, column)
  const value = valueOfCell(cell)
  // Errors from formulas are stored as their text.
  return value
}

/** Items of a combo or list box: the input range's values as text, top to bottom then left to right. */
export function listItems(workbook: Workbook, sheetId: string, inputRange: string | undefined): string[] {
  const ref = resolveRef(workbook, sheetId, inputRange)
  if (!ref) return []
  const items: string[] = []
  const { range, sheet } = ref
  const endRow = Math.min(range.endRow, range.startRow + 9999)
  for (let c = range.startColumn; c <= range.endColumn; c++) {
    for (let r = range.startRow; r <= endRow; r++) {
      const value = cellValue(sheet, r, c)
      items.push(value === null ? '' : typeof value === 'boolean' ? (value ? 'TRUE' : 'FALSE') : String(value))
    }
  }
  return items
}

/** Objects of one sheet with their boxes, bottom first. */
export function placedObjects(drawings: Record<string, unknown> | undefined, order: string[] | undefined): Placed[] {
  const out: Placed[] = []
  const ids = [...new Set([...(order ?? []), ...Object.keys(drawings ?? {})])]
  for (const id of ids) {
    const drawing = drawings?.[id] as { componentKey?: string; data?: { object?: unknown }; transform?: { left?: number; top?: number; width?: number; height?: number } } | undefined
    if (drawing?.componentKey !== OBJECT_COMPONENT_KEY) continue
    const spec = readObject(drawing.data?.object)
    if (!spec) continue
    const t = drawing.transform ?? {}
    out.push({ id, spec, box: { left: t.left ?? 0, top: t.top ?? 0, width: t.width ?? 0, height: t.height ?? 0 } })
  }
  return out
}

/** What a control shows now. `siblings` (the sheet's objects) are needed for option buttons. */
export function controlState(workbook: Workbook | null, sheetId: string, id: string, spec: ControlSpec, siblings: Placed[] = []): ControlState {
  const state: ControlState = { checked: spec.checked ?? 'unchecked', value: spec.value ?? 0, items: [] }
  if (!workbook) return state
  if (spec.kind === 'dropdown' || spec.kind === 'listbox') state.items = listItems(workbook, sheetId, spec.inputRange)
  if (spec.kind === 'option') {
    const group = optionGroups(siblings).find((g) => g.members.includes(id))
    const link = resolveRef(workbook, sheetId, group?.linkedCell ?? undefined)
    if (group && link) {
      const n = cellNumber(cellValue(link.sheet, link.range.startRow, link.range.startColumn))
      state.checked = n !== null && group.members[Math.round(n) - 1] === id ? 'checked' : 'unchecked'
    }
    return state
  }
  const link = resolveRef(workbook, sheetId, spec.linkedCell)
  if (!link) return state
  const value = cellValue(link.sheet, link.range.startRow, link.range.startColumn)
  if (spec.kind === 'checkbox') {
    state.checked = value === null ? 'unchecked' : checkboxState(value === true ? true : value === false ? false : value)
  } else if (spec.kind === 'scrollbar' || spec.kind === 'spinner') {
    const n = cellNumber(value)
    state.value = n === null ? clampValue(spec, spec.min ?? 0) : clampValue(spec, n)
  } else if (spec.kind === 'dropdown' || spec.kind === 'listbox') {
    const n = cellNumber(value)
    state.value = n === null ? 0 : Math.max(0, Math.round(n))
  }
  return state
}

/** The source range of a linked picture laid out for drawing, or null when the formula does not resolve. */
export function pictureLayout(injector: Injector | null, workbook: Workbook, sheetId: string, spec: PictureSpec): PageLayout | null {
  const ref = resolveRef(workbook, sheetId, spec.formula)
  if (!ref) return null
  const sheet = ref.sheet
  const source: SheetSource = {
    ...liveMetrics(injector, sheet),
    name: sheet.getName(),
    cell: (row, column) => readCell(sheet, row, column),
    merges: sheet.getMergeData().map((m) => ({ startRow: m.startRow, endRow: m.endRow, startColumn: m.startColumn, endColumn: m.endColumn })),
    drawings: [],
  }
  return layoutRange(source, ref.range, { gridlines: spec.gridlines })
}
