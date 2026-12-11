/**
 * Dashboard settings saved with a workbook, and the rule that decides what may
 * run while dashboard mode is on. Pure.
 *
 * In dashboard mode the workbook is read-only except for "input cells" (and the
 * cells form controls are linked to); slicers, timelines, filters, charts and form
 * controls keep working; nothing can be moved, resized, inserted or deleted.
 */
import type { CellRange } from '../data/pivot/model'

export const DASHBOARD_RESOURCE = 'SHEET_DASHBOARD_PLUGIN'

export interface DashboardSettings {
  /** Open this workbook straight into dashboard mode. */
  openInDashboard: boolean
  /** Sheets shown in dashboard mode, in order; empty means the sheet active when it starts. */
  sheets: string[]
  /** Show a strip of tabs for the dashboard sheets (only those). */
  showTabs: boolean
  /** Cells that stay editable in dashboard mode, by sheet id. */
  inputCells: Record<string, CellRange[]>
  /** Snap grid for the Layout helper, in pixels. */
  grid: number
}

export const DEFAULT_SETTINGS: DashboardSettings = { openInDashboard: false, sheets: [], showTabs: true, inputCells: {}, grid: 8 }

const isRange = (value: unknown): value is CellRange => {
  const r = value as CellRange | null
  return !!r && typeof r === 'object' && [r.startRow, r.endRow, r.startColumn, r.endColumn].every((n) => Number.isInteger(n) && n >= 0) && r.startRow <= r.endRow && r.startColumn <= r.endColumn
}

export function readDashboard(raw: unknown): DashboardSettings {
  const value = (raw && typeof raw === 'object' ? raw : {}) as Record<string, unknown>
  const inputCells: Record<string, CellRange[]> = {}
  if (value.inputCells && typeof value.inputCells === 'object') {
    for (const [sheetId, ranges] of Object.entries(value.inputCells as Record<string, unknown>)) {
      if (!Array.isArray(ranges)) continue
      const kept = ranges.filter(isRange).map(({ startRow, endRow, startColumn, endColumn }) => ({ startRow, endRow, startColumn, endColumn }))
      if (kept.length) inputCells[sheetId] = kept
    }
  }
  return {
    openInDashboard: value.openInDashboard === true,
    sheets: Array.isArray(value.sheets) ? value.sheets.filter((id): id is string => typeof id === 'string') : [],
    showTabs: value.showTabs !== false,
    inputCells,
    grid: typeof value.grid === 'number' && value.grid >= 2 && value.grid <= 100 ? Math.round(value.grid) : DEFAULT_SETTINGS.grid,
  }
}

export function isDefault(settings: DashboardSettings): boolean {
  return JSON.stringify(settings) === JSON.stringify(DEFAULT_SETTINGS)
}

const contains = (outer: CellRange, inner: CellRange) =>
  inner.startRow >= outer.startRow && inner.endRow <= outer.endRow && inner.startColumn >= outer.startColumn && inner.endColumn <= outer.endColumn

/** Whether every cell of `range` is an input cell (`extra` adds cells such as form-control links). */
export function inInputCells(ranges: readonly CellRange[], range: CellRange): boolean {
  // Cell by cell, so a range covered by two adjacent input ranges counts; capped (a whole column never is).
  const cells = (range.endRow - range.startRow + 1) * (range.endColumn - range.startColumn + 1)
  if (ranges.some((outer) => contains(outer, range))) return true
  if (cells > 10_000) return false
  for (let r = range.startRow; r <= range.endRow; r++) {
    for (let c = range.startColumn; c <= range.endColumn; c++) {
      if (!ranges.some((outer) => contains(outer, { startRow: r, endRow: r, startColumn: c, endColumn: c }))) return false
    }
  }
  return true
}

/** Adds a range to a sheet's input cells (or removes it when `remove`), merging nothing: ranges are kept as given. */
export function toggleInputCells(settings: DashboardSettings, sheetId: string, range: CellRange, remove: boolean): DashboardSettings {
  const current = settings.inputCells[sheetId] ?? []
  const next = remove
    ? current.filter((r) => !(r.startRow >= range.startRow && r.endRow <= range.endRow && r.startColumn >= range.startColumn && r.endColumn <= range.endColumn))
      // A partly covered range is split cell by cell only when small; otherwise it stays.
      .flatMap((r) => splitOut(r, range))
    : [...current, range]
  const inputCells = { ...settings.inputCells }
  if (next.length) inputCells[sheetId] = next
  else delete inputCells[sheetId]
  return { ...settings, inputCells }
}

/** `r` minus `hole`, as up to four rectangles. */
function splitOut(r: CellRange, hole: CellRange): CellRange[] {
  const overlaps = r.startRow <= hole.endRow && hole.startRow <= r.endRow && r.startColumn <= hole.endColumn && hole.startColumn <= r.endColumn
  if (!overlaps) return [r]
  const out: CellRange[] = []
  if (r.startRow < hole.startRow) out.push({ ...r, endRow: hole.startRow - 1 })
  if (r.endRow > hole.endRow) out.push({ ...r, startRow: hole.endRow + 1 })
  const top = Math.max(r.startRow, hole.startRow)
  const bottom = Math.min(r.endRow, hole.endRow)
  if (r.startColumn < hole.startColumn) out.push({ startRow: top, endRow: bottom, startColumn: r.startColumn, endColumn: hole.startColumn - 1 })
  if (r.endColumn > hole.endColumn) out.push({ startRow: top, endRow: bottom, startColumn: hole.endColumn + 1, endColumn: r.endColumn })
  return out
}

// ------------------------------------------------------------------ guard

export interface GuardCommand {
  id: string
  /** Univer's CommandType: 0 command, 1 operation, 2 mutation. */
  type: number
  params?: unknown
}

export interface GuardContext {
  /** Sheets the dashboard shows. */
  sheets: readonly string[]
  activeSheetId: string
  /** Whether a range on a sheet is editable (input cells and form-control links). */
  editable(sheetId: string, range: CellRange): boolean
  /** The current selection, for commands that act on it without saying where. */
  selection(): CellRange[]
  /** Whether a drawing update only changes what slicers/controls hold, not where objects are. */
  drawingUpdateAllowed(params: unknown): boolean
}

export type Verdict = { allow: true } | { allow: false; reason: string }

const ALLOW: Verdict = { allow: true }
const READ_ONLY = 'This dashboard is read-only. Only the highlighted input cells can be changed.'

/** Commands that only look, select, copy or filter. */
const SAFE = /(^|\.)(operation)\.|copy|find|zoom|scroll|select|undo|redo|open-|toggle-.*-panel|show-|hide-.*-panel|comment-panel|set-active|filter|^dashboard\.|^sheet-data\.slicer|sheet-chart\.|^objects\.(click|toggle|choose|spin|scroll|run)/
/** Commands that write into cells; allowed on input cells only. */
const CELL_WRITES = new Set(['sheet.command.set-range-values', 'sheet.command.clear-selection-content', 'sheet.command.clear-selection-all', 'sheet.command.clear-selection-format'])
const DRAWING_UPDATE = 'sheet.command.set-sheet-image'
/** Filter commands that add or remove a filter rather than change its criteria. */
const FILTER_STRUCTURE = /remove-sheet-filter|smart-toggle|set-sheets-filter-range|filter-range|delete-table|add-table/
const EDITS = /(set|insert|remove|delete|add|move|paste|cut|clear|merge|update|rename|sort|fill|apply|edit|hide|unhide|group|freeze|resize|style|format|drawing|image|float)/

/**
 * What dashboard mode lets through. Mutations are never stopped here (they come
 * from commands that already passed, from undo, from collaboration or from
 * features following their data); operations are, only to keep the view on the
 * dashboard's sheets.
 */
export function dashboardVerdict(command: GuardCommand, ctx: GuardContext): Verdict {
  const params = (command.params ?? {}) as { subUnitId?: string; unitId?: string; range?: CellRange; ranges?: CellRange[] }
  if (command.type === 2) return ALLOW
  if (command.type === 1) {
    if (command.id === 'sheet.operation.set-worksheet-active' && params.subUnitId && ctx.sheets.length && !ctx.sheets.includes(params.subUnitId)) {
      return { allow: false, reason: 'Only the dashboard sheets can be shown in dashboard mode.' }
    }
    return ALLOW
  }
  if (CELL_WRITES.has(command.id)) {
    const sheetId = params.subUnitId ?? ctx.activeSheetId
    const ranges = params.range ? [params.range] : params.ranges?.length ? params.ranges : ctx.selection()
    if (ranges.length && ranges.every((range) => ctx.editable(sheetId, range))) return ALLOW
    return { allow: false, reason: READ_ONLY }
  }
  if (command.id === DRAWING_UPDATE) {
    return ctx.drawingUpdateAllowed(command.params) ? ALLOW : { allow: false, reason: 'Objects cannot be moved or changed in dashboard mode.' }
  }
  if (FILTER_STRUCTURE.test(command.id)) return { allow: false, reason: READ_ONLY }
  if (SAFE.test(command.id)) return ALLOW
  if (EDITS.test(command.id)) return { allow: false, reason: READ_ONLY }
  return ALLOW
}
