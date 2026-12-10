/**
 * Custom views on the UI thread: the SHEET_CUSTOM_VIEWS_PLUGIN resource, and
 * capturing / applying a view through the facade. Applying changes hidden
 * rows/columns, freeze panes and filters with the ordinary (undoable)
 * commands; selection, scroll and zoom are view state.
 */
import type { FUniver, Injector } from '@univerjs/presets'
import type { FWorkbook, FWorksheet } from '@univerjs/sheets/facade'
import { ResourceStore } from '../store'
import { type CustomView, type CustomViewsState, emptyViews, newGuid, readViews, runsOf, type SheetView } from './model'

/** Stored in files: never rename. Read by src/io/xlsx/custom-views.ts. */
export const VIEWS_RESOURCE = 'SHEET_CUSTOM_VIEWS_PLUGIN'
export const SET_VIEWS_MUTATION = 'workbook.mutation.set-custom-views'

type FilterLike = {
  getRange(): { getRange(): { startRow: number; endRow: number; startColumn: number; endColumn: number } }
  getColumnFilterCriteria(column: number): unknown
  setColumnFilterCriteria(column: number, criteria: unknown): unknown
  removeFilterCriteria(): unknown
  remove(): boolean
}
type WithFilter = { getFilter?(): FilterLike | null }
type WithView = { getZoom?(): number; zoom?(ratio: number): unknown; getScrollState?(): { sheetViewStartRow?: number; sheetViewStartColumn?: number }; scrollToCell?(row: number, column: number): unknown }

export class CustomViewsFeature {
  readonly store: ResourceStore<CustomViewsState>

  constructor(injector: Injector, private readonly api: FUniver) {
    this.store = new ResourceStore<CustomViewsState>(injector, {
      name: VIEWS_RESOURCE,
      mutationId: SET_VIEWS_MUTATION,
      empty: emptyViews,
      read: readViews,
      isEmpty: (state) => !state.views.length,
    })
  }

  list(unitId: string): CustomView[] {
    return this.store.get(unitId).views
  }

  /** How one sheet is shown right now. */
  captureSheet(fSheet: FWorksheet, active: boolean): SheetView {
    const sheet = fSheet.getSheet()
    const config = sheet.getConfig()
    const view: SheetView = {}
    const viewApi = fSheet as unknown as WithView
    view.zoom = viewApi.getZoom?.() ?? config.zoomRatio ?? 1
    view.hiddenRows = Object.entries(config.rowData ?? {}).filter(([, row]) => (row as { hd?: number } | null)?.hd === 1).map(([r]) => Number(r))
    view.hiddenColumns = Object.entries(config.columnData ?? {}).filter(([, column]) => (column as { hd?: number } | null)?.hd === 1).map(([c]) => Number(c))
    const freeze = fSheet.getFreeze()
    view.frozen = freeze && (freeze.xSplit > 0 || freeze.ySplit > 0) ? { rows: freeze.ySplit, columns: freeze.xSplit, startRow: freeze.startRow, startColumn: freeze.startColumn } : null
    const filter = (fSheet as unknown as WithFilter).getFilter?.() ?? null
    if (filter) {
      const range = filter.getRange().getRange()
      const columns: Record<number, unknown> = {}
      for (let c = range.startColumn; c <= range.endColumn; c++) {
        const criteria = filter.getColumnFilterCriteria(c)
        if (criteria) columns[c] = JSON.parse(JSON.stringify(criteria))
      }
      view.filter = { range: { startRow: range.startRow, endRow: range.endRow, startColumn: range.startColumn, endColumn: range.endColumn }, columns }
    } else view.filter = null
    if (active) {
      const ranges = fSheet.getSelection()?.getActiveRangeList() ?? []
      view.selection = ranges.map((r: { getRange(): { startRow: number; endRow: number; startColumn: number; endColumn: number } }) => {
        const { startRow, endRow, startColumn, endColumn } = r.getRange()
        return { startRow, endRow, startColumn, endColumn }
      })
      const current = fSheet.getSelection()?.getCurrentCell()
      if (current) view.activeCell = { row: current.actualRow, column: current.actualColumn }
      const scroll = viewApi.getScrollState?.()
      if (scroll) view.topLeft = { row: scroll.sheetViewStartRow ?? 0, column: scroll.sheetViewStartColumn ?? 0 }
    }
    return view
  }

  /** Adds (or replaces, by name) a view of how the workbook is shown now. */
  add(name: string): CustomView | null {
    const fWorkbook = this.api.getActiveWorkbook()
    const clean = name.trim()
    if (!fWorkbook || !clean) return null
    const active = fWorkbook.getActiveSheet()
    const unitId = fWorkbook.getId()
    const existing = this.list(unitId).find((v) => v.name.toLowerCase() === clean.toLowerCase())
    const view: CustomView = {
      guid: existing?.guid ?? newGuid(),
      name: clean,
      activeSheetId: active.getSheetId(),
      sheets: Object.fromEntries(fWorkbook.getSheets().map((fSheet) => [fSheet.getSheetId(), this.captureSheet(fSheet, fSheet.getSheetId() === active.getSheetId())])),
    }
    this.store.update(unitId, (state) => ({ ...state, views: [...state.views.filter((v) => v.guid !== view.guid), view] }))
    return view
  }

  remove(unitId: string, guid: string): boolean {
    return this.store.update(unitId, (state) => ({ ...state, views: state.views.filter((v) => v.guid !== guid) }))
  }

  /** Shows the workbook as the view describes. */
  apply(guid: string): boolean {
    const fWorkbook = this.api.getActiveWorkbook()
    if (!fWorkbook) return false
    const view = this.list(fWorkbook.getId()).find((v) => v.guid === guid)
    if (!view) return false
    for (const [sheetId, sheetView] of Object.entries(view.sheets)) {
      const fSheet = fWorkbook.getSheetBySheetId(sheetId)
      if (fSheet) this.applySheet(fWorkbook, fSheet, sheetView, sheetId === view.activeSheetId)
    }
    return true
  }

  private applySheet(fWorkbook: FWorkbook, fSheet: FWorksheet, view: SheetView, active: boolean): void {
    const sheet = fSheet.getSheet()
    const config = sheet.getConfig()
    if (view.hiddenRows) {
      const want = new Set(view.hiddenRows)
      const now = Object.entries(config.rowData ?? {}).filter(([, row]) => (row as { hd?: number } | null)?.hd === 1).map(([r]) => Number(r))
      for (const [start, count] of runsOf(now.filter((r) => !want.has(r)))) fSheet.showRows(start, count)
      for (const [start, count] of runsOf(view.hiddenRows.filter((r) => !now.includes(r)))) fSheet.hideRows(start, count)
    }
    if (view.hiddenColumns) {
      const want = new Set(view.hiddenColumns)
      const now = Object.entries(config.columnData ?? {}).filter(([, column]) => (column as { hd?: number } | null)?.hd === 1).map(([c]) => Number(c))
      for (const [start, count] of runsOf(now.filter((c) => !want.has(c)))) fSheet.showColumns(start, count)
      for (const [start, count] of runsOf(view.hiddenColumns.filter((c) => !now.includes(c)))) fSheet.hideColumns(start, count)
    }
    if (view.frozen !== undefined) {
      const current = fSheet.getFreeze()
      const want = view.frozen
      if (!want) {
        if (current && (current.xSplit > 0 || current.ySplit > 0)) fSheet.cancelFreeze()
      } else if (!current || current.xSplit !== want.columns || current.ySplit !== want.rows || current.startRow !== want.startRow || current.startColumn !== want.startColumn) {
        fSheet.setFreeze({ xSplit: want.columns, ySplit: want.rows, startRow: want.startRow, startColumn: want.startColumn })
      }
    }
    if (view.filter !== undefined) {
      const withFilter = fSheet as unknown as WithFilter
      const current = withFilter.getFilter?.() ?? null
      if (!view.filter) current?.remove()
      else {
        let filter = current
        const r = view.filter.range
        const sameRange = filter && JSON.stringify(filter.getRange().getRange()) === JSON.stringify({ ...filter.getRange().getRange(), ...r })
        if (filter && !sameRange) {
          filter.remove()
          filter = null
        }
        filter ??= (fSheet.getRange(r.startRow, r.startColumn, r.endRow - r.startRow + 1, r.endColumn - r.startColumn + 1) as unknown as { createFilter?(): FilterLike | null }).createFilter?.() ?? null
        if (filter) {
          filter.removeFilterCriteria()
          for (const [column, criteria] of Object.entries(view.filter.columns)) filter.setColumnFilterCriteria(Number(column), criteria)
        }
      }
    }
    const viewApi = fSheet as unknown as WithView
    if (view.zoom && viewApi.zoom) viewApi.zoom(view.zoom)
    if (active) {
      fWorkbook.setActiveSheet(fSheet)
      if (view.selection?.length) {
        const first = view.selection[0]
        fSheet.getRange(first.startRow, first.startColumn, first.endRow - first.startRow + 1, first.endColumn - first.startColumn + 1).activate()
      }
      if (view.topLeft && viewApi.scrollToCell) viewApi.scrollToCell(view.topLeft.row, view.topLeft.column)
    }
  }

  dispose(): void {
    this.store.dispose()
  }
}
