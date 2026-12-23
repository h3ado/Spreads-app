/**
 * Page Layout view's side of Univer. The selection and the cell editor are Univer's own: this
 * reads and sets the selection, and while a sheet is in the view tells Univer that a cell is where
 * the page shows it. Univer asks two services where a cell is on screen: one places the cell
 * editor (so typing, F2, formulas, validation and protection are the grid's own), the other the
 * popups that belong to a cell (a list's choices, comments, paste options). Both are asked on the
 * running services, and put back on dispose; nothing of Univer is copied.
 *
 * Picking cells while a formula is being typed goes through the grid itself: the press is replayed
 * on the canvas beneath, over the same cell, as src/phone/gestures.ts does with touches.
 */
import type { FUniver, IDisposable, Injector, IRange, Workbook, Worksheet } from '@univerjs/presets'
import { ICommandService, IContextService, RANGE_TYPE } from '@univerjs/presets'
import { DeviceInputEventType } from '@univerjs/engine-render'
import { IRefSelectionsService, REF_SELECTIONS_ENABLED, SelectionMoveType, SetSelectionsOperation, SheetsSelectionsService } from '@univerjs/sheets'
import { IEditorBridgeService, ScrollToRangeOperation, SetCellEditVisibleOperation, SheetCanvasPopManagerService, SheetCellEditorResizeService } from '@univerjs/sheets-ui'
import { ContextMenuPosition, IContextMenuService } from '@univerjs/ui'
import { focusGrid } from '../../a11y/landmarks'
import type { CellRange } from '../model'

export interface ScreenBox {
  /** Client pixels. */
  left: number
  top: number
  right: number
  bottom: number
  /** Size of the text there: the zoom times the page's scale. */
  scale: number
}

export type SelectKind = 'cells' | 'rows' | 'columns' | 'all'
export interface Selected extends CellRange {
  kind: SelectKind
}
export interface ViewSelection {
  ranges: Selected[]
  /** The active cell (its merged block). */
  primary: CellRange
}

const KIND: Record<SelectKind, RANGE_TYPE> = { cells: RANGE_TYPE.NORMAL, rows: RANGE_TYPE.ROW, columns: RANGE_TYPE.COLUMN, all: RANGE_TYPE.ALL }
export const MOVE = { start: SelectionMoveType.MOVE_START, moving: SelectionMoveType.MOVING, end: SelectionMoveType.MOVE_END }

interface Coords { startX: number; startY: number; endX: number; endY: number }
interface Bridge {
  refreshEditCellPosition(sizeOnly?: boolean): void
  getLatestEditCellState(): { position: Coords; scaleX: number; scaleY: number; row: number; column: number; documentLayoutObject?: { documentModel?: { setZoomRatio(zoom: number): void } | null } } | null | undefined
  getEditLocation(): { row: number; column: number } | null
  isVisible(): { visible: boolean }
  _currentEditCellLayout: { position: Coords; scaleX: number; scaleY: number } | null
  _currentEditCellLayout$: { next(value: unknown): void }
}
interface Popups {
  _calcCellPositionByCell(row: number, column: number, ...rest: unknown[]): { left: number; top: number; right: number; bottom: number }
}

export class UniverSide {
  readonly commands: ICommandService
  private readonly contexts: IContextService
  private readonly selections: SheetsSelectionsService
  private readonly bridge: Bridge
  private readonly undo: Array<() => void> = []

  constructor(private readonly api: FUniver, private readonly injector: Injector, private readonly boxOf: (row: number, column: number, reveal: boolean) => ScreenBox | null) {
    this.commands = injector.get(ICommandService)
    this.contexts = injector.get(IContextService)
    this.selections = injector.get(SheetsSelectionsService)
    this.bridge = injector.get(IEditorBridgeService) as unknown as Bridge
    this.placeEditor()
    this.placePopups()
  }

  dispose(): void {
    this.undo.forEach((undo) => undo())
    this.undo.length = 0
  }

  // ------------------------------------------------------------------ the selection

  selection(workbook: Workbook, worksheet: Worksheet): ViewSelection | null {
    const all = this.selections.getWorkbookSelections(workbook.getUnitId())?.getSelectionsOfWorksheet(worksheet.getSheetId()) ?? []
    const last = all[all.length - 1]
    if (!last) return null
    const rows = worksheet.getRowCount() - 1
    const columns = worksheet.getColumnCount() - 1
    // Whole rows and columns may come without the other axis (NaN).
    const plain = (range: IRange): Selected => {
      const whole = (n: number, other: number) => (Number.isFinite(n) ? n : other)
      const out = { startRow: whole(range.startRow, 0), endRow: Math.min(rows, whole(range.endRow, rows)), startColumn: whole(range.startColumn, 0), endColumn: Math.min(columns, whole(range.endColumn, columns)) }
      const kind = range.rangeType === RANGE_TYPE.ROW ? 'rows' : range.rangeType === RANGE_TYPE.COLUMN ? 'columns' : range.rangeType === RANGE_TYPE.ALL ? 'all' : 'cells'
      return { ...out, kind }
    }
    const ranges = all.map((selection) => plain(selection.range))
    const p = last.primary
    const range = ranges[ranges.length - 1]
    const primary = p
      ? { startRow: p.startRow, endRow: p.endRow, startColumn: p.startColumn, endColumn: p.endColumn }
      : { startRow: range.startRow, endRow: range.startRow, startColumn: range.startColumn, endColumn: range.startColumn }
    return { ranges, primary }
  }

  /** Sets the selection; `keep` are the ranges selected before it (Ctrl or ⌘ held). */
  select(workbook: Workbook, worksheet: Worksheet, range: CellRange, cell: { row: number; column: number }, type: SelectionMoveType, kind: SelectKind = 'cells', keep: Selected[] = []): void {
    const primary = worksheet.getCellInfoInMergeData(cell.row, cell.column)
    const at = (r: CellRange, k: SelectKind) => ({ startRow: r.startRow, endRow: r.endRow, startColumn: r.startColumn, endColumn: r.endColumn, rangeType: KIND[k] })
    this.commands.syncExecuteCommand(SetSelectionsOperation.id, {
      unitId: workbook.getUnitId(),
      subUnitId: worksheet.getSheetId(),
      type,
      selections: [...keep.map((r) => ({ range: at(r, r.kind), primary: null, style: null })), { range: at(range, kind), primary, style: null }],
    })
  }

  /** Cells picked for a formula being typed (Univer draws these on the grid only). */
  picked(workbook: Workbook, worksheet: Worksheet): CellRange[] {
    if (!this.picking()) return []
    const all = this.injector.get(IRefSelectionsService).getWorkbookSelections(workbook.getUnitId())?.getSelectionsOfWorksheet(worksheet.getSheetId()) ?? []
    return all.map(({ range }) => range)
  }

  // ------------------------------------------------------------------ editing

  editing(): boolean {
    return this.bridge.isVisible().visible
  }

  /** A formula is being typed and a click would put a reference in it. */
  picking(): boolean {
    return !!this.contexts.getContextValue(REF_SELECTIONS_ENABLED)
  }

  startEdit(unitId: string): void {
    this.commands.syncExecuteCommand(SetCellEditVisibleOperation.id, { visible: true, eventType: DeviceInputEventType.Dblclick, unitId })
  }

  /** Ends editing as a click on another cell does, and gives the grid the keyboard. */
  endEdit(unitId: string): void {
    if (this.editing()) this.commands.syncExecuteCommand(SetCellEditVisibleOperation.id, { visible: false, eventType: DeviceInputEventType.PointerDown, unitId })
    focusGrid()
  }

  /** Puts an open editor back over its cell after the pages moved. */
  followEditor(): void {
    if (!this.editing()) return
    this.bridge.refreshEditCellPosition(false)
    this.injector.get(SheetCellEditorResizeService).fitTextSize()
  }

  contextMenu(event: MouseEvent, kind: SelectKind): void {
    this.injector.get(IContextMenuService).triggerContextMenu(event as never, kind === 'columns' ? ContextMenuPosition.COL_HEADER : kind === 'rows' ? ContextMenuPosition.ROW_HEADER : ContextMenuPosition.MAIN_AREA)
  }

  /** Replays a press, move or release on the grid beneath, over `cell`. */
  replay(type: 'pointerdown' | 'pointermove' | 'pointerup', event: PointerEvent, workbook: Workbook, cell: { row: number; column: number }): void {
    const unitId = workbook.getUnitId()
    const canvas = document.getElementById(`univer-sheet-main-canvas_${unitId}`)
    const sheet = this.api.getActiveWorkbook()?.getActiveSheet()
    if (!canvas || !sheet) return
    this.commands.syncExecuteCommand(ScrollToRangeOperation.id, { unitId, range: { startRow: cell.row, endRow: cell.row, startColumn: cell.column, endColumn: cell.column } })
    const rect = sheet.getRange(cell.row, cell.column).getCellRect()
    const zoom = sheet.getZoom() || 1
    const box = canvas.getBoundingClientRect()
    const point = { clientX: box.left + (rect.x + Math.min(rect.width / 2, 12)) * zoom, clientY: box.top + (rect.y + rect.height / 2) * zoom }
    canvas.dispatchEvent(new PointerEvent(type, {
      ...point, screenX: point.clientX, screenY: point.clientY, bubbles: true, cancelable: true, composed: true, pointerId: event.pointerId, pointerType: 'mouse', isPrimary: true,
      button: type === 'pointermove' ? -1 : 0, buttons: type === 'pointerup' ? 0 : 1, shiftKey: event.shiftKey, ctrlKey: event.ctrlKey, metaKey: event.metaKey,
    }))
  }

  private wrap<T extends object, K extends keyof T>(target: T, name: K, make: (original: T[K]) => T[K]): void {
    const original = target[name]
    if (typeof original !== 'function') return
    const own = Object.prototype.hasOwnProperty.call(target, name)
    target[name] = make(original.bind(target) as T[K])
    this.undo.push(() => {
      if (own) target[name] = original
      else delete target[name]
    })
  }

  private canvasBox(): DOMRect | null {
    const unitId = this.api.getActiveWorkbook()?.getId()
    return document.getElementById(`univer-sheet-main-canvas_${unitId}`)?.getBoundingClientRect() ?? null
  }

  /** Where the editor goes, as Univer keeps it: pixels from the grid's canvas. */
  private editorPlace(row: number, column: number, reveal: boolean): { position: Coords; scaleX: number; scaleY: number } | null {
    const box = this.boxOf(row, column, reveal)
    const canvas = this.canvasBox()
    if (!box || !canvas) return null
    return { position: { startX: box.left - canvas.left, startY: box.top - canvas.top, endX: box.right - canvas.left, endY: box.bottom - canvas.top }, scaleX: box.scale, scaleY: box.scale }
  }

  private placeEditor(): void {
    const { bridge } = this
    this.wrap(bridge, 'refreshEditCellPosition', (original) => (sizeOnly) => {
      original(sizeOnly)
      const at = bridge.getEditLocation()
      const place = at && bridge._currentEditCellLayout && this.editorPlace(at.row, at.column, !sizeOnly && bridge.isVisible().visible)
      if (!place) return
      bridge._currentEditCellLayout = { ...bridge._currentEditCellLayout!, ...place }
      bridge._currentEditCellLayout$.next(bridge._currentEditCellLayout)
    })
    this.wrap(bridge, 'getLatestEditCellState', (original) => () => {
      const state = original()
      const place = state && this.editorPlace(state.row, state.column, false)
      if (!place) return state
      state.documentLayoutObject?.documentModel?.setZoomRatio(place.scaleX)
      return { ...state, ...place }
    })
  }

  private placePopups(): void {
    const popups = this.injector.get(SheetCanvasPopManagerService) as unknown as Popups
    this.wrap(popups, '_calcCellPositionByCell', (original) => (row, column, ...rest) => {
      const box = this.boxOf(row, column, false)
      return box ? { left: box.left, top: box.top, right: box.right, bottom: box.bottom } : original(row, column, ...rest)
    })
  }

  listen(run: (command: { id: string; type?: number; params?: unknown }) => void): IDisposable {
    return this.commands.onCommandExecuted(run)
  }
}
