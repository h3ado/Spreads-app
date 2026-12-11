/**
 * Dashboards: slicers and timelines over tables, ranges, charts and data tables
 * (slicers.ts), dashboard mode (mode.ts), the Layout helper (layout.ts), input
 * cells and dashboard sharing (share.ts). One controller per running grid; the UI
 * (ui/) and `window.__dashboard` talk to it.
 */
import type { FUniver, IDisposable, Injector, Univer } from '@univerjs/presets'
import { ICommandService } from '@univerjs/presets'
import type { ISheetFloatDom } from '@univerjs/preset-sheets-drawing'
import { IDrawingManagerService, ISheetDrawingService, SetSheetDrawingCommand } from '@univerjs/preset-sheets-drawing'
import { SetSheetFilterRangeCommand } from '@univerjs/sheets-filter'
import { onDocumentEvent } from '../app/documents'
import { getCollab } from '../collab/current'
import { getController as peekDataController } from '../data/current'
import { loadDataController } from '../data/index'
import type { CellRange } from '../data/pivot/model'
import { SLICER_COMPONENT_KEY, type SlicerSource, type SlicerSpec, type TimelineUnit } from '../data/pivot/slicers'
import { cellIsoDate } from './keys'
import { applyLayout, type Box, type LayoutAction } from './layout'
import { DashboardMode } from './mode'
import { type DashboardSettings, toggleInputCells } from './model'
import { captureDashboardFlag, dashboardFlag, dashboardFor, dashboardLink, forgetDashboard } from './share'
import { autoFilterRange, type Dataset, datasetAt, readColumn, tableDataset } from './sheet-data'
import { SlicerRuntime } from './slicers'
import { DashboardStore } from './store'

export type DashboardDialog =
  | { kind: 'insert'; slicerKind: 'list' | 'timeline'; unitId: string; source: SlicerSource; data: Dataset; dateColumns: string[] }
  | { kind: 'connections'; slicerId: string }
  | { kind: 'slicerSettings'; slicerId: string }
  | { kind: 'settings' }
  | { kind: 'share'; sheetId: string; url?: string; error?: string; busy?: boolean }
  | null

export interface Notice {
  text: string
  kind: 'info' | 'warning' | 'error'
}

const newId = (prefix: string) => `${prefix}_${Date.now().toString(36)}${Math.random().toString(36).slice(2, 8)}`

export class DashboardController {
  readonly injector: Injector
  readonly api: FUniver
  readonly store: DashboardStore
  readonly runtime: SlicerRuntime
  readonly mode: DashboardMode
  dialog: DashboardDialog = null
  notice: Notice | null = null
  private version = 0
  private readonly listeners = new Set<() => void>()
  private readonly disposables: IDisposable[] = []
  private noticeTimer: ReturnType<typeof setTimeout> | null = null

  constructor(engine: { univer: Univer; univerAPI: FUniver }) {
    this.api = engine.univerAPI
    this.injector = engine.univer.__getInjector()
    captureDashboardFlag()
    this.store = new DashboardStore(this.injector)
    this.runtime = new SlicerRuntime({
      injector: this.injector,
      activeUnitId: () => this.api.getActiveWorkbook()?.getId() ?? null,
      isViewer: (unitId) => this.isViewer(unitId),
      dataController: () => loadDataController().catch(() => null),
      peekDataController: () => peekDataController(),
      notify: (text, kind) => this.notify(text, kind),
    })
    this.mode = new DashboardMode({
      injector: this.injector,
      api: this.api,
      settings: (unitId) => this.store.get(unitId),
      isViewer: (unitId) => this.isViewer(unitId),
      notify: (text, kind) => this.notify(text, kind),
      changed: () => this.bump(),
      userExit: () => forgetDashboard(),
    })
    this.disposables.push({ dispose: this.runtime.subscribe(() => this.bump()) })
    this.disposables.push({
      dispose: this.store.subscribe((event) => {
        if (event.type === 'load') {
          // After the whole workbook (drawings included) has loaded.
          setTimeout(() => this.afterLoad(event.unitId), 0)
        } else if (event.type === 'change') {
          this.mode.sync()
        } else if (event.type === 'unload') {
          this.runtime.unloaded(event.unitId)
          if (this.mode.state.unitId === event.unitId) this.mode.exit()
        }
        this.bump()
      }),
    })
    this.disposables.push({
      dispose: onDocumentEvent((event) => {
        if (event.type !== 'loaded' || !event.shared) return
        const unitId = this.api.getActiveWorkbook()?.getId()
        const sheetId = unitId ? dashboardFor(unitId) : null
        if (unitId && sheetId !== null) setTimeout(() => this.enterMode({ sheetId: sheetId || undefined }), 50)
      }),
    })
    // A dashboard link pasted into an open tab.
    const onHash = () => {
      if (dashboardFlag(location.hash) !== null) captureDashboardFlag()
    }
    window.addEventListener('hashchange', onHash, true)
    this.disposables.push({ dispose: () => window.removeEventListener('hashchange', onHash, true) })
  }

  dispose(): void {
    this.mode.dispose()
    this.runtime.dispose()
    this.store.dispose()
    this.disposables.forEach((d) => d.dispose())
    this.listeners.clear()
  }

  // ---------------------------------------------------------------- state

  subscribe = (listener: () => void): (() => void) => {
    this.listeners.add(listener)
    return () => this.listeners.delete(listener)
  }

  getVersion = (): number => this.version

  bump(): void {
    this.version += 1
    for (const listener of [...this.listeners]) listener()
  }

  notify(text: string, kind: Notice['kind'] = 'info'): void {
    this.notice = { text, kind }
    if (this.noticeTimer) clearTimeout(this.noticeTimer)
    this.noticeTimer = setTimeout(() => {
      this.notice = null
      this.bump()
    }, kind === 'info' ? 3500 : 6000)
    this.bump()
  }

  open(dialog: DashboardDialog): void {
    this.dialog = dialog
    this.bump()
  }

  close(): void {
    this.dialog = null
    this.bump()
  }

  activeUnitId(): string | null {
    return this.api.getActiveWorkbook()?.getId() ?? null
  }

  /** Whether this tab only views the workbook (a collaboration view link). */
  isViewer(unitId: string): boolean {
    const doc = getCollab()?.state.doc
    return !!doc && doc.role === 'view' && unitId === `shared-${doc.id}`
  }

  private afterLoad(unitId: string): void {
    this.runtime.loaded(unitId)
    if (this.store.get(unitId).openInDashboard && this.activeUnitId() === unitId && !this.mode.state.active) this.enterMode()
  }

  // ---------------------------------------------------------------- settings

  settings(unitId = this.activeUnitId()): DashboardSettings {
    return unitId ? this.store.get(unitId) : this.store.get('')
  }

  setSettings(change: Partial<DashboardSettings>, unitId = this.activeUnitId()): boolean {
    if (!unitId) return false
    return this.store.set(unitId, { ...this.store.get(unitId), ...change })
  }

  /** Marks (or unmarks) the selected cells as input cells, which stay editable in dashboard mode. */
  markInputCells(remove = false): boolean {
    const fWorkbook = this.api.getActiveWorkbook()
    const range = fWorkbook?.getActiveRange()?.getRange()
    if (!fWorkbook || !range) return false
    const sheetId = fWorkbook.getActiveSheet().getSheetId()
    const area: CellRange = { startRow: range.startRow, endRow: range.endRow, startColumn: range.startColumn, endColumn: range.endColumn }
    const ok = this.store.set(fWorkbook.getId(), toggleInputCells(this.store.get(fWorkbook.getId()), sheetId, area, remove))
    if (ok) this.notify(remove ? 'Those cells are no longer input cells.' : 'Input cells stay editable in dashboard mode.')
    return ok
  }

  // ---------------------------------------------------------------- inserting slicers

  /**
   * Insert > Slicer / Timeline from the selection: a Univer table or AutoFilter
   * range around it, or the selected range. Pivots keep their own flow (the pivot
   * builder's field menu). Opens the column picker.
   */
  insertFromSelection(kind: 'list' | 'timeline'): boolean {
    const fWorkbook = this.api.getActiveWorkbook()
    const range = fWorkbook?.getActiveRange()?.getRange()
    if (!fWorkbook || !range) return false
    const unitId = fWorkbook.getId()
    const sheetId = fWorkbook.getActiveSheet().getSheetId()
    const pivots = peekDataController()?.pivots
    const pivot = pivots?.list(unitId).find((p) => p.anchor.sheetId === sheetId && p.footprint && range.startRow >= p.anchor.row && range.startRow < p.anchor.row + p.footprint.rows && range.startColumn >= p.anchor.column && range.startColumn < p.anchor.column + p.footprint.columns)
    if (pivot) {
      void peekDataController()?.openPanel({ kind: 'pivot', pivotId: pivot.id })
      this.notify('Add a slicer to a pivot table from its field list (the ⋯ menu next to a field).')
      return false
    }
    const found = datasetAt(this.injector, unitId, sheetId, { startRow: range.startRow, endRow: range.endRow, startColumn: range.startColumn, endColumn: range.endColumn })
    if (!found || found.data.endRow < found.data.startRow) {
      this.notify('Select a table, or a range with a header row, to add a slicer.', 'warning')
      return false
    }
    const dateColumns = found.data.headers.filter((header) => readColumn(this.injector, unitId, found.data, header)?.cells.some((cell) => cellIsoDate(cell) !== null))
    if (kind === 'timeline' && !dateColumns.length) {
      this.notify('A timeline needs a column of dates.', 'warning')
      return false
    }
    this.open({ kind: 'insert', slicerKind: kind, unitId, source: found.source, data: found.data, dateColumns })
    return true
  }

  /**
   * Adds one slicer (or timeline) per column, side by side next to the data.
   * A plain range gets an AutoFilter first, so the slicer has something to filter.
   * Returns the new slicer ids.
   */
  insertSlicers(columns: string[], kind: 'list' | 'timeline', source: SlicerSource, options: { sheetId?: string; at?: { left: number; top: number } } = {}): string[] {
    const fWorkbook = this.api.getActiveWorkbook()
    const unitId = fWorkbook?.getId()
    if (!fWorkbook || !unitId || !columns.length) return []
    if (this.isViewer(unitId)) {
      this.notify('You can view this workbook but not add slicers.', 'warning')
      return []
    }
    const sheetId = options.sheetId ?? fWorkbook.getActiveSheet().getSheetId()
    const fSheet = fWorkbook.getSheetBySheetId(sheetId)
    if (!fSheet) return []
    if (source.kind === 'range' && !autoFilterRange(this.injector, unitId, source.sheetId)) {
      this.injector.get(ICommandService).syncExecuteCommand(SetSheetFilterRangeCommand.id, { unitId, subUnitId: source.sheetId, range: source.range })
    }
    const skeleton = fSheet.getSkeleton() as unknown as { rowHeaderWidth: number; columnHeaderHeight: number; rowHeightAccumulation: number[]; columnWidthAccumulation: number[] } | null
    const data = source.kind === 'dataTable' ? null : datasetAt(this.injector, unitId, source.kind === 'range' ? source.sheetId : sheetId, source.kind === 'range' ? source.range : { startRow: 0, endRow: 0, startColumn: 0, endColumn: 0 })?.data
    const tableArea = source.kind === 'table' ? this.tableRange(unitId, source.tableId) : source.kind === 'range' ? source.range : null
    const nextColumn = Math.min((tableArea?.endColumn ?? data?.endColumn ?? 4) + 2, fSheet.getMaxColumns() - 1)
    const headerX = skeleton?.rowHeaderWidth ?? 46
    const headerY = skeleton?.columnHeaderHeight ?? 20
    const baseX = options.at?.left ?? headerX + (skeleton?.columnWidthAccumulation?.[nextColumn - 1] ?? nextColumn * 88) + 8
    const baseY = options.at?.top ?? headerY + ((tableArea?.startRow ?? 0) > 0 ? skeleton?.rowHeightAccumulation?.[(tableArea?.startRow ?? 1) - 1] ?? 0 : 0) + 4
    const existing = this.runtime.slicers(unitId).filter((ref) => ref.sheetId === sheetId).length
    const ids: string[] = []
    columns.forEach((column, i) => {
      const id = newId('slicer')
      const spec: SlicerSpec = kind === 'timeline'
        ? { id, pivotIds: [], column, kind, selected: null, unit: 'month' as TimelineUnit, from: null, to: null, source }
        : { id, pivotIds: [], column, kind, selected: null, source }
      const size = kind === 'timeline' ? { width: 460, height: 120 } : { width: 190, height: 240 }
      const x = baseX + (kind === 'timeline' ? 0 : (i + existing) * 24 + i * 176)
      const y = baseY + (kind === 'timeline' ? (i + existing) * 128 : (i + existing) * 24)
      const added = fSheet.addFloatDomToPosition({
        componentKey: SLICER_COMPONENT_KEY,
        initPosition: { startX: x, endX: x + size.width, startY: y, endY: y + size.height },
        data: { slicer: spec } as unknown as ISheetFloatDom['data'],
        allowTransform: true,
      }, id)
      if (added) ids.push(id)
    })
    return ids
  }

  private tableRange(unitId: string, tableId: string): CellRange | null {
    const data = tableDataset(this.injector, unitId, tableId)
    return data ? { startRow: data.headerRow, endRow: data.endRow, startColumn: data.startColumn, endColumn: data.endColumn } : null
  }

  // ---------------------------------------------------------------- dashboard mode

  enterMode(options: { sheets?: string[]; sheetId?: string } = {}): boolean {
    const ok = this.mode.enter(options)
    if (ok) this.notify('Dashboard mode. Press Esc or "Exit dashboard" to leave.')
    return ok
  }

  exitMode(): void {
    this.mode.exit()
    forgetDashboard()
  }

  toggleMode(): void {
    if (this.mode.state.active) this.exitMode()
    else this.enterMode()
  }

  // ---------------------------------------------------------------- layout

  /** Floating objects (charts, slicers, shapes, pictures) currently selected on the active sheet. */
  selectedObjects(): Array<{ unitId: string; sheetId: string; id: string }> {
    const focused = this.injector.get(IDrawingManagerService).getFocusDrawings()
    return focused.map((d) => ({ unitId: d.unitId, sheetId: d.subUnitId, id: d.drawingId }))
  }

  /** Snap, align, distribute or size the selected objects (or, for snap, every object on the sheet): one undo step. */
  layout(action: LayoutAction, ids?: string[]): boolean {
    const fWorkbook = this.api.getActiveWorkbook()
    if (!fWorkbook) return false
    const unitId = fWorkbook.getId()
    const fSheet = fWorkbook.getActiveSheet()
    const sheetId = fSheet.getSheetId()
    const service = this.injector.get(ISheetDrawingService)
    const all = Object.values(service.getDrawingData(unitId, sheetId) ?? {}) as ISheetFloatDom[]
    const chosen = ids ?? this.selectedObjects().filter((d) => d.sheetId === sheetId).map((d) => d.id)
    const targets = (chosen.length ? all.filter((d) => chosen.includes(d.drawingId)) : action.kind === 'snap' ? all : [])
      // Keep the order objects were chosen in (the first is the reference for "same size").
      .sort((a, b) => (chosen.length ? chosen.indexOf(a.drawingId) - chosen.indexOf(b.drawingId) : 0))
    if (!targets.length) {
      this.notify(action.kind === 'snap' ? 'There are no objects on this sheet.' : 'Select two or more objects first (Shift-click to add one).', 'warning')
      return false
    }
    const boxes: Box[] = targets.map((d) => ({ left: d.transform?.left ?? 0, top: d.transform?.top ?? 0, width: d.transform?.width ?? 100, height: d.transform?.height ?? 100 }))
    const skeleton = fSheet.getSkeleton() as unknown as { rowHeaderWidth: number; columnHeaderHeight: number; rowHeightAccumulation: number[]; columnWidthAccumulation: number[] } | null
    const origin = { x: skeleton?.rowHeaderWidth ?? 46, y: skeleton?.columnHeaderHeight ?? 20 }
    const next = applyLayout(boxes, action, origin)
    const changed = targets.map((drawing, i) => ({ drawing, box: next[i] })).filter(({ box }, i) => JSON.stringify(box) !== JSON.stringify(boxes[i]))
    if (!changed.length) return false
    const drawings = changed.map(({ drawing, box }) => {
      const from = this.markerAt(fSheet, box.left, box.top)
      const to = this.markerAt(fSheet, box.left + box.width, box.top + box.height)
      return {
        ...drawing,
        transform: { ...drawing.transform, left: box.left, top: box.top, width: box.width, height: box.height },
        axisAlignSheetTransform: { from, to },
      }
    })
    return this.injector.get(ICommandService).syncExecuteCommand(SetSheetDrawingCommand.id, { unitId, drawings })
  }

  private markerAt(fSheet: ReturnType<NonNullable<ReturnType<FUniver['getActiveWorkbook']>>['getActiveSheet']>, x: number, y: number) {
    const skeleton = fSheet.getSkeleton() as unknown as { rowHeaderWidth: number; columnHeaderHeight: number; rowHeightAccumulation: number[]; columnWidthAccumulation: number[] } | null
    const sheet = fSheet.getSheet()
    const width = (c: number) => skeleton?.columnWidthAccumulation ? skeleton.columnWidthAccumulation[c] - (c ? skeleton.columnWidthAccumulation[c - 1] : 0) : sheet.getColumnWidth(c)
    const height = (r: number) => skeleton?.rowHeightAccumulation ? skeleton.rowHeightAccumulation[r] - (r ? skeleton.rowHeightAccumulation[r - 1] : 0) : sheet.getRowHeight(r)
    let gx = Math.max(0, x - (skeleton?.rowHeaderWidth ?? 46))
    let column = 0
    while (column < sheet.getColumnCount() - 1 && gx >= width(column)) gx -= width(column++)
    let gy = Math.max(0, y - (skeleton?.columnHeaderHeight ?? 20))
    let row = 0
    while (row < sheet.getRowCount() - 1 && gy >= height(row)) gy -= height(row++)
    return { column, columnOffset: gx, row, rowOffset: gy }
  }

  // ---------------------------------------------------------------- sharing

  /**
   * Share dashboard: shares the workbook if it is not shared yet (sign-in first
   * when needed), then makes a view link that opens straight into dashboard mode.
   */
  async shareDashboard(sheetId = this.api.getActiveWorkbook()?.getActiveSheet().getSheetId() ?? ''): Promise<string | null> {
    const collab = getCollab()
    this.open({ kind: 'share', sheetId, busy: true })
    try {
      if (!collab || !collab.state.available) throw new Error('Sharing needs the collaboration server (npm run dev or npm run serve).')
      if (!collab.state.user) {
        this.close()
        await collab.afterSignIn(null)
        this.notify('Sign in, then choose Share Dashboard again.', 'info')
        return null
      }
      if (!collab.state.doc) {
        const name = this.api.getActiveWorkbook()?.getName() || 'Dashboard'
        await collab.share(name)
      }
      if (collab.state.doc?.role !== 'owner' && collab.state.doc?.role !== 'edit') throw new Error('Only people who can edit this workbook can share it.')
      // The workbook was re-opened as the shared copy: its sheet ids are kept.
      const { url } = await collab.createLink('view', null)
      const link = dashboardLink(url, sheetId)
      this.open({ kind: 'share', sheetId, url: link })
      return link
    } catch (error) {
      this.open({ kind: 'share', sheetId, error: error instanceof Error ? error.message : String(error) })
      return null
    }
  }
}

