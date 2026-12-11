/**
 * Dashboard mode: the workbook as a finished dashboard. The ribbon, formula bar,
 * app bar and sheet tabs go away, the dashboard sheets lose their gridlines and
 * row/column headers, objects can no longer be moved, and only input cells (and
 * cells form controls write to) can be edited. Slicers, timelines, filters, charts
 * and form controls keep working. Esc or the floating button leaves.
 *
 * Nothing here changes the saved workbook: the sheet display settings are changed
 * on the live sheet objects and restored on exit (and before every save, see
 * `withNormalView`), and edits are refused by a command guard before they run.
 */
import type { FUniver, IDisposable, Injector, Workbook, Worksheet } from '@univerjs/presets'
import { CanceledError, ICommandService, IResourceLoaderService, IUniverInstanceService, UniverInstanceType } from '@univerjs/presets'
import { IRenderManagerService, SheetSkeletonManagerService } from '@univerjs/preset-sheets-core'
import { IDrawingManagerService, ISheetDrawingService } from '@univerjs/preset-sheets-drawing'
import type { ISheetFloatDom } from '@univerjs/preset-sheets-drawing'
import type { CellRange } from '../data/pivot/model'
import { SLICER_COMPONENT_KEY } from '../data/pivot/slicers'
import { OBJECT_COMPONENT_KEY, readObject } from '../objects/model'
import { parseCell, parseRange } from '../io/a1'
import { dashboardVerdict, type DashboardSettings, inInputCells } from './model'

interface SavedSheet {
  showGridlines: number | undefined
  rowHidden: number | undefined
  columnHidden: number | undefined
}

export interface ModeState {
  active: boolean
  unitId: string | null
  sheets: string[]
  showTabs: boolean
}

export interface ModeHost {
  injector: Injector
  api: FUniver
  settings(unitId: string): DashboardSettings
  /** Whether this session only views the workbook (then no cell is editable). */
  isViewer(unitId: string): boolean
  notify(text: string, kind?: 'info' | 'warning' | 'error'): void
  changed(): void
  /** The person left the mode (Esc). */
  userExit?(): void
}

const BODY_CLASS = 'sa-dashboard-mode'

export class DashboardMode {
  state: ModeState = { active: false, unitId: null, sheets: [], showTabs: true }
  private saved = new Map<string, SavedSheet>()
  private readonly disposables: IDisposable[] = []
  private lastNotice = 0
  /** Undoes the save wrappers installed while the mode is on. */
  private unpatch: (() => void) | null = null
  /** Sheets whose header viewports were shrunk; put back when next shown after the mode ends. */
  private readonly shrunk = new Set<string>()
  /** The marks on the input cells of the sheet shown. */
  private highlight: IDisposable | null = null

  constructor(private readonly host: ModeHost) {
    const commands = host.injector.get(ICommandService)
    this.disposables.push(commands.beforeCommandExecuted((info, options) => {
      if (!this.state.active || options?.fromCollab || options?.fromChangeset || options?.onlyLocal) return
      const unitId = (info.params as { unitId?: string } | undefined)?.unitId
      if (unitId && unitId !== this.state.unitId) return
      const verdict = dashboardVerdict({ id: info.id, type: info.type ?? 0, params: info.params }, this.guardContext())
      if (verdict.allow) return
      this.refuse(verdict.reason)
      throw new CanceledError()
    }))
    const api = host.api
    this.disposables.push(api.addEvent(api.Event.BeforeSheetEditStart, (params) => {
      if (!this.state.active) return
      const sheetId = params.worksheet.getSheetId()
      if (this.editable(sheetId, { startRow: params.row, endRow: params.row, startColumn: params.column, endColumn: params.column })) return
      params.cancel = true
      this.refuse('This dashboard is read-only. Only the highlighted input cells can be changed.')
    }))
    // Row and column headers live in viewports sized when a sheet is first drawn: resize them on every switch.
    this.disposables.push(api.addEvent(api.Event.ActiveSheetChanged, () => setTimeout(() => this.syncHeaders(), 0)))
    const onKey = (event: KeyboardEvent) => {
      if (!this.state.active || event.key !== 'Escape') return
      // Esc in an open cell editor (an input cell), a form field or a dialog belongs to them.
      const target = event.target as HTMLElement | null
      if (target && target.closest('input, textarea, select, [role="dialog"]')) return
      const workbook = this.host.api.getActiveWorkbook() as unknown as { isCellEditing?: () => boolean } | null
      if (workbook?.isCellEditing?.()) return
      this.exit()
      this.host.userExit?.()
    }
    // Capture: the grid's own key handling stops Esc from reaching the window otherwise.
    window.addEventListener('keydown', onKey, true)
    this.disposables.push({ dispose: () => window.removeEventListener('keydown', onKey, true) })
  }

  dispose(): void {
    if (this.state.active) this.exit()
    this.disposables.forEach((d) => d.dispose())
  }

  private refuse(reason: string): void {
    // One message per burst (a drag fires many commands).
    if (Date.now() - this.lastNotice < 1500) return
    this.lastNotice = Date.now()
    this.host.notify(reason, 'warning')
  }

  private workbook(): Workbook | null {
    const unitId = this.state.unitId
    return unitId ? this.host.injector.get(IUniverInstanceService).getUnit<Workbook>(unitId, UniverInstanceType.UNIVER_SHEET) ?? null : null
  }

  /** Input cells plus the cells form controls on that sheet are linked to. */
  editable(sheetId: string, range: CellRange): boolean {
    const unitId = this.state.unitId
    if (!unitId || this.host.isViewer(unitId)) return false
    const inputs = [...(this.host.settings(unitId).inputCells[sheetId] ?? []), ...this.controlLinks(unitId, sheetId)]
    return inInputCells(inputs, range)
  }

  private controlLinks(unitId: string, sheetId: string): CellRange[] {
    const out: CellRange[] = []
    const workbook = this.workbook()
    const drawings = this.host.injector.get(ISheetDrawingService)
    for (const sheet of workbook?.getSheets() ?? []) {
      for (const drawing of Object.values(drawings.getDrawingData(unitId, sheet.getSheetId()) ?? {})) {
        const dom = drawing as ISheetFloatDom
        if (dom.componentKey !== OBJECT_COMPONENT_KEY) continue
        const spec = readObject((dom.data as { object?: unknown } | undefined)?.object) as { linkedCell?: string } | null
        const link = spec?.linkedCell
        if (!link) continue
        const bang = link.lastIndexOf('!')
        const sheetName = bang > 0 ? link.slice(0, bang).replace(/^'|'$/g, '').replace(/''/g, "'") : null
        const target = sheetName ? workbook?.getSheetBySheetName(sheetName)?.getSheetId() : sheet.getSheetId()
        if (target !== sheetId) continue
        const ref = (bang > 0 ? link.slice(bang + 1) : link).replace(/\$/g, '')
        const cell = parseCell(ref)
        const range = cell ? { startRow: cell.row, endRow: cell.row, startColumn: cell.column, endColumn: cell.column } : parseRange(ref)
        if (range) out.push(range)
      }
    }
    return out
  }

  private guardContext() {
    const workbook = this.workbook()
    const active = workbook?.getActiveSheet()
    const drawings = this.host.injector.get(ISheetDrawingService)
    return {
      sheets: this.state.sheets,
      activeSheetId: active?.getSheetId() ?? '',
      editable: (sheetId: string, range: CellRange) => this.editable(sheetId, range),
      selection: (): CellRange[] => {
        const range = this.host.api.getActiveWorkbook()?.getActiveRange()?.getRange()
        return range ? [{ startRow: range.startRow, endRow: range.endRow, startColumn: range.startColumn, endColumn: range.endColumn }] : []
      },
      drawingUpdateAllowed: (params: unknown) => {
        const { unitId, drawings: list } = (params ?? {}) as { unitId?: string; drawings?: Array<Partial<ISheetFloatDom>> }
        if (!unitId || !Array.isArray(list)) return false
        return list.every((next) => {
          const current = next.subUnitId && next.drawingId ? drawings.getDrawingByParam({ unitId, subUnitId: next.subUnitId, drawingId: next.drawingId }) as ISheetFloatDom | undefined : undefined
          if (!current) return false
          // Slicers and form controls may change what they hold, never where they are.
          if (current.componentKey !== SLICER_COMPONENT_KEY && current.componentKey !== OBJECT_COMPONENT_KEY) return false
          const box = (t: unknown) => {
            const { left = 0, top = 0, width = 0, height = 0 } = (t ?? {}) as Record<string, number>
            return [left, top, width, height].map(Math.round).join(',')
          }
          return next.transform === undefined || box(next.transform) === box(current.transform)
        })
      },
    }
  }

  // ---------------------------------------------------------------- entering and leaving

  /** Turns dashboard mode on for the active workbook, showing `sheets` (default: its settings, else the active sheet). */
  enter(options: { sheets?: string[]; sheetId?: string } = {}): boolean {
    const fWorkbook = this.host.api.getActiveWorkbook()
    if (!fWorkbook) return false
    if (this.state.active) this.exit()
    const unitId = fWorkbook.getId()
    const settings = this.host.settings(unitId)
    const workbook = fWorkbook.getWorkbook()
    const exists = (id: string) => !!workbook.getSheetBySheetId(id)
    let sheets = (options.sheets ?? settings.sheets).filter(exists)
    const activeId = fWorkbook.getActiveSheet().getSheetId()
    if (!sheets.length) sheets = [options.sheetId && exists(options.sheetId) ? options.sheetId : activeId]
    const first = options.sheetId && sheets.includes(options.sheetId) ? options.sheetId : sheets.includes(activeId) ? activeId : sheets[0]
    this.state = { active: true, unitId, sheets, showTabs: settings.showTabs && sheets.length > 1 }
    if (first !== activeId) {
      const target = fWorkbook.getSheetBySheetId(first)
      if (target) fWorkbook.setActiveSheet(target)
    }
    this.saved.clear()
    for (const sheetId of sheets) {
      const sheet = workbook.getSheetBySheetId(sheetId)
      if (sheet) this.hideChrome(sheetId, sheet)
    }
    this.patchSaves(workbook)
    this.setParts(false)
    this.host.injector.get(IDrawingManagerService).setDrawingEditable(false)
    document.body.classList.add(BODY_CLASS)
    this.syncHeaders()
    this.refresh()
    this.host.changed()
    return true
  }

  exit(): void {
    if (!this.state.active) return
    const workbook = this.workbook()
    for (const [sheetId, saved] of this.saved) {
      const sheet = workbook?.getSheetBySheetId(sheetId)
      if (!sheet) continue
      const config = sheet.getConfig()
      config.showGridlines = saved.showGridlines as never
      if (config.rowHeader) config.rowHeader.hidden = saved.rowHidden as never
      if (config.columnHeader) config.columnHeader.hidden = saved.columnHidden as never
    }
    this.saved.clear()
    this.unpatch?.()
    this.unpatch = null
    this.setParts(true)
    this.host.injector.get(IDrawingManagerService).setDrawingEditable(true)
    document.body.classList.remove(BODY_CLASS)
    this.state = { active: false, unitId: null, sheets: [], showTabs: true }
    this.syncHeaders()
    this.refresh()
    this.host.changed()
  }

  /** Shows one of the dashboard sheets. */
  show(sheetId: string): void {
    if (!this.state.active || !this.state.sheets.includes(sheetId)) return
    const fWorkbook = this.host.api.getActiveWorkbook()
    const target = fWorkbook?.getSheetBySheetId(sheetId)
    if (target) fWorkbook!.setActiveSheet(target)
    this.refresh()
    this.host.changed()
  }

  /**
   * Runs `work` (a save or an export) with the sheets' own display settings, so
   * dashboard mode never ends up in a file, then hides them again.
   */
  withNormalView<T>(work: () => T): T {
    if (!this.state.active) return work()
    const workbook = this.workbook()
    const now = new Map<string, SavedSheet>()
    for (const [sheetId, saved] of this.saved) {
      const sheet = workbook?.getSheetBySheetId(sheetId)
      if (!sheet) continue
      const config = sheet.getConfig()
      now.set(sheetId, { showGridlines: config.showGridlines, rowHidden: config.rowHeader?.hidden, columnHidden: config.columnHeader?.hidden })
      config.showGridlines = saved.showGridlines as never
      if (config.rowHeader) config.rowHeader.hidden = saved.rowHidden as never
      if (config.columnHeader) config.columnHeader.hidden = saved.columnHidden as never
    }
    try {
      return work()
    } finally {
      for (const [sheetId, state] of now) {
        const config = workbook?.getSheetBySheetId(sheetId)?.getConfig()
        if (!config) continue
        config.showGridlines = state.showGridlines as never
        if (config.rowHeader) config.rowHeader.hidden = state.rowHidden as never
        if (config.columnHeader) config.columnHeader.hidden = state.columnHidden as never
      }
    }
  }

  /**
   * The sheet display settings changed above live in the workbook's own data, so
   * every way of saving it (files, autosave, versions, sharing, collaboration
   * hashes) is wrapped to see the sheets' real settings while the mode is on.
   */
  private patchSaves(workbook: Workbook): void {
    const loader = this.host.injector.get(IResourceLoaderService) as { saveUnit: (unitId: string) => unknown }
    const saveUnit = loader.saveUnit
    const save = workbook.save
    loader.saveUnit = (unitId: string) => (unitId === this.state.unitId ? this.withNormalView(() => saveUnit.call(loader, unitId)) : saveUnit.call(loader, unitId))
    workbook.save = () => this.withNormalView(() => save.call(workbook))
    this.unpatch = () => {
      loader.saveUnit = saveUnit
      workbook.save = save
    }
  }

  private hideChrome(sheetId: string, sheet: Worksheet): void {
    const config = sheet.getConfig()
    this.saved.set(sheetId, { showGridlines: config.showGridlines, rowHidden: config.rowHeader?.hidden, columnHidden: config.columnHeader?.hidden })
    config.showGridlines = 0 as never
    config.rowHeader = { ...(config.rowHeader ?? { width: 46 }), hidden: 1 as never }
    config.columnHeader = { ...(config.columnHeader ?? { height: 20 }), hidden: 1 as never }
  }

  /** Settings changed (input cells): mark them again. */
  sync(): void {
    if (this.state.active) this.syncHeaders()
  }

  /** Shrinks the active sheet's header viewports to nothing in the mode, or restores them. */
  private syncHeaders(): void {
    const fWorkbook = this.host.api.getActiveWorkbook()
    if (!fWorkbook) return
    const sheet = fWorkbook.getActiveSheet().getSheet()
    const sheetId = sheet.getSheetId()
    const hide = this.state.active && this.state.unitId === fWorkbook.getId() && this.state.sheets.includes(sheetId)
    this.markInputs(hide ? sheetId : null)
    if (!hide && !this.shrunk.has(sheetId)) return
    try {
      const render = this.host.injector.get(IRenderManagerService).getRenderUnitById(fWorkbook.getId())
      const skeletons = render?.with(SheetSkeletonManagerService)
      if (!render || !skeletons) return
      const config = sheet.getConfig()
      skeletons.setRowHeaderSize(render, sheetId, hide ? 0 : config.rowHeader?.hidden ? 0 : config.rowHeader?.width ?? 46)
      skeletons.setColumnHeaderSize(render, sheetId, hide ? 0 : config.columnHeader?.hidden ? 0 : config.columnHeader?.height ?? 20)
      if (hide) this.shrunk.add(sheetId)
      else this.shrunk.delete(sheetId)
    } catch {
      // No renderer (headless).
    }
  }

  /** Outlines the input cells of the sheet shown, so people can see what they may change. */
  private markInputs(sheetId: string | null): void {
    this.highlight?.dispose()
    this.highlight = null
    const unitId = this.state.unitId
    const fSheet = this.host.api.getActiveWorkbook()?.getActiveSheet()
    if (!sheetId || !unitId || !fSheet || this.host.isViewer(unitId)) return
    const ranges = this.host.settings(unitId).inputCells[sheetId] ?? []
    if (!ranges.length) return
    try {
      const sheet = fSheet as unknown as { highlightRanges?: (ranges: unknown[], style?: unknown) => IDisposable; getRange(row: number, column: number, rows: number, columns: number): unknown }
      this.highlight = sheet.highlightRanges?.(ranges.map((r) => sheet.getRange(r.startRow, r.startColumn, r.endRow - r.startRow + 1, r.endColumn - r.startColumn + 1)), {
        fill: 'rgba(255, 196, 0, 0.14)', stroke: '#e0a800', strokeWidth: 1, widgets: {},
      }) ?? null
    } catch {
      // No renderer (headless).
    }
  }

  private setParts(visible: boolean): void {
    const api = this.host.api as FUniver & { setUIVisible?: (part: string, visible: boolean) => FUniver; Enum?: { BuiltInUIPart?: Record<string, string> } }
    const parts = api.Enum?.BuiltInUIPart
    if (!api.setUIVisible || !parts) return
    try {
      api.setUIVisible(parts.HEADER, visible)
      api.setUIVisible(parts.TOOLBAR, visible)
      api.setUIVisible(parts.FOOTER, visible)
    } catch {
      // Headless (tests): there is no UI to hide.
    }
  }

  private refresh(): void {
    try {
      this.host.api.getActiveWorkbook()?.getActiveSheet()?.refreshCanvas()
    } catch {
      // No canvas (headless).
    }
  }
}
