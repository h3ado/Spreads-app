/**
 * The glue between charts and the spreadsheet engine.
 *
 * A chart is a Univer floating DOM drawing whose `data` holds the chart spec.
 * That choice gives persistence (drawings are part of the workbook snapshot),
 * undo/redo and unsaved-changes tracking (every change is one drawing mutation)
 * and move/resize for free. This controller adds what Univer does not know
 * about: reading the source range, refreshing charts when cells change, moving
 * source ranges when rows and columns are inserted or deleted, and the
 * commands behind the menus and the editor.
 */
import type { FUniver, ICellData, ICommandInfo, IDisposable, IMutationInfo, Injector, Univer, Workbook, Worksheet } from '@univerjs/presets'
import { SheetInterceptorService } from '@univerjs/preset-sheets-core'
import { CommandType, ICommandService, IUndoRedoService, IUniverInstanceService } from '@univerjs/presets'
import { FormulaDataModel } from '@univerjs/engine-formula'
import { themeVariant } from '../app/theme'
import { nameUndoEntry } from '../history/undo/recorder'
import { applyStyle, type ChartStyleValues } from './styles/model'
import { defaultStyleRef } from './styles/store'
import type { ISheetFloatDom } from '@univerjs/preset-sheets-drawing'
import {
  DrawingApplyType, IDrawingManagerService, InsertSheetDrawingCommand, ISheetDrawingService, RemoveSheetDrawingCommand,
  SetDrawingApplyMutation, SetSheetDrawingCommand,
} from '@univerjs/preset-sheets-drawing'
import { buildTable, type CellValue, type ChartTable, combineAreas, emptyTable, type RangeInput } from './data'
import { formatValue } from './format'
import {
  CHART_COMPONENT_KEY, type CellRange, type ChartSpec, type ChartType, changeType, createSpec, migrateSpec, tableOptionsOf,
} from './model'
import { type ChartTheme, resolveTitle, setChartTheme, setChartVariant, styleOfSpec } from './options/common'
import { type ChartThemeSetting, resolveTheme } from './theme'
import { guessTotals } from './options/waterfall'
import { guessStockSubtype, stockAltText } from './options/stock'
import { loadMap, mapState, type MapState, registerMapData } from './maps/load'
import { guessMap, type MapId } from './maps/regions'
import {
  insertColumns, insertRows, moveColumns, moveRows, parseSourceRef, rangesIntersect, removeColumns, removeRows, sameRange,
} from './ranges'
import { recommendChart } from './recommend'
import { chartRowFilter, chartRowFilterKey, onChartRowFilters } from './row-filters'

/** What a rendered chart needs besides its spec. */
export interface ChartData {
  table: ChartTable
  /** Set when the source cannot be read, e.g. its sheet was deleted. */
  error: string | null
  /** Numbers of the other ranges the spec refers to (custom error bars), by reference text. */
  refs?: Record<string, Array<number | null>>
  /** Text of the linked title cell. */
  linkedTitle?: string
}

export interface ChartRef {
  id: string
  unitId: string
  /** Sheet the chart floats on. */
  sheetId: string
  spec: ChartSpec
}

export interface PickedPoint {
  chartId: string
  /** Series name as drawn (overrides applied). */
  seriesName: string
  /** Index of the mark within its drawn series. */
  dataIndex: number
}

export interface EditorState {
  open: boolean
  chartId: string | null
}

/** The part of an ECharts instance the controller uses (kept loose so this file needs no chart library). */
export interface ChartInstance {
  getDataURL(options: { type: 'png'; pixelRatio: number; backgroundColor: string }): string
  getOption(): unknown
}

interface CachedData extends ChartData {
  signature: string
}

interface RangeMemory {
  chartId: string
  sheetId: string
  axis: 'row' | 'column'
  at: number
  count: number
  before: CellRange
  after: CellRange
}

const EDITOR_SIDEBAR_ID = 'sheet-chart-editor'
export const EDITOR_COMPONENT_KEY = 'sheet-chart-editor'
const DRAWING_TYPE_DOM = 8
const DEFAULT_SIZE = { width: 480, height: 300 }

const emptyData: ChartData = { table: emptyTable(), error: null }

/** Mutations that change what a chart on that sheet should show, besides plain cell edits. */
const STRUCTURE_MUTATIONS = new Set([
  'sheet.mutation.insert-row',
  'sheet.mutation.insert-col',
  'sheet.mutation.remove-rows',
  'sheet.mutation.remove-col',
  'sheet.mutation.move-rows',
  'sheet.mutation.move-columns',
])

function isChartDrawing(drawing: unknown): drawing is ISheetFloatDom {
  return !!drawing && (drawing as ISheetFloatDom).componentKey === CHART_COMPONENT_KEY
}

/** A spec is plain JSON, which is what a drawing's `data` must be; the types just cannot see that. */
function payload(spec: ChartSpec): ISheetFloatDom['data'] {
  return { spec } as unknown as ISheetFloatDom['data']
}

function specOf(drawing: ISheetFloatDom): ChartSpec | null {
  const data = drawing.data as { spec?: unknown } | undefined
  const spec = migrateSpec(data?.spec)
  // The drawing id is the chart id; a copied or hand-edited file must not break that link.
  return spec && { ...spec, id: drawing.drawingId }
}

/** Values the formula engine keeps for the cells of dynamic arrays, by row then column. */
type SpillRows = Record<number, Record<number, ICellData | null | undefined> | undefined>

function newId(): string {
  return `chart-${Date.now().toString(36)}${Math.random().toString(36).slice(2, 8)}`
}

export class ChartController {
  private readonly disposables: IDisposable[] = []
  private readonly commandService: ICommandService
  private readonly instanceService: IUniverInstanceService
  private readonly drawingService: ISheetDrawingService
  private readonly drawingManager: IDrawingManagerService

  /** Table cache per chart, dropped when its source cells change. */
  private readonly cache = new Map<string, CachedData>()
  private readonly dataListeners = new Map<string, Set<() => void>>()
  private readonly stateListeners = new Set<() => void>()
  private readonly instances = new Map<string, ChartInstance>()
  /** Charts per workbook, rebuilt lazily after any drawing change. */
  private readonly index = new Map<string, ChartRef[]>()
  private readonly dirty = new Set<string>()
  private frame = 0
  private version = 0
  private selectedId: string | null = null
  private editor: EditorState = { open: false, chartId: null }
  private sidebar: IDisposable | null = null
  /** Recent range shrinkages, so undoing a row or column delete restores the exact source range. */
  private memory: RangeMemory[] = []
  /** Outline drawn around the selected chart's source range, and what it was drawn for. */
  private highlight: { key: string; handle: IDisposable } | null = null
  /**
   * The engine's record of dynamic arrays. A cell inside a spill holds nothing itself (its value
   * lives with the array formula), so a chart over FILTER, SORT, SEQUENCE or any spilling
   * formula reads its numbers here; without it such a chart drew nothing.
   */
  private readonly formulaData: FormulaDataModel | null
  /** Charts whose last read took a value from a spill: redrawn when a calculation ends. */
  private readonly spillReaders = new Set<string>()

  constructor(private readonly univer: Univer, private readonly api: FUniver) {
    const injector = univer.__getInjector()
    this.commandService = injector.get(ICommandService)
    this.instanceService = injector.get(IUniverInstanceService)
    this.drawingService = injector.get(ISheetDrawingService)
    this.drawingManager = injector.get(IDrawingManagerService)
    this.formulaData = injector.has(FormulaDataModel) ? injector.get(FormulaDataModel) : null
    // Spilled results change without any cell being written: look again when a calculation ends.
    const formula = (api as unknown as { getFormula?: () => { calculationEnd?: (callback: () => void) => IDisposable } | undefined }).getFormula?.()
    const calculated = formula?.calculationEnd?.(() => this.afterCalculation())
    if (calculated) this.disposables.push(calculated)

    this.disposables.push(
      api.addEvent(api.Event.CommandExecuted, (command) => this.onCommand(command as ICommandInfo & { options?: { onlyLocal?: boolean } })),
      api.addEvent(api.Event.WorkbookDisposed, ({ unitId }) => this.dropWorkbook(unitId)),
      // A connected slicer changed the rows a chart leaves out (src/dashboard).
      { dispose: onChartRowFilters((ids) => this.invalidate(ids)) },
      api.addEvent(api.Event.ActiveSheetChanged, () => this.bump()),
      api.addEvent(api.Event.SheetZoomChanged, () => this.bump()),
    )
    const focus = this.drawingManager.focus$.subscribe((focused) => {
      const chart = focused.length === 1 ? this.find(focused[0].drawingId) : null
      this.setSelected(chart ? chart.id : null)
    })
    this.disposables.push({ dispose: () => focus.unsubscribe() })
    window.addEventListener('keydown', this.onKeyDown, true)
    this.disposables.push({ dispose: () => window.removeEventListener('keydown', this.onKeyDown, true) })
    // Cut and paste of a chart's data moves its source with it, in the same undo step.
    if (injector.has(SheetInterceptorService)) {
      this.disposables.push(injector.get(SheetInterceptorService).interceptCommand({ getMutations: (command) => this.followCutPaste(command) }))
    }
  }

  // ---------------------------------------------------------------- theme

  private theme: ChartThemeSetting = 'light'
  private media: MediaQueryList | null = null
  private readonly onMedia = () => this.applyTheme()

  /**
   * Light (the default, matching the grid), dark, or `system` to follow the
   * operating system's `prefers-color-scheme`. Applies to every chart and the editor.
   */
  setTheme(theme: ChartThemeSetting): void {
    this.theme = theme
    this.media?.removeEventListener('change', this.onMedia)
    this.media = theme === 'system' && typeof window.matchMedia === 'function' ? window.matchMedia('(prefers-color-scheme: dark)') : null
    this.media?.addEventListener('change', this.onMedia)
    this.applyTheme()
  }

  getTheme = (): ChartThemeSetting => this.theme

  /** The mode charts are drawn in now: `system` resolved against the OS setting. */
  getAppliedTheme = (): ChartTheme => resolveTheme(this.theme, this.media?.matches ?? false)

  /** Theme key charts redraw on: the mode plus the app's variant (Terminal charts follow it). */
  getAppearanceKey = (): string => `${this.getAppliedTheme()}|${this.variant ?? ''}`

  private variant: ReturnType<typeof themeVariant> = null

  private applyTheme(): void {
    setChartTheme(this.getAppliedTheme())
    this.variant = themeVariant()
    setChartVariant(this.variant)
    for (const refs of this.index.values()) this.invalidate(refs.map((chart) => chart.id))
    this.bump()
  }

  /** The chart-source half of a cut-paste (`sheet.command.move-range`) as drawing mutations with their undo. */
  private followCutPaste(command: ICommandInfo): { redos: IMutationInfo[]; undos: IMutationInfo[] } {
    const none = { redos: [], undos: [] }
    if (command.id !== 'sheet.command.move-range') return none
    const params = command.params as { fromRange?: CellRange; toRange?: CellRange; fromUnitId?: string; fromSubUnitId?: string; toSubUnitId?: string } | undefined
    const workbook = this.api.getActiveWorkbook()
    if (!params?.fromRange || !params.toRange || !workbook) return none
    const unitId = params.fromUnitId ?? workbook.getId()
    const fromSheet = params.fromSubUnitId ?? workbook.getActiveSheet().getSheetId()
    const toSheet = params.toSubUnitId ?? fromSheet
    const { fromRange, toRange } = params
    const inside = (r: CellRange) => r.startRow >= fromRange.startRow && r.endRow <= fromRange.endRow && r.startColumn >= fromRange.startColumn && r.endColumn <= fromRange.endColumn
    const dr = toRange.startRow - fromRange.startRow
    const dc = toRange.startColumn - fromRange.startColumn
    const moved = (r: CellRange): CellRange => ({ startRow: r.startRow + dr, endRow: r.endRow + dr, startColumn: r.startColumn + dc, endColumn: r.endColumn + dc })
    const bySheet = new Map<string, ISheetFloatDom[]>()
    for (const chart of this.charts(unitId)) {
      const { source } = chart.spec
      if (source.sheetId !== fromSheet || !inside(source.range)) continue
      const drawing = this.drawing(chart)
      if (!drawing) continue
      const extras = chart.spec.extraRanges ?? []
      const spec: ChartSpec = {
        ...chart.spec,
        source: { sheetId: toSheet, range: moved(source.range) },
        // Further areas move only when the whole selection moved with the first one.
        extraRanges: extras.every(inside) ? extras.map(moved) : extras,
      }
      const list = bySheet.get(chart.sheetId) ?? []
      list.push({ ...drawing, data: payload(spec) })
      bySheet.set(chart.sheetId, list)
    }
    const redos: IMutationInfo[] = []
    const undos: IMutationInfo[] = []
    for (const drawings of bySheet.values()) {
      const { redo, undo, objects, unitId: unit, subUnitId } = this.drawingService.getBatchUpdateOp(drawings)
      if (!redo || !undo) continue
      redos.push({ id: SetDrawingApplyMutation.id, params: { unitId: unit, subUnitId, op: redo, objects, type: DrawingApplyType.UPDATE } })
      undos.push({ id: SetDrawingApplyMutation.id, params: { unitId: unit, subUnitId, op: undo, objects, type: DrawingApplyType.UPDATE } })
    }
    return { redos, undos }
  }

  dispose(): void {
    this.media?.removeEventListener('change', this.onMedia)
    if (this.frame) cancelAnimationFrame(this.frame)
    this.frame = 0
    this.closeEditor()
    this.highlight?.handle.dispose()
    this.highlight = null
    this.disposables.forEach((d) => d.dispose())
    this.disposables.length = 0
    this.cache.clear()
    this.index.clear()
    this.dataListeners.clear()
    this.stateListeners.clear()
    this.instances.clear()
    this.memory = []
  }

  // ---------------------------------------------------------------- lookups

  private workbook(unitId?: string): Workbook | null {
    const fWorkbook = unitId ? this.api.getWorkbook(unitId) : this.api.getActiveWorkbook()
    return fWorkbook ? fWorkbook.getWorkbook() : null
  }

  /** Every chart in a workbook, including those on sheets that are not showing. */
  charts(unitId: string): ChartRef[] {
    const cached = this.index.get(unitId)
    if (cached) return cached
    const workbook = this.workbook(unitId)
    const refs: ChartRef[] = []
    for (const sheet of workbook?.getSheets() ?? []) {
      const sheetId = sheet.getSheetId()
      const drawings = this.drawingService.getDrawingData(unitId, sheetId) ?? {}
      for (const drawing of Object.values(drawings)) {
        if (!isChartDrawing(drawing)) continue
        const spec = specOf(drawing)
        if (spec) refs.push({ id: drawing.drawingId, unitId, sheetId, spec })
      }
    }
    this.index.set(unitId, refs)
    return refs
  }

  find(chartId: string | null, unitId?: string): ChartRef | null {
    if (!chartId) return null
    const id = unitId ?? this.workbook()?.getUnitId()
    return id ? this.charts(id).find((chart) => chart.id === chartId) ?? null : null
  }

  private drawing(chart: ChartRef): ISheetFloatDom | null {
    const drawing = this.drawingService.getDrawingByParam({ unitId: chart.unitId, subUnitId: chart.sheetId, drawingId: chart.id })
    return isChartDrawing(drawing) ? drawing : null
  }

  /** Zoom of the sheet a chart floats on (1 is 100%). */
  zoomOf(unitId: string, chartId: string): number {
    const chart = this.find(chartId, unitId)
    const sheet = chart && this.api.getWorkbook(unitId)?.getSheetBySheetId(chart.sheetId)
    return sheet?.getZoom() || 1
  }

  /** How a chart lies over the freeze lines now; `measure` is render/freeze-split.ts (this file stays free of the renderer). */
  freezeSplit<T>(unitId: string, chartId: string, measure: (injector: Injector, unitId: string, box: { left: number; top: number; width: number; height: number }) => T | null): T | null {
    const chart = this.find(chartId, unitId)
    const box = chart && this.drawing(chart)?.transform
    if (!box) return null
    return measure(this.univer.__getInjector(), unitId, { left: box.left ?? 0, top: box.top ?? 0, width: box.width ?? 0, height: box.height ?? 0 })
  }

  sheetName(unitId: string, sheetId: string): string | null {
    return this.workbook(unitId)?.getSheetBySheetId(sheetId)?.getName() ?? null
  }

  sheetIdByName(unitId: string, name: string): string | null {
    const sheets = this.workbook(unitId)?.getSheets() ?? []
    return sheets.find((sheet) => sheet.getName().toLowerCase() === name.toLowerCase())?.getSheetId() ?? null
  }

  /** The current selection of the active sheet, as a chart source. */
  activeSelection(): { sheetId: string; range: CellRange } | null {
    const fWorkbook = this.api.getActiveWorkbook()
    const active = fWorkbook?.getActiveRange()
    if (!fWorkbook || !active) return null
    const { startRow, endRow, startColumn, endColumn } = active.getRange()
    return { sheetId: active.getSheetId(), range: { startRow, endRow, startColumn, endColumn } }
  }

  // ------------------------------------------------------------------ data

  /** The values of a sheet's dynamic arrays, by row then column (the engine keeps them, not the cells). */
  private spills(sheet: Worksheet): SpillRows | undefined {
    return (this.formulaData?.getArrayFormulaCellData() as Record<string, Record<string, SpillRows | undefined> | undefined> | undefined)?.[sheet.getUnitId()]?.[sheet.getSheetId()]
  }

  /** After a calculation: charts that read from a spill, or whose source now lies under one, read again. */
  private afterCalculation(): void {
    const ranges = this.formulaData?.getArrayFormulaRange() as Record<string, Record<string, Record<number, Record<number, CellRange | undefined> | undefined> | undefined> | undefined> | undefined
    const stale: string[] = []
    for (const [unitId, charts] of this.index) {
      for (const chart of charts) {
        if (this.spillReaders.has(chart.id)) {
          stale.push(chart.id)
          continue
        }
        const spilled = Object.values(ranges?.[unitId]?.[chart.spec.source.sheetId] ?? {}).flatMap((row) => Object.values(row ?? {}))
        const areas = [chart.spec.source.range, ...(chart.spec.extraRanges ?? [])]
        if (spilled.some((spill) => !!spill && areas.some((area) => rangesIntersect(area, spill)))) stale.push(chart.id)
      }
    }
    if (stale.length) this.invalidate(stale)
  }

  /** One source area as raw values. Hidden rows and columns are marked, as Excel leaves them out. */
  private readArea(sheet: Worksheet, styles: ReturnType<Workbook['getStyles']>, area: CellRange, options: { includeHidden?: boolean; excluded?: ReadonlySet<number> } = {}): (RangeInput & { spilled: boolean }) | null {
    const range = clampRange(area, sheet)
    if (!range) return null
    const spills = this.spills(sheet)
    let spilled = false
    const rows = range.endRow - range.startRow + 1
    const columns = range.endColumn - range.startColumn + 1
    const values: CellValue[][] = new Array(rows)
    const hiddenRows = new Set<number>()
    const hiddenColumns = new Set<number>()
    for (let c = 0; c < columns; c++) if (!options.includeHidden && !sheet.getColVisible(range.startColumn + c)) hiddenColumns.add(c)
    for (let r = 0; r < rows; r++) {
      const row = range.startRow + r
      // Covers rows hidden by hand and rows hidden by a filter; rows a connected slicer leaves out always go.
      if ((!options.includeHidden && !sheet.getRowVisible(row)) || options.excluded?.has(row)) hiddenRows.add(r)
      const line: CellValue[] = new Array(columns)
      for (let c = 0; c < columns; c++) {
        let cell = sheet.getCellRaw(row, range.startColumn + c)
        if (spills && (cell?.v === undefined || cell.v === null || cell.v === '')) {
          const inSpill = spills[row]?.[range.startColumn + c]
          if (inSpill && inSpill.v !== undefined && inSpill.v !== null) {
            cell = inSpill
            spilled = true
          }
        }
        // Type 3 is a boolean stored as 0/1; it is not a number to plot.
        line[c] = !cell ? null : cell.t === 3 ? Boolean(cell.v) : (cell.v as CellValue) ?? null
      }
      values[r] = line
    }
    return {
      values,
      hiddenRows,
      hiddenColumns,
      formatAt: (r, c) => styles.getStyleByCell(sheet.getCellRaw(range.startRow + r, range.startColumn + c))?.n?.pattern ?? null,
      spilled,
      at: { row: range.startRow, column: range.startColumn },
    }
  }

  /** Cells a spec refers to besides its data: the linked title and custom error bar amounts. */
  private references(spec: ChartSpec): string[] {
    const refs = new Set<string>()
    if (spec.titleRef) refs.add(spec.titleRef)
    for (const override of Object.values(spec.series)) {
      for (const bars of [override.errorBars?.x, override.errorBars?.y]) {
        if (bars?.type === 'custom') {
          if (bars.plus) refs.add(bars.plus)
          if (bars.minus) refs.add(bars.minus)
        }
      }
    }
    return [...refs]
  }

  /** A `Sheet!A1:B9` reference (the chart's source sheet when it names none) as a sheet id and range. */
  resolveRef(unitId: string, spec: ChartSpec, ref: string): { sheetId: string; range: CellRange } | null {
    const parsed = parseSourceRef(ref)
    if (!parsed) return null
    const sheetId = parsed.sheet ? this.sheetIdByName(unitId, parsed.sheet) : spec.source.sheetId
    return sheetId ? { sheetId, range: parsed.range } : null
  }

  private readRefs(unitId: string, spec: ChartSpec): { refs: Record<string, Array<number | null>>; title: string | undefined } {
    const workbook = this.workbook(unitId)
    const refs: Record<string, Array<number | null>> = {}
    let title: string | undefined
    for (const ref of this.references(spec)) {
      const target = this.resolveRef(unitId, spec, ref)
      const sheet = target && workbook?.getSheetBySheetId(target.sheetId)
      if (!target || !sheet) {
        if (ref === spec.titleRef) title = '#REF!'
        continue
      }
      const { startRow, endRow, startColumn, endColumn } = target.range
      const numbers: Array<number | null> = []
      for (let r = startRow; r <= Math.min(endRow, startRow + 10_000); r++) {
        for (let c = startColumn; c <= endColumn; c++) {
          const v = sheet.getCellRaw(r, c)?.v
          numbers.push(typeof v === 'number' && Number.isFinite(v) ? v : null)
        }
      }
      refs[ref] = numbers
      if (ref === spec.titleRef) {
        const cell = sheet.getCellRaw(startRow, startColumn)
        const style = workbook?.getStyles().getStyleByCell(cell)
        const v = cell?.v
        title = v === null || v === undefined ? '' : typeof v === 'number' ? formatValue(v, style?.n?.pattern ?? null) : String(v)
      }
    }
    return { refs, title }
  }

  /** Reads the source range (and any further areas) into a tidy table. Hidden rows and columns are left out, as in Excel. */
  private read(unitId: string, spec: ChartSpec): ChartData {
    const workbook = this.workbook(unitId)
    const sheet = workbook?.getSheetBySheetId(spec.source.sheetId)
    if (!workbook || !sheet) return { table: emptyTable(), error: 'The sheet this chart reads from was deleted.' }
    const styles = workbook.getStyles()
    const read = { includeHidden: spec.includeHidden === true, excluded: chartRowFilter(spec.id) }
    const main = this.readArea(sheet, styles, spec.source.range, read)
    if (!main) return { table: emptyTable(), error: 'The source range is outside the sheet.' }
    const extra = (spec.extraRanges ?? []).map((area) => this.readArea(sheet, styles, area, read)).filter((a): a is RangeInput & { spilled: boolean } => a !== null)
    if (main.spilled || extra.some((area) => area.spilled)) this.spillReaders.add(spec.id)
    else this.spillReaders.delete(spec.id)
    const { input } = combineAreas([main, ...extra])
    const table = buildTable(input, tableOptionsOf(spec))
    const { refs, title } = this.readRefs(unitId, spec)
    return { table, error: null, refs, linkedTitle: title }
  }

  /**
   * The table for a chart. The result is cached and the same object is returned
   * until the source cells or the parts of the spec that shape the table change,
   * so it is safe to use as a React external-store snapshot.
   */
  getData(unitId: string, spec: ChartSpec | null): ChartData {
    if (!spec) return emptyData
    const signature = JSON.stringify([unitId, spec.source, spec.extraRanges, tableOptionsOf(spec), this.references(spec), spec.includeHidden === true, chartRowFilterKey(spec.id)])
    const cached = this.cache.get(spec.id)
    if (cached && cached.signature === signature) return cached
    const fresh: CachedData = { ...this.read(unitId, spec), signature }
    this.cache.set(spec.id, fresh)
    return fresh
  }

  /**
   * Drops the cached table of a chart that is not on any sheet (a notebook's chart
   * of a range), so the next getData reads the cells again. Sheet charts are
   * invalidated by the controller itself.
   */
  forget(chartId: string): void {
    this.cache.delete(chartId)
  }

  subscribeData(chartId: string, listener: () => void): () => void {
    let listeners = this.dataListeners.get(chartId)
    if (!listeners) this.dataListeners.set(chartId, listeners = new Set())
    listeners.add(listener)
    return () => {
      listeners.delete(listener)
      if (!listeners.size) this.dataListeners.delete(chartId)
    }
  }

  /** Selection, editor and chart-list changes. */
  subscribeState = (listener: () => void): (() => void) => {
    this.stateListeners.add(listener)
    return () => this.stateListeners.delete(listener)
  }

  getVersion = (): number => this.version

  private bump(): void {
    this.version += 1
    this.syncHighlight()
    this.stateListeners.forEach((listener) => listener())
  }

  /**
   * Outlines the source range of the selected chart on the grid, like Excel does,
   * when that range is on the sheet in view. Redrawn only when the chart, its
   * range or the sheet in view changes.
   */
  private syncHighlight(): void {
    const fWorkbook = this.api.getActiveWorkbook()
    const fSheet = fWorkbook?.getActiveSheet()
    const chart = this.selectedId ? this.find(this.selectedId) : null
    const shown = chart && fSheet && chart.spec.source.sheetId === fSheet.getSheetId() ? chart : null
    const key = shown ? JSON.stringify([shown.unitId, shown.spec.source]) : ''
    if (key === (this.highlight?.key ?? '')) return
    this.highlight?.handle.dispose()
    this.highlight = null
    if (!shown || !fSheet) return
    const { startRow, endRow, startColumn, endColumn } = shown.spec.source.range
    const rows = Math.min(endRow, fSheet.getSheet().getRowCount() - 1) - startRow + 1
    const columns = Math.min(endColumn, fSheet.getSheet().getColumnCount() - 1) - startColumn + 1
    if (rows < 1 || columns < 1) return
    try {
      const handle = fSheet.getRange(startRow, startColumn, rows, columns).highlight({
        stroke: '#2c53f1',
        fill: 'rgba(44, 83, 241, 0.06)',
        strokeWidth: 1.5,
        widgets: {},
      })
      this.highlight = { key, handle }
    } catch {
      // The outline is a nicety; a sheet that is not rendered yet simply goes without it.
    }
  }

  /** Marks charts stale. Many mutations in one tick (a recalculation) cost one refresh per chart. */
  private invalidate(chartIds: Iterable<string>): void {
    for (const id of chartIds) this.dirty.add(id)
    if (!this.dirty.size || this.frame) return
    this.frame = requestAnimationFrame(() => {
      this.frame = 0
      const ids = [...this.dirty]
      this.dirty.clear()
      for (const id of ids) {
        this.cache.delete(id)
        this.dataListeners.get(id)?.forEach((listener) => listener())
      }
      // The editor shows detected headers and series names, which depend on the data too.
      if (this.editor.open && this.editor.chartId && ids.includes(this.editor.chartId)) this.bump()
    })
  }

  // ------------------------------------------------------------ mutations

  private onCommand(command: ICommandInfo): void {
    // Going to a cell (Name Box, Go To, Find) lets go of the chart, as in Excel: it stayed selected, and
    // Delete then removed the chart rather than the cell's contents.
    if (command.id === 'sheet.operation.set-selections' && this.selectedId) {
      this.drawingManager.focusDrawing(null)
      this.setSelected(null)
    }
    if (command.type !== CommandType.MUTATION) return
    const params = command.params as { unitId?: string; subUnitId?: string } | undefined
    const unitId = params?.unitId
    if (!unitId) return

    if (command.id === SetDrawingApplyMutation.id) {
      this.index.delete(unitId)
      const selected = this.selectedId
      // A chart deleted (or brought back by undo) changes what the editor and toolbar point at.
      if (selected && !this.find(selected, unitId)) this.setSelected(null)
      if (this.editor.open && this.editor.chartId && !this.find(this.editor.chartId, unitId)) this.closeEditor()
      this.bump()
      return
    }
    if (!command.id.startsWith('sheet.mutation.')) return

    if (command.id === 'sheet.mutation.remove-sheet' || command.id === 'sheet.mutation.insert-sheet') {
      this.index.delete(unitId)
      this.invalidate(this.charts(unitId).map((chart) => chart.id))
      this.bump()
      return
    }
    if (command.id === 'sheet.mutation.set-worksheet-name') {
      this.bump()
      return
    }

    const charts = this.charts(unitId)
    if (!charts.length) return

    if (command.id === 'sheet.mutation.move-range') {
      const move = command.params as { from?: { subUnitId: string }; to?: { subUnitId: string } }
      const sheets = new Set([move.from?.subUnitId, move.to?.subUnitId])
      this.invalidate(charts.filter((chart) => sheets.has(chart.spec.source.sheetId)).map((chart) => chart.id))
      return
    }

    const sheetId = params.subUnitId
    if (!sheetId) return
    const sourced = charts.filter((chart) => chart.spec.source.sheetId === sheetId)
    if (!sourced.length && command.id !== 'sheet.mutation.set-range-values') return

    if (command.id === 'sheet.mutation.set-range-values') {
      const bounds = matrixBounds((command.params as { cellValue?: Record<string, Record<string, unknown>> }).cellValue)
      // Only charts whose source (or linked title, or error bar ranges) touches the edited cells are redrawn.
      if (bounds) {
        this.invalidate(charts.filter((chart) => this.touches(unitId, chart.spec, sheetId, bounds)).map((chart) => chart.id))
      }
      return
    }
    if (STRUCTURE_MUTATIONS.has(command.id)) this.followStructure(command, unitId, sheetId, sourced)
    // Hiding, filtering, sorting and the like: anything else on the sheet may change what is visible.
    this.invalidate(sourced.map((chart) => chart.id))
  }

  private touches(unitId: string, spec: ChartSpec, sheetId: string, bounds: CellRange): boolean {
    if (spec.source.sheetId === sheetId) {
      if (rangesIntersect(spec.source.range, bounds)) return true
      if ((spec.extraRanges ?? []).some((area) => rangesIntersect(area, bounds))) return true
    }
    return this.references(spec).some((ref) => {
      const target = this.resolveRef(unitId, spec, ref)
      return !!target && target.sheetId === sheetId && rangesIntersect(target.range, bounds)
    })
  }

  /**
   * Keeps source ranges pointing at the same cells when rows or columns are
   * inserted, removed or moved. The update is applied as a plain mutation, not
   * a command, so it adds nothing to the undo stack: undoing the row insert
   * fires the inverse mutation and this runs again in the other direction.
   */
  private followStructure(command: ICommandInfo, unitId: string, sheetId: string, charts: ChartRef[]): void {
    const params = command.params as { range?: CellRange; sourceRange?: CellRange; targetRange?: CellRange }
    const updates: Array<{ chart: ChartRef; range: CellRange; extra: CellRange[] }> = []
    // Further areas of a multi-area source follow the same way (without the undo memory: a deleted area is dropped).
    const shift = (area: CellRange): CellRange | null => {
      const { range, sourceRange, targetRange } = params
      if (command.id === 'sheet.mutation.insert-row' && range) return insertRows(area, range.startRow, range.endRow - range.startRow + 1)
      if (command.id === 'sheet.mutation.insert-col' && range) return insertColumns(area, range.startColumn, range.endColumn - range.startColumn + 1)
      if (command.id === 'sheet.mutation.remove-rows' && range) return removeRows(area, range.startRow, range.endRow - range.startRow + 1)
      if (command.id === 'sheet.mutation.remove-col' && range) return removeColumns(area, range.startColumn, range.endColumn - range.startColumn + 1)
      if (command.id === 'sheet.mutation.move-rows' && sourceRange && targetRange) return moveRows(area, sourceRange.startRow, sourceRange.endRow - sourceRange.startRow + 1, targetRange.startRow)
      if (command.id === 'sheet.mutation.move-columns' && sourceRange && targetRange) return moveColumns(area, sourceRange.startColumn, sourceRange.endColumn - sourceRange.startColumn + 1, targetRange.startColumn)
      return area
    }
    for (const chart of charts) {
      const current = chart.spec.source.range
      let next: CellRange | null = current
      const { range, sourceRange, targetRange } = params
      if (command.id === 'sheet.mutation.insert-row' && range) {
        const count = range.endRow - range.startRow + 1
        next = this.recall(chart.id, sheetId, 'row', range.startRow, count, current) ?? insertRows(current, range.startRow, count)
      } else if (command.id === 'sheet.mutation.insert-col' && range) {
        const count = range.endColumn - range.startColumn + 1
        next = this.recall(chart.id, sheetId, 'column', range.startColumn, count, current) ?? insertColumns(current, range.startColumn, count)
      } else if (command.id === 'sheet.mutation.remove-rows' && range) {
        const count = range.endRow - range.startRow + 1
        // With every source row gone the chart keeps a one-row range at the spot, so undo can find it again.
        next = removeRows(current, range.startRow, count) ?? { ...current, startRow: range.startRow, endRow: range.startRow }
        this.remember({ chartId: chart.id, sheetId, axis: 'row', at: range.startRow, count, before: current, after: next })
      } else if (command.id === 'sheet.mutation.remove-col' && range) {
        const count = range.endColumn - range.startColumn + 1
        next = removeColumns(current, range.startColumn, count) ?? { ...current, startColumn: range.startColumn, endColumn: range.startColumn }
        this.remember({ chartId: chart.id, sheetId, axis: 'column', at: range.startColumn, count, before: current, after: next })
      } else if (command.id === 'sheet.mutation.move-rows' && sourceRange && targetRange) {
        next = moveRows(current, sourceRange.startRow, sourceRange.endRow - sourceRange.startRow + 1, targetRange.startRow)
      } else if (command.id === 'sheet.mutation.move-columns' && sourceRange && targetRange) {
        next = moveColumns(current, sourceRange.startColumn, sourceRange.endColumn - sourceRange.startColumn + 1, targetRange.startColumn)
      }
      const extras = chart.spec.extraRanges ?? []
      const extra = extras.map(shift).filter((area): area is CellRange => area !== null)
      const extraChanged = extra.length !== extras.length || extra.some((area, i) => !sameRange(area, extras[i]))
      if ((next && !sameRange(next, current)) || extraChanged) updates.push({ chart, range: next ?? current, extra })
    }
    for (const { chart, range, extra } of updates) {
      this.applySilently(chart, { ...chart.spec, source: { ...chart.spec.source, range }, extraRanges: extra })
    }
  }

  private remember(entry: RangeMemory): void {
    if (sameRange(entry.before, entry.after)) return
    this.memory.push(entry)
    if (this.memory.length > 200) this.memory.shift()
  }

  /** If this insert exactly reverses a remembered removal, returns the range from before the removal. */
  private recall(chartId: string, sheetId: string, axis: 'row' | 'column', at: number, count: number, current: CellRange): CellRange | null {
    for (let i = this.memory.length - 1; i >= 0; i--) {
      const entry = this.memory[i]
      if (entry.chartId !== chartId || entry.sheetId !== sheetId || entry.axis !== axis) continue
      if (entry.at !== at || entry.count !== count || !sameRange(entry.after, current)) return null
      this.memory.splice(i, 1)
      return entry.before
    }
    return null
  }

  /** Writes a spec without an undo step (used for changes that follow another command). */
  private applySilently(chart: ChartRef, spec: ChartSpec): void {
    const drawing = this.drawing(chart)
    if (!drawing) return
    const next: ISheetFloatDom = { ...drawing, data: payload(spec) }
    const { redo, objects, unitId, subUnitId } = this.drawingService.getBatchUpdateOp([next])
    if (!redo) return
    this.commandService.syncExecuteCommand(SetDrawingApplyMutation.id, { unitId, subUnitId, op: redo, objects, type: DrawingApplyType.UPDATE })
  }

  private dropWorkbook(unitId: string): void {
    for (const chart of this.index.get(unitId) ?? []) {
      this.cache.delete(chart.id)
      this.instances.delete(chart.id)
    }
    this.index.delete(unitId)
    this.memory = []
    this.selectedId = null
    // The outline belonged to the grid that is going away; there is nothing left to remove it from.
    this.highlight = null
    this.closeEditor()
    this.bump()
  }

  // -------------------------------------------------------------- commands

  /**
   * Inserts a chart for the current selection. Without a type, one is picked
   * from the shape of the data. A single selected cell grows to the block of
   * data around it, as in Excel.
   */
  insertChart(choice?: { type: ChartType; subtype?: string }): string | null {
    const fWorkbook = this.api.getActiveWorkbook()
    const fSheet = fWorkbook?.getActiveSheet()
    const active = fWorkbook?.getActiveRange()
    if (!fWorkbook || !fSheet || !active) return null

    let { startRow, endRow, startColumn, endColumn } = active.getRange()
    // Ctrl-selected areas: the first is the source, the others are added to it as in Excel.
    const areas = (fSheet.getSelection()?.getActiveRangeList() ?? []).map((r) => {
      const { startRow: a, endRow: b, startColumn: c, endColumn: d } = r.getRange()
      return { startRow: a, endRow: b, startColumn: c, endColumn: d }
    })
    const extraRanges = areas.length > 1 ? areas.slice(1) : []
    if (extraRanges.length) ({ startRow, endRow, startColumn, endColumn } = areas[0])
    if (!extraRanges.length && startRow === endRow && startColumn === endColumn) {
      const region = active.getDataRegion().getRange()
      ;({ startRow, endRow, startColumn, endColumn } = region)
    }
    const unitId = fWorkbook.getId()
    const sheetId = fSheet.getSheetId()
    const id = newId()
    let spec = createSpec({ id, type: 'column', source: { sheetId, range: { startRow, endRow, startColumn, endColumn } }, extraRanges })
    // New charts start in the default style (Settings or the editor's "Use for new charts").
    const initial = defaultStyleRef()
    spec = applyStyle(spec, initial, initial.followApp)
    const { table } = this.read(unitId, spec)
    const picked = choice ?? recommendChart(table)
    spec = changeType(spec, picked.type, picked.subtype ?? (picked.type === 'stock' ? guessStockSubtype(table) : undefined))
    if (spec.type === 'map' && !choice?.subtype) spec = { ...spec, subtype: guessMap(table.categories) }
    if (spec.type === 'waterfall') {
      spec.options.totals = guessTotals(table.categories)
      spec.options.totalLabels = spec.options.totals.map((i) => table.categories[i])
    }

    const position = this.placement(fSheet.getSheet(), { startRow, endRow, startColumn, endColumn })
    // Stock charts describe their prices in the alt text (src/charts/alt-text.ts moves it onto the drawing).
    const data = spec.type === 'stock' ? { spec, altText: stockAltText(spec, table, resolveTitle(spec, table)) } : payload(spec)
    const result = fSheet.addFloatDomToPosition({
      componentKey: CHART_COMPONENT_KEY,
      initPosition: position,
      data: data as ISheetFloatDom['data'],
      allowTransform: true,
    }, id)
    if (!result) return null
    this.index.delete(unitId)
    this.select(id)
    this.openEditor(id)
    return id
  }

  /** Where a new chart goes: beside the data when that is on screen, otherwise at the top left of the view. */
  private placement(sheet: Worksheet, range: CellRange): { startX: number; endX: number; startY: number; endY: number } {
    const fSheet = this.api.getActiveWorkbook()?.getActiveSheet()
    const skeleton = fSheet?.getSkeleton()
    let x = 120
    let y = 60
    const visible = fSheet?.getVisibleRange()
    if (skeleton && visible) {
      const beside = Math.min(range.endColumn + 2, sheet.getColumnCount() - 1)
      const column = beside > range.endColumn && beside <= visible.endColumn ? beside : Math.min(sheet.getColumnCount() - 1, visible.startColumn + 1)
      const row = range.startRow >= visible.startRow && range.startRow <= visible.endRow - 6 ? range.startRow : Math.min(sheet.getRowCount() - 1, visible.startRow + 1)
      // Accumulated sizes give the far edge of each row and column; a cell starts where the previous one ends.
      x = (column > 0 ? skeleton.columnWidthAccumulation[column - 1] : 0) + skeleton.rowHeaderWidth + 8
      y = (row > 0 ? skeleton.rowHeightAccumulation[row - 1] : 0) + skeleton.columnHeaderHeight + 8
    }
    // Stagger charts that would land exactly on top of an existing one.
    const unitId = this.workbook()?.getUnitId()
    const taken = unitId ? this.charts(unitId).map((chart) => this.drawing(chart)?.transform) : []
    while (taken.some((t) => t && Math.abs((t.left ?? 0) - x) < 4 && Math.abs((t.top ?? 0) - y) < 4)) {
      x += 24
      y += 24
    }
    return { startX: x, endX: x + DEFAULT_SIZE.width, startY: y, endY: y + DEFAULT_SIZE.height }
  }

  /** Changes a chart. One command, one mutation: undoable and marks the document unsaved. */
  updateChart(chartId: string, change: Partial<ChartSpec> | ((spec: ChartSpec) => ChartSpec)): boolean {
    const chart = this.find(chartId)
    const drawing = chart && this.drawing(chart)
    if (!chart || !drawing) return false
    const next = typeof change === 'function' ? change(chart.spec) : { ...chart.spec, ...change }
    if (JSON.stringify(next) === JSON.stringify(chart.spec)) return false
    return this.commandService.syncExecuteCommand(SetSheetDrawingCommand.id, {
      unitId: chart.unitId,
      drawings: [{ ...drawing, data: payload({ ...next, id: chart.id }) }],
    })
  }

  deleteChart(chartId: string): boolean {
    const chart = this.find(chartId)
    if (!chart) return false
    return this.commandService.syncExecuteCommand(RemoveSheetDrawingCommand.id, {
      unitId: chart.unitId,
      drawings: [{ unitId: chart.unitId, subUnitId: chart.sheetId, drawingId: chart.id, drawingType: DRAWING_TYPE_DOM }],
    })
  }

  duplicateChart(chartId: string): string | null {
    const chart = this.find(chartId)
    const drawing = chart && this.drawing(chart)
    if (!chart || !drawing) return null
    const id = newId()
    const { left = 0, top = 0, width = DEFAULT_SIZE.width, height = DEFAULT_SIZE.height } = drawing.transform ?? {}
    const fSheet = this.api.getWorkbook(chart.unitId)?.getSheetBySheetId(chart.sheetId)
    const copy = fSheet?.addFloatDomToPosition({
      componentKey: CHART_COMPONENT_KEY,
      initPosition: { startX: left + 24, endX: left + 24 + width, startY: top + 24, endY: top + 24 + height },
      data: payload({ ...chart.spec, id }),
      allowTransform: true,
    }, id)
    if (!copy) return null
    this.index.delete(chart.unitId)
    this.select(id)
    return id
  }

  downloadPng(chartId: string): boolean {
    const instance = this.instances.get(chartId)
    const chart = this.find(chartId)
    if (!instance) return false
    const link = document.createElement('a')
    link.href = instance.getDataURL({ type: 'png', pixelRatio: 2, backgroundColor: this.backgroundOf(chart) })
    const name = (chart?.spec.title || 'chart').replace(/[\\/:*?"<>|]+/g, ' ').trim() || 'chart'
    link.download = `${name}.png`
    link.click()
    return true
  }

  /** The chart as drawn, as a PNG data URL at 2× (Copy as picture, PowerPoint/Word export); null when it is not on screen. */
  pngDataUrl(chartId: string): string | null {
    const instance = this.instances.get(chartId)
    try {
      return instance ? instance.getDataURL({ type: 'png', pixelRatio: 2, backgroundColor: this.backgroundOf(this.find(chartId)) }) : null
    } catch {
      return null
    }
  }

  /** The colour behind a chart picture: its fill, or its style's background. */
  private backgroundOf(chart: ChartRef | null): string {
    if (!chart) return '#ffffff'
    return chart.spec.chartArea.fill ?? styleOfSpec(chart.spec).values.background
  }

  /**
   * Applies a chart style to several charts as ONE named undo step (the charts may be on
   * different sheets). Only the look changes (src/charts/styles/model.ts applyStyle).
   * Returns how many charts changed.
   */
  applyChartStyle(chartIds: readonly string[], style: { id: string; values: ChartStyleValues }, options: { followApp?: boolean; label?: string } = {}): number {
    const unitId = this.workbook()?.getUnitId()
    if (!unitId) return 0
    const bySheet = new Map<string, ISheetFloatDom[]>()
    let count = 0
    for (const id of chartIds) {
      const chart = this.find(id, unitId)
      const drawing = chart && this.drawing(chart)
      if (!chart || !drawing) continue
      const next = applyStyle(chart.spec, style, options.followApp ?? false)
      if (JSON.stringify(next) === JSON.stringify(chart.spec)) continue
      const data = { ...(drawing.data as object), spec: { ...next, id: chart.id } } as unknown as ISheetFloatDom['data']
      const list = bySheet.get(chart.sheetId) ?? []
      list.push({ ...drawing, data })
      bySheet.set(chart.sheetId, list)
      count++
    }
    if (!count) return 0
    const redos: IMutationInfo[] = []
    const undos: IMutationInfo[] = []
    for (const drawings of bySheet.values()) {
      const { redo, undo, objects, unitId: unit, subUnitId } = this.drawingService.getBatchUpdateOp(drawings)
      if (!redo || !undo) continue
      redos.push({ id: SetDrawingApplyMutation.id, params: { unitId: unit, subUnitId, op: redo, objects, type: DrawingApplyType.UPDATE } })
      undos.push({ id: SetDrawingApplyMutation.id, params: { unitId: unit, subUnitId, op: undo, objects, type: DrawingApplyType.UPDATE } })
    }
    for (const redo of redos) this.commandService.syncExecuteCommand(redo.id, redo.params)
    const item = { unitID: unitId, undoMutations: undos, redoMutations: redos }
    this.univer.__getInjector().get(IUndoRedoService).pushUndoRedo(item)
    nameUndoEntry(item, options.label ?? 'Chart style')
    return count
  }

  /** Charts floating on a sheet (`sheetId`), or in the whole active workbook. */
  chartIdsIn(scope: { sheetId: string } | 'workbook'): string[] {
    const unitId = this.workbook()?.getUnitId()
    if (!unitId) return []
    return this.charts(unitId).filter((chart) => scope === 'workbook' || chart.sheetId === scope.sheetId).map((chart) => chart.id)
  }

  attachInstance(chartId: string, instance: ChartInstance): void {
    this.instances.set(chartId, instance)
  }

  detachInstance(chartId: string, instance: ChartInstance): void {
    if (this.instances.get(chartId) === instance) this.instances.delete(chartId)
  }

  /** Number of live chart renderers; used to check that deleted charts are released. */
  instanceCount(): number {
    return this.instances.size
  }

  /** What a chart is currently drawing, for tests and console probes. `null` when it is not on screen. */
  renderedOption(chartId: string): unknown {
    return this.instances.get(chartId)?.getOption() ?? null
  }

  // ---------------------------------------------------- selection & editor

  getSelectedId = (): string | null => this.selectedId

  /**
   * Outlines of a map chart's map. The first call starts loading them; charts
   * redraw when they arrive. The same object is returned until that happens.
   */
  mapStateOf = (subtype: string): MapState | null => {
    const id: MapId = subtype === 'us' ? 'us' : 'world'
    const known = mapState(id)
    if (known) return known
    void loadMap(id).then(() => {
      for (const refs of this.index.values()) this.invalidate(refs.filter((c) => c.spec.type === 'map').map((c) => c.id))
      this.bump()
    })
    return null
  }

  /** Registers map outlines directly (custom GeoJSON, tests, console). */
  registerMap(id: MapId, geojson: unknown): void {
    registerMapData(id, geojson)
    for (const refs of this.index.values()) this.invalidate(refs.filter((c) => c.spec.type === 'map').map((c) => c.id))
    this.bump()
  }

  private picked: PickedPoint | null = null

  /** The mark last clicked in a chart (the editor's Series tab follows it). */
  getPickedPoint = (): PickedPoint | null => this.picked

  pickPoint(chartId: string, seriesName: string, dataIndex: number): void {
    this.picked = { chartId, seriesName, dataIndex }
    this.bump()
  }

  private setSelected(chartId: string | null): void {
    if (this.selectedId === chartId) return
    this.selectedId = chartId
    // The editor follows the selection while it is open.
    if (chartId && this.editor.open) this.editor = { open: true, chartId }
    this.bump()
  }

  select(chartId: string): void {
    const chart = this.find(chartId)
    if (!chart) return
    this.drawingManager.focusDrawing([{ unitId: chart.unitId, subUnitId: chart.sheetId, drawingId: chart.id }])
    this.setSelected(chartId)
  }

  getEditor = (): EditorState => this.editor

  openEditor(chartId: string): void {
    if (!this.find(chartId)) return
    this.editor = { open: true, chartId }
    if (!this.sidebar) {
      this.sidebar = this.api.openSidebar({
        id: EDITOR_SIDEBAR_ID,
        header: { title: 'Chart' },
        children: { label: EDITOR_COMPONENT_KEY },
        width: 340,
        onClose: () => {
          this.sidebar = null
          this.editor = { open: false, chartId: null }
          this.bump()
        },
      })
    }
    this.bump()
  }

  closeEditor(): void {
    const sidebar = this.sidebar
    this.sidebar = null
    this.editor = { open: false, chartId: null }
    sidebar?.dispose()
  }

  undo(): void {
    void this.api.undo()
  }

  redo(): void {
    void this.api.redo()
  }

  /**
   * Delete and Backspace remove the selected chart, but only when the keys are
   * meant for the grid: never while the user is typing in a cell, a text field
   * or the editor panel.
   */
  private onKeyDown = (event: KeyboardEvent): void => {
    if (event.key !== 'Delete' && event.key !== 'Backspace') return
    if (!this.selectedId || event.metaKey || event.ctrlKey || event.altKey) return
    if (!this.keysBelongToGrid(event.target as HTMLElement | null) || !this.find(this.selectedId)) return
    event.preventDefault()
    // Stop here so the grid does not also clear the cells under the selection.
    event.stopPropagation()
    this.deleteChart(this.selectedId)
  }

  private keysBelongToGrid(target: HTMLElement | null): boolean {
    if (!target || target === document.body || target.tagName === 'CANVAS') return true
    if (target.closest('.sc-chart')) return true
    // Univer keeps keyboard focus on a hidden cell editor while the grid is in use;
    // keys typed there are for the grid unless a cell is actually being edited.
    if (target.dataset.uComp === 'editor') return !this.api.getActiveWorkbook()?.isCellEditing()
    return false
  }
}

function clampRange(range: CellRange, sheet: Worksheet): CellRange | null {
  const lastRow = sheet.getRowCount() - 1
  const lastColumn = sheet.getColumnCount() - 1
  if (range.startRow > lastRow || range.startColumn > lastColumn) return null
  return {
    startRow: range.startRow,
    endRow: Math.min(range.endRow, lastRow),
    startColumn: range.startColumn,
    endColumn: Math.min(range.endColumn, lastColumn),
  }
}

/** Bounding box of the cells in a `set-range-values` payload (`{ row: { column: cell } }`). */
function matrixBounds(matrix: Record<string, Record<string, unknown>> | undefined): CellRange | null {
  if (!matrix) return null
  let startRow = Infinity
  let endRow = -Infinity
  let startColumn = Infinity
  let endColumn = -Infinity
  for (const rowKey in matrix) {
    const row = Number(rowKey)
    if (row < startRow) startRow = row
    if (row > endRow) endRow = row
    const cells = matrix[rowKey]
    for (const columnKey in cells) {
      const column = Number(columnKey)
      if (column < startColumn) startColumn = column
      if (column > endColumn) endColumn = column
    }
  }
  return Number.isFinite(startRow) && Number.isFinite(startColumn) ? { startRow, endRow, startColumn, endColumn } : null
}
