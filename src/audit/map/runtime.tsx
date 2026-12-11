/**
 * The Model Map dialog and Trace This Number, loaded on first use (index.ts).
 * The map and the trace tree are worked out in the formula worker (audit engine);
 * this side draws the map, selects blocks, exports pictures, and writes the trace
 * report into a new sheet as one undo step.
 */
import { IDialogService } from '@univerjs/preset-sheets-core'
import type { FUniver, IDisposable, Injector, IWorksheetData, Univer } from '@univerjs/presets'
import { ICommandService, IUndoRedoService, mergeWorksheetSnapshotWithDefault } from '@univerjs/presets'
import { InsertSheetMutation, InsertSheetUndoMutationFactory, SetWorksheetActiveOperation } from '@univerjs/sheets'
import type { AuditEngine } from '../engine'
import type { GraphCell, GraphRange } from '../graph'
import { activeCell, notify, selectRanges, valueOf, workbookOf } from '../sheet'
import { connectAuditEngine } from '../worker'
import { type MapNode, type ModelMap, DEFAULT_MAX_PER_SHEET } from './model'
import { MapView, serializeMap, svgToPng } from './MapView'
import { REPORT_STYLES, REPORT_WIDTHS, rangeAddress, type ReportValue, traceReportCells } from './report'
import { type ChainKind, TRACE_DEFAULTS, traceShares } from './trace-tree'
import './map.css'

export const MODEL_MAP_COMPONENT = 'sheet-audit-model-map'

type Engine = { univer: Univer; univerAPI: FUniver }

export interface MapViewState {
  loading: boolean
  error: string | null
  map: ModelMap | null
  /** The workbook changed since the map was made. */
  stale: boolean
  perSheet: number
  /** How long the last build took on this side, round trip included. */
  ms: number | null
}

let current: MapController | null = null
export const getMapController = (): MapController | null => current

/** Cells of a range summed (or multiplied) for shares, at most this many looked at. */
const SHARE_SCAN = 100_000

export class MapController {
  private readonly disposables: IDisposable[] = []
  private readonly listeners = new Set<() => void>()
  private readonly audit: AuditEngine
  private dialogId: string | null = null
  private opened = 0
  private run = 0
  private version = 0
  state: MapViewState = { loading: false, error: null, map: null, stale: false, perSheet: DEFAULT_MAX_PER_SHEET, ms: null }

  constructor(readonly engine: Engine) {
    this.audit = connectAuditEngine(this.injector)
    const api = engine.univerAPI
    this.disposables.push(
      api.addEvent(api.Event.WorkbookDisposed, () => this.close()),
      this.injector.get(ICommandService).onCommandExecuted((command) => {
        if (!this.dialogId || this.state.stale || !this.state.map) return
        if (/^sheet\.mutation\.(set-range-values|insert-|remove-|move-|set-worksheet-name)|defined-name/.test(command.id)) this.set({ stale: true })
      }),
    )
  }

  private get injector(): Injector {
    return this.engine.univer.__getInjector()
  }

  readonly subscribe = (listener: () => void): (() => void) => {
    this.listeners.add(listener)
    return () => this.listeners.delete(listener)
  }

  getVersion = (): number => this.version

  private set(patch: Partial<MapViewState>): void {
    this.state = { ...this.state, ...patch }
    this.version++
    for (const listener of [...this.listeners]) listener()
  }

  async guard<T>(action: () => T | Promise<T>): Promise<T | undefined> {
    try {
      return await action()
    } catch (error) {
      notify(this.engine, error instanceof Error ? error.message : String(error), 'error')
      return undefined
    }
  }

  private unitId(): string {
    const unitId = this.engine.univerAPI.getActiveWorkbook()?.getId()
    if (!unitId) throw new Error('No workbook is open.')
    return unitId
  }

  // ------------------------------------------------------------------ map

  open(): void {
    if (!this.dialogId) {
      this.unitId()
      const id = `${MODEL_MAP_COMPONENT}-${++this.opened}`
      this.dialogId = id
      const service = this.injector.get(IDialogService)
      service.open({
        id,
        title: { title: 'Model Map' },
        children: { label: MODEL_MAP_COMPONENT },
        width: Math.min(1100, Math.max(640, window.innerWidth - 80)),
        draggable: true,
        mask: false,
        onClose: () => this.close(),
      })
      // Univer 1.6.3 only renders a dialog opened while another shows after the list is republished.
      service.close('')
    }
    void this.refresh()
  }

  close(): void {
    const id = this.dialogId
    this.dialogId = null
    if (id) this.injector.get(IDialogService).close(id)
  }

  isOpen(): boolean {
    return !!this.dialogId
  }

  async refresh(): Promise<ModelMap | null> {
    const unitId = this.unitId()
    const run = ++this.run
    this.set({ loading: true, error: null })
    const started = performance.now()
    try {
      const map = await this.audit.modelMap({ unitId, maxNodesPerSheet: this.state.perSheet })
      if (run !== this.run) return map
      this.set({ loading: false, map, stale: false, ms: Math.round(performance.now() - started) })
      return map
    } catch (error) {
      if (run === this.run) this.set({ loading: false, error: error instanceof Error ? error.message : String(error) })
      return null
    }
  }

  setPerSheet(perSheet: number): void {
    this.set({ perSheet })
    void this.refresh()
  }

  /** Selects a block's cells in the grid (switching sheet if needed). */
  select(node: MapNode): void {
    selectRanges(this.engine, node.ranges)
  }

  sheetName(sheetId: string): string {
    return workbookOf(this.engine)?.getSheetBySheetId(sheetId)?.getName() ?? sheetId
  }

  // ------------------------------------------------------------------ trace

  /** Writes the trace report for a cell (the active one by default) into a new sheet, as one undo step. */
  async traceNumber(cell?: GraphCell, caps: Partial<typeof TRACE_DEFAULTS> = {}): Promise<{ sheetId: string; name: string; rows: number } | null> {
    const unitId = this.unitId()
    const target = cell ?? activeCell(this.engine)
    if (!target) throw new Error('Select a cell to trace.')
    const limits = { ...TRACE_DEFAULTS, ...caps }
    const tree = await this.audit.traceTree({ unitId, cell: { sheetId: target.sheetId, row: target.row, column: target.column }, ...limits })
    const at = (range: GraphRange): GraphCell => ({ sheetId: range.sheetId, row: range.startRow, column: range.startColumn })
    const values: ReportValue[] = tree.rows.map((row) => (row.kind === 'cell' ? valueOf(this.engine, at(row.range), unitId) : null))
    const shares = traceShares(tree.rows, (i, kind) => {
      const row = tree.rows[i]
      if (row.kind === 'cell') return typeof values[i] === 'number' ? (values[i] as number) : null
      return this.aggregate(unitId, row.range, kind)
    })
    const workbook = workbookOf(this.engine, unitId)
    if (!workbook) throw new Error('No workbook is open.')
    const sheetName = (sheetId: string) => workbook.getSheetBySheetId(sheetId)?.getName() ?? sheetId
    const title = `${sheetName(target.sheetId)}!${rangeAddress({ sheetId: target.sheetId, startRow: target.row, endRow: target.row, startColumn: target.column, endColumn: target.column })}`
    const cellData = traceReportCells({ tree, title, sheetName, values, shares, caps: limits, when: `as calculated at ${new Date().toLocaleString()}` })
    const name = this.freeSheetName(unitId, `Trace ${title.replace(/^.*!/, '')}`)
    const sheetId = `trace-${Date.now().toString(36)}${Math.random().toString(36).slice(2, 6)}`
    const sheet = mergeWorksheetSnapshotWithDefault({
      id: sheetId,
      name,
      rowCount: Math.max(100, tree.rows.length + 20),
      columnCount: 26,
      cellData: cellData as IWorksheetData['cellData'],
      columnData: Object.fromEntries(REPORT_WIDTHS.map((w, i) => [i, { w }])),
    })
    const redo = { unitId, index: workbook.getSheets().length, sheet, styles: REPORT_STYLES }
    const undo = InsertSheetUndoMutationFactory(this.injector, redo)
    const commands = this.injector.get(ICommandService)
    commands.syncExecuteCommand(InsertSheetMutation.id, redo)
    this.injector.get(IUndoRedoService).pushUndoRedo({
      unitID: unitId,
      undoMutations: [{ id: 'sheet.mutation.remove-sheet', params: undo }],
      redoMutations: [{ id: InsertSheetMutation.id, params: redo }],
    })
    commands.syncExecuteCommand(SetWorksheetActiveOperation.id, { unitId, subUnitId: sheetId })
    const notes = [tree.truncated.depth || tree.truncated.rows ? 'cut at the size limits' : '', tree.loops ? `${tree.loops} loop${tree.loops === 1 ? '' : 's'}` : ''].filter(Boolean)
    notify(this.engine, `Traced ${title}: ${tree.rows.length - 1} input${tree.rows.length === 2 ? '' : 's'} on sheet "${name}"${notes.length ? ` (${notes.join(', ')})` : ''}.`, 'success')
    return { sheetId, name, rows: tree.rows.length }
  }

  /** The sum or product of a range's numbers, for shares; null if it is too big to read. */
  private aggregate(unitId: string, range: GraphRange, kind: ChainKind): number | null {
    const worksheet = workbookOf(this.engine, unitId)?.getSheetBySheetId(range.sheetId)
    if (!worksheet) return null
    const endRow = Math.min(range.endRow, worksheet.getLastRowWithContent())
    const endColumn = Math.min(range.endColumn, worksheet.getLastColumnWithContent())
    if ((endRow - range.startRow + 1) * (endColumn - range.startColumn + 1) > SHARE_SCAN) return null
    let total = kind === 'sum' ? 0 : 1
    let any = false
    for (let row = range.startRow; row <= endRow; row++) {
      for (let column = range.startColumn; column <= endColumn; column++) {
        const value = valueOf(this.engine, { sheetId: range.sheetId, row, column }, unitId)
        if (typeof value !== 'number') continue
        any = true
        total = kind === 'sum' ? total + value : total * value
      }
    }
    return any ? total : null
  }

  private freeSheetName(unitId: string, base: string): string {
    const clean = base.replace(/[\\/?*:[\]']/g, ' ').trim().slice(0, 28) || 'Trace'
    const taken = new Set((workbookOf(this.engine, unitId)?.getSheets() ?? []).map((sheet) => sheet.getName().toLowerCase()))
    if (!taken.has(clean.toLowerCase())) return clean
    for (let n = 2; ; n++) if (!taken.has(`${clean} ${n}`.toLowerCase())) return `${clean} ${n}`
  }

  dispose(): void {
    this.close()
    this.disposables.forEach((d) => d.dispose())
    this.disposables.length = 0
    this.listeners.clear()
  }

  /** `window.__modelMap` in development builds. */
  readonly api = {
    open: () => this.open(),
    close: () => this.close(),
    isOpen: () => this.isOpen(),
    refresh: () => this.refresh(),
    /** The last map, without coordinates, for checks. */
    map: async () => {
      const map = this.state.map ?? (await this.refresh())
      if (!map) return null
      return {
        stats: map.stats,
        lanes: map.lanes.map((lane) => ({ sheet: lane.name, blocks: lane.blocks })),
        nodes: map.nodes.map((node) => ({ id: node.id, sheet: this.sheetName(node.sheetId), role: node.role, label: node.label, address: node.address, cells: node.cells, rank: node.rank, folded: node.folded })),
        edges: map.edges.map(({ from, to, count, back }) => ({ from, to, count, back })),
      }
    },
    selectNode: (id: number) => {
      const node = this.state.map?.nodes.find((candidate) => candidate.id === id)
      if (!node) throw new Error(`No block ${id} on the map.`)
      this.select(node)
    },
    setPerSheet: (n: number) => this.setPerSheet(n),
    /** What Export SVG / Export PNG would save, without saving it. */
    exportPreview: async () => {
      const svg = document.querySelector<SVGSVGElement>('svg.mm-svg')
      const map = this.state.map
      if (!svg || !map) throw new Error('Open the model map first.')
      const text = serializeMap(svg, map, getComputedStyle(svg.parentElement!).backgroundColor)
      const png = await svgToPng(text, map.width, map.height)
      return { svgBytes: text.length, svgStart: text.slice(0, 200), unresolved: /var\(|color\(/.test(text), pngBytes: png.size, width: map.width, height: map.height }
    },
    traceNumber: (ref?: { sheetId: string; row: number; column: number }) => this.traceNumber(ref),
  }
}

export function startModelMap(engine: Engine): MapController {
  const controller = new MapController(engine)
  const component = engine.univerAPI.registerComponent(MODEL_MAP_COMPONENT, MapView)
  current = controller
  const dispose = controller.dispose.bind(controller)
  controller.dispose = () => {
    component.dispose()
    dispose()
    if (current === controller) current = null
  }
  return controller
}
