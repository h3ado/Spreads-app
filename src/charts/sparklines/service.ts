/**
 * Sparklines on the running grid: reading their values, keeping them on the
 * right cells when rows and columns move, repainting them when their data
 * changes, and the undoable actions behind the menus and the panel.
 *
 * Drawing is a canvas extension of Univer's spreadsheet renderer (`render.ts`),
 * so sparklines are painted in the same pass as the cells: they scroll, zoom,
 * freeze and hide with them for free and thousands cost no DOM nodes. Only the
 * cells in view are painted, and each sparkline's values are read once and
 * cached until a cell they come from changes.
 */
import type { FUniver, ICommandInfo, IDisposable, IMutationInfo, Univer, Workbook, Worksheet } from '@univerjs/presets'
import { CommandType, ICommandService, IUndoRedoService, IUniverInstanceService } from '@univerjs/presets'
import {
  EffectRefRangId, getSheetCommandTarget, handleDefaultRangeChangeWithEffectRefCommands, IRenderManagerService, SheetInterceptorService,
} from '@univerjs/preset-sheets-core'
import type { CellRange } from '../model'
import { rangesIntersect } from '../ranges'
import { axisBounds, type Bounds, extent, prepareValues } from './layout'
import {
  clearCells, createGroup, groupCells, newGroupId, planSparklines, type Sparkline, type SparklineGroup, type SparklineType,
  ungroupCells,
} from './model'
import { SET_SPARKLINES_MUTATION, type SetSparklinesParams, SparklineStore } from './store'
import { mapGroups, moveRangeRef, type SheetRange } from './transform'

export interface IndexedSparkline {
  group: SparklineGroup
  index: number
  sparkline: Sparkline
}

interface SheetIndex {
  byRow: Map<number, IndexedSparkline[]>
  count: number
}

const EFFECT_COMMANDS = new Set<string>(Object.values(EffectRefRangId))

/** Mutations that change cell values (the rest of `sheet.mutation.*` may change what is hidden or where cells are). */
const VALUE_MUTATION = 'sheet.mutation.set-range-values'

export class SparklineService {
  readonly store: SparklineStore
  private readonly disposables: IDisposable[] = []
  private readonly commands: ICommandService
  private readonly undoRedo: IUndoRedoService
  private readonly instances: IUniverInstanceService
  private readonly renders: IRenderManagerService
  private readonly indexes = new Map<string, SheetIndex>()
  /** Plotted values per sparkline, by unit. Dropped when a source cell may have changed. */
  private readonly values = new Map<string, Map<string, Array<number | null>>>()
  private readonly sharedBounds = new Map<string, Map<string, Bounds | null>>()
  private readonly listeners = new Set<() => void>()
  private version = 0
  private repaintFrame = 0
  private readonly pendingRepaint = new Set<string>()

  constructor(univer: Univer, private readonly api: FUniver) {
    const injector = univer.__getInjector()
    this.store = new SparklineStore(injector)
    this.commands = injector.get(ICommandService)
    this.undoRedo = injector.get(IUndoRedoService)
    this.instances = injector.get(IUniverInstanceService)
    this.renders = injector.get(IRenderManagerService)

    const offStore = this.store.subscribe((event) => {
      if (event.type === 'groups') this.indexes.delete(`${event.unitId}|${event.sheetId}`)
      else for (const key of [...this.indexes.keys()]) if (key.startsWith(`${event.unitId}|`)) this.indexes.delete(key)
      this.dropValues(event.unitId)
      if (event.type !== 'unloaded') this.repaint(event.unitId)
      this.bump()
    })
    this.disposables.push({ dispose: offStore })
    this.disposables.push(this.commands.onCommandExecuted((command) => this.onCommand(command)))
    // The sheets plugin starts with the first workbook, so its interceptor service only exists from then on.
    let intercepting = false
    const intercept = () => {
      if (intercepting || !injector.has(SheetInterceptorService)) return
      intercepting = true
      this.disposables.push(injector.get(SheetInterceptorService).interceptCommand({
        getMutations: (command) => this.followStructure(command),
      }))
    }
    intercept()
    this.disposables.push(api.addEvent(api.Event.WorkbookCreated, intercept))
  }

  dispose(): void {
    if (this.repaintFrame) cancelAnimationFrame(this.repaintFrame)
    this.disposables.forEach((d) => d.dispose())
    this.disposables.length = 0
    this.store.dispose()
    this.indexes.clear()
    this.values.clear()
    this.listeners.clear()
  }

  // ------------------------------------------------------------------ state

  subscribe = (listener: () => void): (() => void) => {
    this.listeners.add(listener)
    return () => this.listeners.delete(listener)
  }

  getVersion = (): number => this.version

  private bump(): void {
    this.version += 1
    this.listeners.forEach((listener) => listener())
  }

  groups(unitId: string, sheetId: string): SparklineGroup[] {
    return this.store.groups(unitId, sheetId)
  }

  /** Every sparkline of a sheet, keyed by row, for the painter. */
  index(unitId: string, sheetId: string): SheetIndex {
    const key = `${unitId}|${sheetId}`
    let index = this.indexes.get(key)
    if (index) return index
    index = { byRow: new Map(), count: 0 }
    for (const group of this.store.groups(unitId, sheetId)) {
      group.sparklines.forEach((sparkline, i) => {
        let row = index!.byRow.get(sparkline.row)
        if (!row) index!.byRow.set(sparkline.row, row = [])
        row.push({ group, index: i, sparkline })
        index!.count += 1
      })
    }
    this.indexes.set(key, index)
    return index
  }

  // ----------------------------------------------------------------- values

  private worksheet(unitId: string, sheetId: string): Worksheet | null {
    const workbook = this.instances.getUnit<Workbook>(unitId)
    return workbook?.getSheetBySheetId(sheetId) ?? null
  }

  /** Raw numbers of a source range in reading order; hidden cells are skipped unless the group shows them. */
  readSource(unitId: string, sparkline: Sparkline, displayHidden: boolean): Array<number | null> {
    const sheet = this.worksheet(unitId, sparkline.source.sheetId)
    if (!sheet) return []
    const { startRow, endRow, startColumn, endColumn } = sparkline.source.range
    const lastRow = Math.min(endRow, sheet.getRowCount() - 1)
    const lastColumn = Math.min(endColumn, sheet.getColumnCount() - 1)
    const out: Array<number | null> = []
    for (let r = startRow; r <= lastRow; r++) {
      if (!displayHidden && !sheet.getRowVisible(r)) continue
      for (let c = startColumn; c <= lastColumn; c++) {
        if (!displayHidden && !sheet.getColVisible(c)) continue
        const cell = sheet.getCellRaw(r, c)
        const v = cell?.v
        // Type 3 is a boolean kept as 0/1: not a value to plot. Text counts as an empty cell.
        out.push(typeof v === 'number' && Number.isFinite(v) && cell?.t !== 3 ? v : null)
      }
    }
    return out
  }

  /** Plotted values of one sparkline (empty-cell rule applied), cached. */
  valuesOf(unitId: string, group: SparklineGroup, index: number): Array<number | null> {
    let cache = this.values.get(unitId)
    if (!cache) this.values.set(unitId, cache = new Map())
    const key = `${group.id}:${index}`
    let values = cache.get(key)
    if (!values) {
      values = prepareValues(this.readSource(unitId, group.sparklines[index], group.displayHidden), group.emptyCells)
      cache.set(key, values)
    }
    return values
  }

  /** Dates of the group's date axis (read like a source range), cached; null without one. */
  datesOf(unitId: string, group: SparklineGroup): Array<number | null> | null {
    if (!group.dateAxis) return null
    let cache = this.values.get(unitId)
    if (!cache) this.values.set(unitId, cache = new Map())
    const key = `${group.id}:dates`
    let dates = cache.get(key)
    if (!dates) {
      dates = this.readSource(unitId, { row: 0, column: 0, source: group.dateAxis }, group.displayHidden)
      cache.set(key, dates)
    }
    return dates
  }

  /** Vertical range of one sparkline, applying the group's same-for-all or fixed axis settings. */
  boundsOf(unitId: string, group: SparklineGroup, index: number): Bounds | null {
    const own = extent(this.valuesOf(unitId, group, index))
    let shared: Bounds | null = null
    if (group.minAxis === 'group' || group.maxAxis === 'group') {
      let cache = this.sharedBounds.get(unitId)
      if (!cache) this.sharedBounds.set(unitId, cache = new Map())
      if (cache.has(group.id)) shared = cache.get(group.id) ?? null
      else {
        let min = Infinity
        let max = -Infinity
        group.sparklines.forEach((_, i) => {
          const e = extent(this.valuesOf(unitId, group, i))
          if (e) {
            min = Math.min(min, e.min)
            max = Math.max(max, e.max)
          }
        })
        shared = Number.isFinite(min) ? { min, max } : null
        cache.set(group.id, shared)
      }
    }
    return axisBounds(group, own, shared)
  }

  private dropValues(unitId: string): void {
    this.values.delete(unitId)
    this.sharedBounds.delete(unitId)
  }

  // ------------------------------------------------------------- repainting

  /** Clears the grid's cached tiles and repaints, once per frame however many changes arrive. */
  repaint(unitId: string): void {
    this.pendingRepaint.add(unitId)
    if (this.repaintFrame) return
    this.repaintFrame = requestAnimationFrame(() => {
      this.repaintFrame = 0
      for (const id of this.pendingRepaint) {
        const component = this.renders.getRenderUnitById(id)?.mainComponent as { makeForceDirty?(state?: boolean): void } | null | undefined
        component?.makeForceDirty?.(true)
      }
      this.pendingRepaint.clear()
    })
  }

  private hasSparklines(unitId: string): boolean {
    const state = this.store.get(unitId)
    return Object.values(state.sheets).some((groups) => groups.length > 0)
  }

  private onCommand(command: ICommandInfo): void {
    if (command.type !== CommandType.MUTATION || command.id === SET_SPARKLINES_MUTATION) return
    if (!command.id.startsWith('sheet.mutation.')) return
    const params = command.params as { unitId?: string; subUnitId?: string; cellValue?: Record<string, Record<string, unknown>> } | undefined
    const unitId = params?.unitId
    if (!unitId || !this.hasSparklines(unitId)) return
    if (command.id === VALUE_MUTATION) {
      const bounds = matrixBounds(params.cellValue)
      const sheetId = params.subUnitId
      if (!bounds || !sheetId || !this.sourcesTouch(unitId, sheetId, bounds)) return
    }
    // Anything else (hiding rows, filtering, moving cells) may change what a sparkline shows.
    this.dropValues(unitId)
    this.repaint(unitId)
  }

  private sourcesTouch(unitId: string, sheetId: string, bounds: CellRange): boolean {
    for (const groups of Object.values(this.store.get(unitId).sheets)) {
      for (const group of groups) {
        for (const s of group.sparklines) {
          if (s.source.sheetId === sheetId && rangesIntersect(s.source.range, bounds)) return true
        }
      }
    }
    return false
  }

  // --------------------------------------------------------- following cells

  /**
   * Runs inside every row/column insert, delete and move and every cut-paste
   * (Univer's "effect ref range" commands) and returns the sparkline changes as
   * extra mutations of that command, so one undo restores both together. A
   * sparkline whose cell is deleted goes with it; one whose data is deleted
   * entirely goes too (Excel would show it empty with a #REF! source).
   */
  private followStructure(command: ICommandInfo): { redos: IMutationInfo[]; undos: IMutationInfo[] } {
    const none = { redos: [], undos: [] }
    if (!EFFECT_COMMANDS.has(command.id)) return none
    const params = (command.params ?? {}) as {
      unitId?: string; subUnitId?: string
      fromRange?: CellRange; toRange?: CellRange; fromUnitId?: string; fromSubUnitId?: string; toUnitId?: string; toSubUnitId?: string
    }
    let unitId: string
    let mapRange: (ref: SheetRange) => SheetRange | null
    if (command.id === EffectRefRangId.MoveRangeCommandId) {
      const from = getSheetCommandTarget(this.instances, { unitId: params.fromUnitId, subUnitId: params.fromSubUnitId })
      if (!from || !params.fromRange || !params.toRange) return none
      unitId = from.unitId
      const toSheet = params.toSubUnitId ?? from.subUnitId
      const fromRange = params.fromRange
      const toRange = params.toRange
      mapRange = (ref) => moveRangeRef(ref, from.subUnitId, fromRange, toSheet, toRange)
    } else {
      const target = getSheetCommandTarget(this.instances, params)
      if (!target) return none
      unitId = target.unitId
      mapRange = (ref) => {
        if (ref.sheetId !== target.subUnitId) return ref
        const next = handleDefaultRangeChangeWithEffectRefCommands({ ...ref.range }, command)
        return next ? { sheetId: ref.sheetId, range: plain(next) } : null
      }
    }
    if (!this.hasSparklines(unitId)) return none
    const redos: IMutationInfo[] = []
    const undos: IMutationInfo[] = []
    for (const [sheetId, groups] of Object.entries(this.store.get(unitId).sheets)) {
      const next = mapGroups(groups, sheetId, mapRange)
      if (!next) continue
      // A cut-paste can carry sparklines onto another sheet.
      for (const [targetSheet, moved] of Object.entries(next)) {
        const before = targetSheet === sheetId ? groups : this.store.groups(unitId, targetSheet)
        const after = targetSheet === sheetId ? moved : [...before, ...moved]
        redos.push(this.mutation({ unitId, subUnitId: targetSheet, groups: after }))
        undos.push(this.mutation({ unitId, subUnitId: targetSheet, groups: before }))
      }
    }
    return { redos, undos: undos.reverse() }
  }

  private mutation(params: SetSparklinesParams): IMutationInfo<SetSparklinesParams> {
    return { id: SET_SPARKLINES_MUTATION, params }
  }

  // ---------------------------------------------------------------- actions

  /** Replaces a sheet's groups as one undoable step. */
  commit(unitId: string, sheetId: string, groups: SparklineGroup[]): boolean {
    const before = this.store.groups(unitId, sheetId)
    if (JSON.stringify(before) === JSON.stringify(groups)) return false
    const redo = this.mutation({ unitId, subUnitId: sheetId, groups })
    const undo = this.mutation({ unitId, subUnitId: sheetId, groups: before })
    const ok = this.commands.syncExecuteCommand(redo.id, redo.params)
    if (ok) this.undoRedo.pushUndoRedo({ unitID: unitId, undoMutations: [undo], redoMutations: [redo] })
    return ok
  }

  /**
   * Creates one group of sparklines (Insert > Sparklines). Sparklines already in
   * the location cells are replaced, as in Excel. Returns the new group's id, or
   * an error message.
   */
  insert(input: { unitId: string; type: SparklineType; dataSheetId: string; data: CellRange; sheetId: string; location: CellRange }): { groupId: string } | { error: string } {
    const plan = planSparklines(input.dataSheetId, input.data, input.location)
    if (typeof plan === 'string') return { error: plan }
    const id = newGroupId()
    const kept = clearCells(this.store.groups(input.unitId, input.sheetId), input.location)
    const group = createGroup({ id, sparklines: plan, type: input.type, markers: false, axis: input.type !== 'line' })
    return this.commit(input.unitId, input.sheetId, [...kept, group]) ? { groupId: id } : { error: 'The sparklines could not be added.' }
  }

  updateGroup(unitId: string, sheetId: string, groupId: string, change: Partial<SparklineGroup> | ((group: SparklineGroup) => SparklineGroup)): boolean {
    const groups = this.store.groups(unitId, sheetId)
    let found = false
    const next = groups.map((group) => {
      if (group.id !== groupId) return group
      found = true
      return typeof change === 'function' ? change(group) : { ...group, ...change, id: group.id }
    })
    return found && this.commit(unitId, sheetId, next)
  }

  clear(unitId: string, sheetId: string, range: CellRange): boolean {
    return this.commit(unitId, sheetId, clearCells(this.store.groups(unitId, sheetId), range))
  }

  /** Removes the whole groups that have a sparkline in `range` (Clear Selected Sparkline Groups). */
  clearGroups(unitId: string, sheetId: string, range: CellRange): boolean {
    const touched = (g: SparklineGroup) => g.sparklines.some((s) => s.row >= range.startRow && s.row <= range.endRow && s.column >= range.startColumn && s.column <= range.endColumn)
    return this.commit(unitId, sheetId, this.store.groups(unitId, sheetId).filter((g) => !touched(g)))
  }

  ungroup(unitId: string, sheetId: string, range: CellRange): boolean {
    return this.commit(unitId, sheetId, ungroupCells(this.store.groups(unitId, sheetId), range))
  }

  group(unitId: string, sheetId: string, range: CellRange): boolean {
    return this.commit(unitId, sheetId, groupCells(this.store.groups(unitId, sheetId), range))
  }

  /** The group that has a sparkline inside `range`, first found. */
  groupIn(unitId: string, sheetId: string, range: CellRange): SparklineGroup | null {
    return this.store.groups(unitId, sheetId).find((g) => g.sparklines.some((s) => s.row >= range.startRow && s.row <= range.endRow && s.column >= range.startColumn && s.column <= range.endColumn)) ?? null
  }

  onSelection(listener: () => void): () => void {
    const a = this.api.addEvent(this.api.Event.SelectionChanged, listener)
    const b = this.api.addEvent(this.api.Event.ActiveSheetChanged, listener)
    return () => {
      a.dispose()
      b.dispose()
    }
  }

  sheetName(unitId: string, sheetId: string): string | null {
    return this.instances.getUnit<Workbook>(unitId)?.getSheetBySheetId(sheetId)?.getName() ?? null
  }

  sheetIdByName(unitId: string, name: string): string | null {
    const sheets = this.instances.getUnit<Workbook>(unitId)?.getSheets() ?? []
    return sheets.find((sheet) => sheet.getName().toLowerCase() === name.toLowerCase())?.getSheetId() ?? null
  }

  select(range: CellRange): void {
    const sheet = this.api.getActiveWorkbook()?.getActiveSheet()
    sheet?.getRange(range.startRow, range.startColumn, range.endRow - range.startRow + 1, range.endColumn - range.startColumn + 1).activate()
  }

  /** Active workbook, sheet and selection: what the menu actions work on. */
  activeContext(): { unitId: string; sheetId: string; range: CellRange } | null {
    const workbook = this.api.getActiveWorkbook()
    const active = workbook?.getActiveRange()
    if (!workbook || !active) return null
    const { startRow, endRow, startColumn, endColumn } = active.getRange()
    return { unitId: workbook.getId(), sheetId: active.getSheetId(), range: { startRow, endRow, startColumn, endColumn } }
  }
}

function plain(range: CellRange): CellRange {
  return { startRow: range.startRow, endRow: range.endRow, startColumn: range.startColumn, endColumn: range.endColumn }
}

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
    for (const columnKey in matrix[rowKey]) {
      const column = Number(columnKey)
      if (column < startColumn) startColumn = column
      if (column > endColumn) endColumn = column
    }
  }
  return Number.isFinite(startRow) && Number.isFinite(startColumn) ? { startRow, endRow, startColumn, endColumn } : null
}
