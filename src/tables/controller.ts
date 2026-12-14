/**
 * Structured references on the UI thread: keeps the table layout (layout.ts) in step
 * with Univer's tables and hands it to the formula worker, and keeps formula text
 * right when tables change.
 *
 *  - Layout: rebuilt from TableManager whenever a table is added, removed, renamed or
 *    resized, a column is renamed, or a sheet is renamed, added or removed; posted to
 *    the worker, then one full recalculation (the same text may now mean other cells).
 *  - Renaming a table (Univer's table settings) rewrites every formula that names it,
 *    in the same undo step (a command interceptor). Univer 1.6.3 does that itself only
 *    for the reference forms its lexer knows and with case-sensitive names; this runs
 *    after it, from the original text, so its result is the one kept.
 *  - Renaming a column: typing a new name into a table's header cell renames the
 *    column (Univer has no column rename) and rewrites the formulas, one undo step.
 *  - Deleting a table turns its structured references into A1 references (Excel's
 *    Convert to Range) instead of #REF!.
 *  - Calculated columns: see calculated.ts. The fill is its own undo step after the
 *    typed cell's, so Ctrl+Z once takes the fill back and keeps the typed cell, as
 *    in Excel. The column's formula is kept in its `meta.calculatedColumnFormula`
 *    (what the xlsx module writes as `calculatedColumnFormula`).
 */
import type { FUniver, ICellData, IDisposable, Injector, IObjectMatrixPrimitiveType, IUndoRedoService as UndoRedo, Univer, Workbook } from '@univerjs/presets'
import { CommandType, ICommandService, IConfigService, IUndoRedoService, IUniverInstanceService, sequenceExecute, UniverInstanceType } from '@univerjs/presets'
import { LexerTreeBuilder } from '@univerjs/engine-formula'
import { type ISetRangeValuesMutationParams, SetRangeValuesMutation, SetRangeValuesUndoMutationFactory, SheetInterceptorService } from '@univerjs/sheets'
import { TableManager } from '@univerjs/sheets-table'
import { getUiSettings } from '../app/ui-settings'
import { nameUndoEntry } from '../history/undo/recorder'
import { editHasValue, type Expansion, newColumnName, planAutoExpand } from './auto-expand'
import { type CellLike, planCalculatedColumn, planNewRows } from './calculated'
import { postTableLayout } from './engine'
import { editText, headerRenames } from './header-renames'
import { layoutFromStored, setTableLayout, tableLayout, type TableLayout } from './layout'
import {
  renameColumnInFormula,
  renameTableInFormula,
  rewriteStructuredReferencesDetailed,
  type StructuredRefContext,
  tableAt,
} from './structured-refs'

export const SET_COLUMN_MUTATION = 'tables.mutation.set-column'
export const FILL_CALCULATED_COLUMN_COMMAND = 'tables.command.fill-calculated-column'
export const UNDO_EXPANSION_COMMAND = 'tables.command.undo-expansion'
/** Resizes a table (AutoExpand and its undo). */
export const RESIZE_TABLE_MUTATION = 'tables.mutation.resize'

export interface ResizeTableParams {
  unitId: string
  subUnitId: string
  tableId: string
  range: { startRow: number; endRow: number; startColumn: number; endColumn: number }
  /** Name of the column added on the right. */
  columnName?: string
}

/** The last automatic expansion (AutoExpand), for the AutoCorrect button. */
export interface ExpansionInfo {
  unitId: string
  subUnitId: string
  tableId: string
  tableName: string
  side: Expansion['side']
  oldRange: Expansion['oldRange']
  newRange: Expansion['newRange']
  /** The typed cell. */
  row: number
  column: number
  /** Cells the calculated columns filled into the new row afterwards. */
  filled: Array<{ row: number; column: number; formula: string }>
  /** The header cell written for a new column ("Column5"), if any. */
  header: { row: number; column: number; text: string } | null
}

export interface SetColumnParams {
  unitId: string
  subUnitId: string
  tableId: string
  columnIndex: number
  displayName?: string
  meta?: Record<string, unknown>
}

interface Mutation {
  id: string
  params: object
}

interface FillParams {
  unitId: string
  subUnitId: string
  tableId: string
  columnIndex: number
  cells: Array<{ row: number; formula: string }>
  columnFormula?: string
}

const SET_TABLE_CONFIG = 'sheet.command.set-table-config'
const DELETE_TABLE = 'sheet.command.delete-table'
const SET_RANGE_VALUES = 'sheet.command.set-range-values'
const SHEET_STRUCTURE = /^sheet\.mutation\.(set-worksheet-name|insert-sheet|remove-sheet)$/

type Matrix = IObjectMatrixPrimitiveType<ICellData | null>

export class TablesController {
  private readonly disposables: IDisposable[] = []
  private readonly commands: ICommandService
  private readonly tables: TableManager
  private readonly instances: IUniverInstanceService
  private readonly undo: UndoRedo
  private readonly worker: Worker | null
  private syncQueued = false
  private recalcTimer: ReturnType<typeof setTimeout> | undefined
  private disposed = false
  /** Typed into a table data cell by the set-range-values command running now; filled after it. */
  private pendingFill: FillParams | null = null
  /** Last known last row of every table, to notice rows added. */
  private readonly lastRows = new Map<string, number>()
  /** Worked out by the set-range-values interceptor; announced once the command has run. */
  private pendingExpansion: ExpansionInfo | null = null
  /** The last expansion, while its AutoCorrect button may still act on it. */
  expansion: ExpansionInfo | null = null
  private readonly expansionListeners = new Set<() => void>()

  constructor(private readonly injector: Injector, private readonly univerAPI: FUniver) {
    this.commands = injector.get(ICommandService)
    this.tables = injector.get(TableManager)
    this.instances = injector.get(IUniverInstanceService)
    this.undo = injector.get(IUndoRedoService)
    const workerURL = (injector.get(IConfigService).getConfig('rpc.main-thread.config') as { workerURL?: unknown } | undefined)?.workerURL
    this.worker = typeof Worker !== 'undefined' && workerURL instanceof Worker ? workerURL : null

    this.disposables.push(
      this.commands.registerCommand({ id: SET_COLUMN_MUTATION, type: CommandType.MUTATION, handler: (_accessor, params?: SetColumnParams) => this.applyColumn(params) }),
      this.commands.registerCommand({ id: FILL_CALCULATED_COLUMN_COMMAND, type: CommandType.COMMAND, handler: (_accessor, params?: FillParams) => this.fill(params) }),
      this.commands.registerCommand({ id: RESIZE_TABLE_MUTATION, type: CommandType.MUTATION, handler: (_accessor, params?: ResizeTableParams) => this.resize(params) }),
      this.commands.registerCommand({ id: UNDO_EXPANSION_COMMAND, type: CommandType.COMMAND, handler: () => this.undoExpansion() }),
    )
    const sub = (observable: { subscribe(fn: () => void): { unsubscribe(): void } }) => {
      const subscription = observable.subscribe(() => this.queueSync())
      this.disposables.push({ dispose: () => subscription.unsubscribe() })
    }
    sub(this.tables.tableAdd$)
    sub(this.tables.tableDelete$)
    sub(this.tables.tableNameChanged$)
    const ranges = this.tables.tableRangeChanged$.subscribe((event) => {
      this.queueSync()
      setTimeout(() => this.fillNewRows(event.unitId, event.tableId), 0)
    })
    this.disposables.push({ dispose: () => ranges.unsubscribe() })
    this.disposables.push(this.commands.onCommandExecuted((command) => {
      if (command.id === SET_COLUMN_MUTATION || SHEET_STRUCTURE.test(command.id)) this.queueSync()
      if (command.id === SET_RANGE_VALUES) {
        const expansion = this.pendingExpansion
        this.pendingExpansion = null
        if (expansion) this.setExpansion(expansion)
      }
      if (command.id === SET_RANGE_VALUES && this.pendingFill) {
        const fill = this.pendingFill
        this.pendingFill = null
        // After the typed cell's undo step is on the stack: the fill is a step of its own.
        setTimeout(() => {
          if (!this.disposed) void this.commands.executeCommand(FILL_CALCULATED_COLUMN_COMMAND, fill)
        }, 0)
      }
    }))
    this.disposables.push(univerAPI.addEvent(univerAPI.Event.WorkbookCreated, () => this.queueSync()))
    this.disposables.push(univerAPI.addEvent(univerAPI.Event.WorkbookDisposed, () => this.queueSync()))

    const interceptors = injector.get(SheetInterceptorService)
    // After Univer's own formula updates (priority 0), so the text worked out here is what stays.
    this.disposables.push(interceptors.interceptCommand({
      priority: -100,
      getMutations: (command: { id: string; params?: Record<string, unknown> }) => {
        try {
          return this.mutationsFor(command as { id: string; params?: Record<string, unknown> })
        } catch (error) {
          console.error('Structured references', error)
          return { redos: [], undos: [] }
        }
      },
    } as never))
    this.queueSync()
  }

  // ------------------------------------------------------------------ the layout

  private queueSync(): void {
    if (this.syncQueued || this.disposed) return
    this.syncQueued = true
    queueMicrotask(() => {
      this.syncQueued = false
      this.sync()
    })
  }

  /** The layout read from Univer now. */
  readLayout(): { tables: TableLayout[]; sheets: Record<string, Record<string, string>> } {
    const tables: TableLayout[] = []
    const sheets: Record<string, Record<string, string>> = {}
    for (const workbook of this.instances.getAllUnitsForType<Workbook>(UniverInstanceType.UNIVER_SHEET)) {
      const unitId = workbook.getUnitId()
      const names: Record<string, string> = {}
      for (const sheet of workbook.getSheets()) names[sheet.getSheetId()] = sheet.getName()
      sheets[unitId] = names
      try {
        tables.push(...layoutFromStored(unitId, this.tables.toJSON(unitId) as never, names))
      } catch {
        // A workbook still loading.
      }
    }
    return { tables, sheets }
  }

  sync(): void {
    if (this.disposed) return
    const before = tableLayout()
    const next = this.readLayout()
    for (const table of next.tables) if (!this.lastRows.has(`${table.unitId}|${table.id}`)) this.lastRows.set(`${table.unitId}|${table.id}`, table.range.endRow)
    if (!setTableLayout(next)) return
    if (this.worker) postTableLayout(this.worker, next)
    // Only sheet names changed and there are no tables: nothing calculates differently.
    if (!before.tables.length && !next.tables.length) return
    clearTimeout(this.recalcTimer)
    this.recalcTimer = setTimeout(() => {
      try {
        this.univerAPI.getFormula().executeCalculation()
      } catch {
        // No workbook at the moment.
      }
    }, 30)
  }

  // ------------------------------------------------------------------ the column mutation

  private applyColumn(params?: SetColumnParams): boolean {
    if (!params) return false
    const column = this.tables.getTableById(params.unitId, params.tableId)?.getTableColumnByIndex(params.columnIndex)
    if (!column) return false
    if (params.displayName !== undefined) column.displayName = params.displayName
    if (params.meta !== undefined) column.setMeta({ ...params.meta })
    return true
  }

  // ------------------------------------------------------------------ formulas of a workbook

  private workbook(unitId: string): Workbook | null {
    return this.instances.getUnit<Workbook>(unitId, UniverInstanceType.UNIVER_SHEET) ?? null
  }

  /** Mutations that rewrite every formula cell `change` gives new text for (given the cell's context). */
  private rewriteFormulas(unitId: string, change: (formula: string, ctx: StructuredRefContext) => string): { redos: Mutation[]; undos: Mutation[] } {
    const redos: Mutation[] = []
    const undos: Mutation[] = []
    const workbook = this.workbook(unitId)
    if (!workbook) return { redos, undos }
    const layout = tableLayout().tables.filter((table) => table.unitId === unitId)
    for (const sheet of workbook.getSheets()) {
      const sheetName = sheet.getName()
      const cellValue: Matrix = {}
      let any = false
      sheet.getCellMatrix().forValue((row, column, cell) => {
        if (typeof cell?.f !== 'string' || !cell.f) return
        const next = change(cell.f, { tables: layout, current: { sheetName, row, column } })
        if (next === cell.f) return
        ;(cellValue[row] ??= {})[column] = { f: next, si: cell.si ?? null }
        any = true
      })
      if (!any) continue
      const params: ISetRangeValuesMutationParams = { unitId, subUnitId: sheet.getSheetId(), cellValue }
      redos.push({ id: SetRangeValuesMutation.id, params })
      undos.push({ id: SetRangeValuesMutation.id, params: this.injector.invoke((accessor) => SetRangeValuesUndoMutationFactory(accessor, params)) })
    }
    // Calculated column formulas kept on the columns.
    for (const table of layout) {
      const instance = this.tables.getTableById(unitId, table.id)
      table.columns.forEach((_name, columnIndex) => {
        const column = instance?.getTableColumnByIndex(columnIndex)
        const meta = (column?.getMeta() ?? {}) as Record<string, unknown>
        const formula = meta.calculatedColumnFormula
        if (typeof formula !== 'string') return
        const next = change(formula, { tables: layout, current: { sheetName: table.sheetName, row: table.range.startRow + 1, column: table.range.startColumn + columnIndex } })
        if (next === formula) return
        const base = { unitId, subUnitId: table.sheetId, tableId: table.id, columnIndex }
        redos.push({ id: SET_COLUMN_MUTATION, params: { ...base, meta: { ...meta, calculatedColumnFormula: next } } })
        undos.push({ id: SET_COLUMN_MUTATION, params: { ...base, meta: { ...meta } } })
      })
    }
    return { redos, undos }
  }

  private mutationsFor(command: { id: string; params?: Record<string, unknown> }): { redos: Mutation[]; undos: Mutation[] } {
    const none = { redos: [] as Mutation[], undos: [] as Mutation[] }
    const params = command.params ?? {}
    const unitId = params.unitId as string | undefined
    if (!unitId) return none
    if (command.id === SET_TABLE_CONFIG) {
      const name = params.name as string | undefined
      const old = (params.oldTableName as string | undefined) ?? (params.tableId ? this.tables.getTableById(unitId, params.tableId as string)?.getDisplayName() : undefined)
      if (!name || !old || name === old) return none
      return this.rewriteFormulas(unitId, (formula) => renameTableInFormula(formula, old, name))
    }
    if (command.id === DELETE_TABLE) {
      const tableName = (params.tableName as string | undefined) ?? (params.tableId ? this.tables.getTableById(unitId, params.tableId as string)?.getDisplayName() : undefined)
      if (!tableName) return none
      // Convert to range: references to the table become the cells they meant.
      return this.rewriteFormulas(unitId, (formula, ctx) => rewriteStructuredReferencesDetailed(formula, ctx, tableName).text)
    }
    if (command.id === SET_RANGE_VALUES) return this.afterCellEdit(unitId, params.subUnitId as string, params.cellValue as Matrix | undefined)
    return none
  }

  // ------------------------------------------------------------------ edits of table cells

  /** Header cells typed over rename their columns; one formula typed into a data cell may become a calculated column. */
  private afterCellEdit(unitId: string, subUnitId: string, cellValue: Matrix | undefined): { redos: Mutation[]; undos: Mutation[] } {
    const redos: Mutation[] = []
    const undos: Mutation[] = []
    if (!cellValue || !subUnitId) return { redos, undos }
    const layout = tableLayout().tables.filter((table) => table.unitId === unitId)
    const onSheet = layout.filter((table) => table.sheetId === subUnitId)
    if (!onSheet.length) return { redos, undos }
    const entries: Array<[number, number, ICellData | null]> = []
    for (const [r, row] of Object.entries(cellValue)) for (const [c, cell] of Object.entries(row ?? {})) entries.push([Number(r), Number(c), cell as ICellData | null])

    // Column renames.
    for (const rename of headerRenames(onSheet, entries.map(([row, column, cell]) => ({ row, column, cell })))) {
      const { table, index, row, column, old, name } = rename
      const ids = { unitId, subUnitId, tableId: table.id, columnIndex: index }
      redos.push({ id: SET_COLUMN_MUTATION, params: { ...ids, displayName: name } })
      undos.push({ id: SET_COLUMN_MUTATION, params: { ...ids, displayName: old } })
      if (name !== rename.typed) {
        const fix: ISetRangeValuesMutationParams = { unitId, subUnitId, cellValue: { [row]: { [column]: { v: name, p: null } } } }
        redos.push({ id: SetRangeValuesMutation.id, params: fix })
      }
      const renames = this.rewriteFormulas(unitId, (formula, ctx) => renameColumnInFormula(formula, ctx, table.name, old, name))
      redos.push(...renames.redos)
      undos.push(...renames.undos)
    }

    // AutoExpand: one value typed right below or beside a table grows it, in this undo step.
    this.pendingExpansion = null
    if (entries.length === 1 && getUiSettings().tableAutoExpand) {
      const [row, column, cell] = entries[0]
      const plan = planAutoExpand(onSheet, subUnitId, row, column, editHasValue(cell))
      if (plan) {
        const expansion = this.expansionMutations(unitId, subUnitId, plan, row, column, cell)
        redos.push(...expansion.redos)
        undos.push(...expansion.undos)
        this.pendingExpansion = expansion.info
        this.pendingFill = null
        return { redos, undos }
      }
    }

    // One formula typed into a data cell: maybe a calculated column, filled after this command.
    this.pendingFill = null
    if (entries.length === 1) {
      const [row, column, cell] = entries[0]
      const table = tableAt({ tables: onSheet }, onSheet[0].sheetName, row, column) as TableLayout | undefined
      if (table && typeof cell?.f === 'string' && cell.f.startsWith('=')) {
        const sheet = this.workbook(unitId)?.getSheetBySheetId(subUnitId)
        if (sheet) {
          const plan = planCalculatedColumn(table, row, column, cell.f, (r, c) => (sheet.getCellRaw(r, c) ?? null) as CellLike | null, this.mover())
          if (plan) this.pendingFill = { unitId, subUnitId, tableId: table.id, columnIndex: column - table.range.startColumn, cells: plan.cells, columnFormula: plan.columnFormula }
        }
      }
    }
    return { redos, undos }
  }

  // ------------------------------------------------------------------ AutoExpand

  /** The table resize (and a new column's name) for an expansion. */
  private expansionMutations(unitId: string, subUnitId: string, plan: Expansion, row: number, column: number, cell: ICellData | null): { redos: Mutation[]; undos: Mutation[]; info: ExpansionInfo } {
    const ids = { unitId, subUnitId, tableId: plan.table.id }
    let header: ExpansionInfo['header'] = null
    let columnName: string | undefined
    const redos: Mutation[] = []
    const undos: Mutation[] = []
    if (plan.side === 'right') {
      const headerRow = plan.table.range.startRow
      columnName = newColumnName(plan.table.columns)
      if (plan.table.hasHeader && row === headerRow) {
        // The typed text is the new column's name, made unique as Excel does ("Sales2").
        const typed = editText(cell).trim()
        const taken = new Set(plan.table.columns.map((item) => item.toLowerCase()))
        columnName = typed || columnName
        for (let n = 2, base = columnName; taken.has(columnName.toLowerCase()); n++) columnName = `${base}${n}`
      } else if (plan.table.hasHeader) {
        // A value typed beside the data: Excel names the new column "Column5" in its header cell.
        header = { row: headerRow, column, text: columnName }
        const values: ISetRangeValuesMutationParams = { unitId, subUnitId, cellValue: { [headerRow]: { [column]: { v: columnName, p: null, f: null, si: null } } } }
        redos.push({ id: SetRangeValuesMutation.id, params: values })
        undos.push({ id: SetRangeValuesMutation.id, params: this.injector.invoke((accessor) => SetRangeValuesUndoMutationFactory(accessor, values)) })
      }
    }
    redos.push({ id: RESIZE_TABLE_MUTATION, params: { ...ids, range: plan.newRange, ...(columnName ? { columnName } : {}) } satisfies ResizeTableParams })
    undos.unshift({ id: RESIZE_TABLE_MUTATION, params: { ...ids, range: plan.oldRange } satisfies ResizeTableParams })
    return {
      redos,
      undos,
      info: { ...ids, tableName: plan.table.name, side: plan.side, oldRange: plan.oldRange, newRange: plan.newRange, row, column, filled: [], header },
    }
  }

  /**
   * Applies a resize. Univer 1.6.3's `updateTableRange` puts a column added on the right
   * before the last column (it splices at the sheet column, not the table's), and removes
   * the column before the last when the table shrinks on the right; the column order is
   * corrected around it so columns keep their names and calculated formulas.
   */
  private resize(params?: ResizeTableParams): boolean {
    if (!params) return false
    const table = this.tables.getTableById(params.unitId, params.tableId)
    if (!table) return false
    const old = table.getRange()
    const order = (table as unknown as { _columnOrder?: string[] })._columnOrder
    const grow = params.range.endColumn - old.endColumn
    if (grow < 0 && Array.isArray(order) && order.length > -grow) {
      const last = order.splice(order.length + grow, -grow)
      order.splice(order.length - 1, 0, ...last)
    }
    const before = Array.isArray(order) ? [...order] : null
    this.tables.updateTableRange(params.unitId, params.tableId, { newRange: { ...old, ...params.range } })
    if (grow > 0 && Array.isArray(order) && before) {
      const kept = order.filter((id) => before.includes(id))
      const added = order.filter((id) => !before.includes(id))
      order.splice(0, order.length, ...kept, ...added)
      const column = params.columnName ? table.getTableColumnByIndex(order.length - 1) : null
      if (column && params.columnName) column.displayName = params.columnName
    }
    this.queueSync()
    return true
  }

  private setExpansion(info: ExpansionInfo | null): void {
    this.expansion = info
    for (const listener of [...this.expansionListeners]) listener()
  }

  /** Hides the AutoCorrect button (another edit, another sheet). */
  forgetExpansion(): void {
    if (this.expansion) this.setExpansion(null)
  }

  onExpansion(listener: () => void): () => void {
    this.expansionListeners.add(listener)
    return () => this.expansionListeners.delete(listener)
  }

  /**
   * "Undo table expansion": the table goes back to its old size and the cells its calculated
   * columns filled into the new row are cleared; the typed value stays. One undo step.
   */
  private undoExpansion(): boolean {
    const info = this.expansion
    if (!info) return false
    const table = this.tables.getTableById(info.unitId, info.tableId)
    const range = table?.getRange()
    const sheet = this.workbook(info.unitId)?.getSheetBySheetId(info.subUnitId)
    if (!table || !range || !sheet || range.endRow !== info.newRange.endRow || range.endColumn !== info.newRange.endColumn) {
      this.setExpansion(null)
      return false
    }
    const ids = { unitId: info.unitId, subUnitId: info.subUnitId, tableId: info.tableId }
    const columnName = info.side === 'right' ? table.getTableColumnByIndex(table.getColumnsCount() - 1)?.getDisplayName() : undefined
    const redos: Mutation[] = [{ id: RESIZE_TABLE_MUTATION, params: { ...ids, range: info.oldRange } satisfies ResizeTableParams }]
    const undos: Mutation[] = [{ id: RESIZE_TABLE_MUTATION, params: { ...ids, range: info.newRange, ...(columnName ? { columnName } : {}) } satisfies ResizeTableParams }]
    const cellValue: Matrix = {}
    let clear = false
    for (const cell of info.filled) {
      if (sheet.getCellRaw(cell.row, cell.column)?.f !== cell.formula) continue
      ;(cellValue[cell.row] ??= {})[cell.column] = { v: null, f: null, si: null, p: null }
      clear = true
    }
    if (info.header && String(sheet.getCellRaw(info.header.row, info.header.column)?.v ?? '') === info.header.text) {
      ;(cellValue[info.header.row] ??= {})[info.header.column] = { v: null, f: null, si: null, p: null }
      clear = true
    }
    if (clear) {
      const values: ISetRangeValuesMutationParams = { unitId: info.unitId, subUnitId: info.subUnitId, cellValue }
      redos.push({ id: SetRangeValuesMutation.id, params: values })
      undos.unshift({ id: SetRangeValuesMutation.id, params: this.injector.invoke((accessor) => SetRangeValuesUndoMutationFactory(accessor, values)) })
    }
    this.setExpansion(null)
    if (!sequenceExecute(redos, this.commands).result) return false
    const item = { unitID: info.unitId, undoMutations: undos, redoMutations: redos }
    this.undo.pushUndoRedo(item)
    nameUndoEntry(item, `Undo table expansion (${info.tableName})`)
    return true
  }

  private mover(): (formula: string, rowOffset: number) => string {
    const lexer = this.injector.get(LexerTreeBuilder)
    return (formula, rowOffset) => (rowOffset === 0 ? formula : lexer.moveFormulaRefOffset(formula, 0, rowOffset))
  }

  /** Writes a calculated column's cells and remembers its formula: one undo step. */
  private fill(params?: FillParams): boolean {
    if (!params) return false
    const { unitId, subUnitId, tableId, columnIndex } = params
    const table = this.tables.getTableById(unitId, tableId)
    const column = table?.getTableColumnByIndex(columnIndex)
    if (!table || !column) return false
    const sheetColumn = table.getRange().startColumn + columnIndex
    const redos: Mutation[] = []
    const undos: Mutation[] = []
    if (params.cells.length) {
      const cellValue: Matrix = {}
      for (const { row, formula } of params.cells) (cellValue[row] ??= {})[sheetColumn] = { f: formula, si: null, v: null, p: null, t: null }
      const values: ISetRangeValuesMutationParams = { unitId, subUnitId, cellValue }
      redos.push({ id: SetRangeValuesMutation.id, params: values })
      undos.push({ id: SetRangeValuesMutation.id, params: this.injector.invoke((accessor) => SetRangeValuesUndoMutationFactory(accessor, values)) })
    }
    const meta = { ...((column.getMeta() ?? {}) as Record<string, unknown>) }
    if (params.columnFormula && meta.calculatedColumnFormula !== params.columnFormula) {
      const ids = { unitId, subUnitId, tableId, columnIndex }
      redos.push({ id: SET_COLUMN_MUTATION, params: { ...ids, meta: { ...meta, calculatedColumnFormula: params.columnFormula } } })
      undos.push({ id: SET_COLUMN_MUTATION, params: { ...ids, meta } })
    }
    if (!redos.length) return true
    if (!sequenceExecute(redos, this.commands).result) return false
    this.undo.pushUndoRedo({ unitID: unitId, undoMutations: undos.reverse(), redoMutations: redos })
    return true
  }

  /** Rows added to a table get its calculated columns (a step of its own, like Excel's fill). */
  private fillNewRows(unitId: string, tableId: string): void {
    if (this.disposed) return
    const table = this.tables.getTableById(unitId, tableId)
    if (!table) return
    const id = `${unitId}|${tableId}`
    const endRow = table.getRange().endRow
    const before = this.lastRows.get(id)
    this.lastRows.set(id, endRow)
    if (before === undefined || endRow <= before) return
    const layout = this.readLayout().tables.find((item) => item.unitId === unitId && item.id === tableId)
    const sheet = this.workbook(unitId)?.getSheetBySheetId(table.getSubunitId())
    if (!layout || !sheet) return
    for (let index = 0; index < table.getColumnsCount(); index++) {
      const formula = (table.getTableColumnByIndex(index)?.getMeta() as Record<string, unknown> | undefined)?.calculatedColumnFormula
      if (typeof formula !== 'string' || !formula.startsWith('=')) continue
      const column = layout.range.startColumn + index
      const cells = planNewRows(layout, column, formula, (r, c) => (sheet.getCellRaw(r, c) ?? null) as CellLike | null, this.mover())
      const expansion = this.expansion
      if (expansion && expansion.unitId === unitId && expansion.tableId === tableId) expansion.filled.push(...cells.map((cell) => ({ row: cell.row, column, formula: cell.formula })))
      if (cells.length) void this.commands.executeCommand(FILL_CALCULATED_COLUMN_COMMAND, { unitId, subUnitId: table.getSubunitId(), tableId, columnIndex: index, cells } satisfies FillParams)
    }
  }

  dispose(): void {
    this.disposed = true
    clearTimeout(this.recalcTimer)
    this.disposables.forEach((d) => d.dispose())
    this.disposables.length = 0
  }
}

/** Starts the controller (index.ts calls this once the grid is up). */
export function startTablesController(engine: { univer: Univer; univerAPI: FUniver }): TablesController {
  return new TablesController(engine.univer.__getInjector(), engine.univerAPI)
}
