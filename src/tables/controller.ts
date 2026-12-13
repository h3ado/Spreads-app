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
import { type CellLike, planCalculatedColumn, planNewRows } from './calculated'
import { postTableLayout } from './engine'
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
    for (const table of onSheet) {
      if (!table.hasHeader) continue
      const columns = [...table.columns]
      for (const [row, column, cell] of entries) {
        if (row !== table.range.startRow || column < table.range.startColumn || column > table.range.endColumn || !cell || cell.f) continue
        const text = cell.p ? String((cell.p as { body?: { dataStream?: string } }).body?.dataStream ?? '').replace(/\r?\n$/, '') : cell.v === undefined || cell.v === null ? '' : String(cell.v)
        const index = column - table.range.startColumn
        const old = columns[index]
        let name = text.trim()
        if (!name || name === old) continue
        // Names are unique in a table, as in Excel ("Sales2").
        const taken = new Set(columns.filter((_, i) => i !== index).map((item) => item.toLowerCase()))
        const base = name
        for (let n = 2; taken.has(name.toLowerCase()); n++) name = `${base}${n}`
        columns[index] = name
        const ids = { unitId, subUnitId, tableId: table.id, columnIndex: index }
        redos.push({ id: SET_COLUMN_MUTATION, params: { ...ids, displayName: name } })
        undos.push({ id: SET_COLUMN_MUTATION, params: { ...ids, displayName: old } })
        if (name !== text) {
          const fix: ISetRangeValuesMutationParams = { unitId, subUnitId, cellValue: { [row]: { [column]: { v: name, p: null } } } }
          redos.push({ id: SetRangeValuesMutation.id, params: fix })
        }
        const renames = this.rewriteFormulas(unitId, (formula, ctx) => renameColumnInFormula(formula, ctx, table.name, old, name))
        redos.push(...renames.redos)
        undos.push(...renames.undos)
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
