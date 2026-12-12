/**
 * The what-if tools as operations on a workbook, with no user interface:
 * Goal Seek, data tables that stay live, scenarios, and the forecast sheet.
 * The dialogs (controller.ts) and `window.__whatif` call this; so do the tests,
 * against the headless engine.
 *
 * Three rules shape it:
 *  - trial values never reach the workbook: everything is calculated through
 *    the evaluator (evaluator.ts);
 *  - anything the user would call "a change" is one entry on Univer's undo
 *    stack, made of mutations that carry the workbook's `unitId`;
 *  - the values inside a data table are a cache of a calculation, so they are
 *    written with local-only mutations: no undo entry, no unsaved-changes mark.
 */
import type { FUniver, ICellData, ICommandInfo, IDisposable, IExecutionOptions, IMutationInfo, Injector, IObjectMatrixPrimitiveType, Nullable } from '@univerjs/presets'
import { CommandType, ICommandService, IUndoRedoService } from '@univerjs/presets'
import {
  IDefinedNamesService, SetFormulaCalculationNotificationMutation, SetFormulaCalculationStartMutation, SetTriggerFormulaCalculationStartMutation,
} from '@univerjs/engine-formula'
import { InsertSheetCommand, SetRangeValuesCommand, SetRangeValuesMutation, SetRangeValuesUndoMutationFactory } from '@univerjs/sheets'
import { readSpills } from '../functions/spills'
import {
  arrangeResults, DATA_TABLE_EDIT_MESSAGE, type DataTable, dataTableProblem, interiorOf, planTable, tableAt, touchesInterior,
} from './datatable'
import { createEvaluator, type Evaluator } from './evaluator'
import {
  buildForecastTable, detectTimeline, type ForecastOptions, forecastProblem, readSeries, type Series, type TimelineStep,
} from './forecast'
import { goalSeek, type GoalSeekOptions, goalSeekProblem, type GoalSeekResult } from './goalseek'
import {
  cellName, cellOfValue, type CellRange, type CellRef, type CellValue, quoteSheetName, type RangeRef, type SheetInfo, valueOfCell,
} from './refs'
import {
  buildFlatSummary, buildSummary, changingCells, mergeScenarios, type ScenarioDraft, scenarioProblem, scenarioValue, type SummaryCell,
  type SummaryStyle,
} from './scenarios'
import type { ScratchEngine } from './scratch'
import { type ReportChart, scenarioChartBlock } from '../risk/reports'
import { type Scenario, scenarioBroken, shiftState, type StructureChange, type WhatIfState } from './state'
import {
  SET_DATA_TABLES_MUTATION, SET_SCENARIOS_MUTATION, type SetDataTablesParams, type SetScenariosParams, type WhatIfStore,
} from './store'
import { connectScratchEngine } from './worker'

/** Why a scenario whose changing cell was deleted cannot be used. */
const brokenScenarioMessage = (name: string) =>
  `Scenario "${name}" refers to a deleted cell (#REF!): a row or column holding one of its changing cells was deleted. Edit the scenario's changing cells or delete it.`

/** A problem the user can fix (a bad reference, a missing formula): shown as is, never logged as a failure. */
export class WhatIfError extends Error {}

export interface TableProgress {
  unitId: string
  done: number
  total: number
  /** False once the run has ended, whether it finished or was superseded. */
  running: boolean
}

export interface WhatIfHooks {
  onTableProgress?: (progress: TableProgress) => void
  /** An edit was refused because it would change part of a data table. */
  onBlockedEdit?: (message: string) => void
}

export interface GoalSeekSetup {
  setCell: CellRef
  toValue: number
  changingCell: CellRef
}

export interface ForecastRequest {
  source: RangeRef
  options: ForecastOptions
}

export interface ForecastPreview {
  series: Series
  step: TimelineStep | null
  isDate: boolean
}

type CellMatrix = IObjectMatrixPrimitiveType<Nullable<ICellData>>

/** Delay before recalculating data tables after a change, so a burst of edits costs one run. */
const TABLE_DEBOUNCE_MS = 120
const CALCULATION_TIMEOUT_MS = 60_000

const STRUCTURE_MUTATIONS: Record<string, { kind: 'insert' | 'remove' | 'move'; axis: 'row' | 'column' }> = {
  'sheet.mutation.insert-row': { kind: 'insert', axis: 'row' },
  'sheet.mutation.insert-col': { kind: 'insert', axis: 'column' },
  'sheet.mutation.remove-rows': { kind: 'remove', axis: 'row' },
  'sheet.mutation.remove-col': { kind: 'remove', axis: 'column' },
  'sheet.mutation.move-rows': { kind: 'move', axis: 'row' },
  'sheet.mutation.move-columns': { kind: 'move', axis: 'column' },
}

/** Commands that write cell contents into the current selection (or a given range). */
const CONTENT_COMMANDS = new Set([
  'sheet.command.set-range-values',
  'sheet.command.clear-selection-content',
  'sheet.command.clear-selection-all',
  'sheet.command.delete-range-move-left',
  'sheet.command.delete-range-move-up',
  'sheet.command.insert-range-move-right',
  'sheet.command.insert-range-move-down',
  'sheet.command.paste',
  'sheet.command.paste-value',
  'sheet.command.paste-format',
  'sheet.command.paste-col-width',
  'sheet.command.paste-besides-border',
  'sheet.command.cut',
  'sheet.command.auto-fill',
  'sheet.command.refill',
  'sheet.command.move-range',
])
const CLEAR_COMMANDS = new Set(['sheet.command.clear-selection-content', 'sheet.command.clear-selection-all'])

const SUMMARY_STYLES: Record<SummaryStyle, ICellData['s']> = {
  title: { bl: 1, fs: 12 },
  heading: { bl: 1, bg: { rgb: '#DDEBF7' } },
  section: { bl: 1 },
  label: {},
  changed: { bg: { rgb: '#D9D9D9' } },
  note: { it: 1, cl: { rgb: '#595959' } },
}

function newId(prefix: string): string {
  return `${prefix}-${Date.now().toString(36)}${Math.random().toString(36).slice(2, 8)}`
}

function sameValue(a: CellValue, b: CellValue): boolean {
  return a === b || (typeof a === 'number' && typeof b === 'number' && Number.isNaN(a) && Number.isNaN(b))
}

/** Whether a number format shows dates. Quoted text, colours and escapes are not format codes. */
export function isDatePattern(pattern: string | null | undefined): boolean {
  if (!pattern) return false
  return /[yd]|mmm/i.test(pattern.replace(/"[^"]*"|\[[^\]]*\]|\\./g, '')) && !/general/i.test(pattern)
}

function bounds(matrix: Record<string, Record<string, unknown>> | undefined): CellRange | null {
  if (!matrix) return null
  let startRow = Infinity
  let endRow = -Infinity
  let startColumn = Infinity
  let endColumn = -Infinity
  for (const rowKey in matrix) {
    const row = Number(rowKey)
    if (!Number.isInteger(row)) return null
    startRow = Math.min(startRow, row)
    endRow = Math.max(endRow, row)
    for (const columnKey in matrix[rowKey]) {
      const column = Number(columnKey)
      startColumn = Math.min(startColumn, column)
      endColumn = Math.max(endColumn, column)
    }
  }
  return Number.isFinite(startRow) && Number.isFinite(startColumn) ? { startRow, endRow, startColumn, endColumn } : null
}

const contains = (outer: CellRange, inner: CellRange) => outer.startRow <= inner.startRow && outer.endRow >= inner.endRow
  && outer.startColumn <= inner.startColumn && outer.endColumn >= inner.endColumn

export class WhatIfService {
  private readonly injector: Injector
  private readonly commands: ICommandService
  private readonly undoRedo: IUndoRedoService
  private readonly disposables: IDisposable[] = []
  private engine: ScratchEngine | null = null
  private disposed = false

  /** Pending data-table recalculation per workbook. */
  private readonly timers = new Map<string, ReturnType<typeof setTimeout>>()
  /** Bumped whenever a workbook's tables must be recalculated; a run that sees a newer number stops. */
  private readonly generations = new Map<string, number>()
  private readonly running = new Map<string, Promise<void>>()
  /** Set while this service writes table results, so its own writes are not mistaken for edits. */
  private writing = false
  /** Workbooks whose next formula result is the echo of a table write, and when that was asked for. */
  private readonly echoes = new Map<string, number>()
  /** When an edit that will start a recalculation was last seen, until that recalculation starts. */
  private awaitingCalculation = 0
  private calculating = false
  /** State before a removal, so undoing the removal brings back exactly what was lost. */
  private memory: Array<{ unitId: string; key: string; before: WhatIfState; after: string; tablesOnly: boolean }> = []

  constructor(private readonly api: FUniver, readonly store: WhatIfStore, private readonly hooks: WhatIfHooks = {}) {
    this.injector = (api as unknown as { _injector: Injector })._injector
    this.commands = this.injector.get(ICommandService)
    this.undoRedo = this.injector.get(IUndoRedoService)

    this.disposables.push(
      this.commands.onCommandExecuted((command, options) => this.onCommand(command, options)),
      api.addEvent(api.Event.BeforeCommandExecute, (event) => {
        if (this.guard(event.id, event.params)) event.cancel = true
      }),
    )
    const unsubscribe = store.subscribe((event) => {
      if (event.type === 'unloaded') this.drop(event.unitId)
      else if (event.type !== 'scenarios') this.scheduleTables(event.unitId)
    })
    this.disposables.push({ dispose: unsubscribe })
    // Tables of a workbook that was open before this service started.
    const open = api.getActiveWorkbook()?.getId()
    if (open && store.hasTables(open)) this.scheduleTables(open)
  }

  dispose(): void {
    this.disposed = true
    for (const timer of this.timers.values()) clearTimeout(timer)
    this.timers.clear()
    for (const unitId of this.generations.keys()) this.generations.set(unitId, Infinity)
    this.disposables.forEach((d) => d.dispose())
    this.disposables.length = 0
    this.memory = []
  }

  private drop(unitId: string): void {
    clearTimeout(this.timers.get(unitId))
    this.timers.delete(unitId)
    // Any run in flight for the closed workbook sees a newer generation and stops.
    this.generations.set(unitId, (this.generations.get(unitId) ?? 0) + 1)
    this.echoes.delete(unitId)
    this.memory = this.memory.filter((entry) => entry.unitId !== unitId)
    this.hooks.onTableProgress?.({ unitId, done: 0, total: 0, running: false })
  }

  // ------------------------------------------------------------- workbook access

  /** Id of the workbook in view. Tools act on it at the moment they are used. */
  activeUnitId(): string {
    const id = this.api.getActiveWorkbook()?.getId()
    if (!id) throw new WhatIfError('No workbook is open.')
    return id
  }

  private workbook(unitId: string) {
    const workbook = this.api.getWorkbook(unitId)
    if (!workbook) throw new WhatIfError('The workbook is no longer open.')
    return workbook
  }

  private sheet(unitId: string, sheetId: string) {
    const sheet = this.workbook(unitId).getWorkbook().getSheetBySheetId(sheetId)
    if (!sheet) throw new WhatIfError('The sheet no longer exists.')
    return sheet
  }

  sheets(unitId = this.activeUnitId()): SheetInfo[] {
    return this.workbook(unitId).getWorkbook().getSheets().map((sheet) => ({ id: sheet.getSheetId(), name: sheet.getName() }))
  }

  activeSheetId(unitId = this.activeUnitId()): string {
    return this.workbook(unitId).getActiveSheet().getSheetId()
  }

  /** The stored cell, at full precision (the facade's getters round to what the grid displays). */
  private raw(unitId: string, cell: CellRef): Nullable<ICellData> {
    return this.sheet(unitId, cell.sheetId).getCellRaw(cell.row, cell.column)
  }

  valueOf(unitId: string, cell: CellRef): CellValue {
    const stored = valueOfCell(this.raw(unitId, cell))
    if (stored !== null) return stored
    // A cell a dynamic array spills into holds nothing itself.
    return valueOfCell(readSpills(this.api, unitId)[cell.sheetId]?.cells[cell.row]?.[cell.column])
  }

  hasFormula(unitId: string, cell: CellRef): boolean {
    const stored = this.raw(unitId, cell)
    return !!(stored?.f || stored?.si)
  }

  formatOf(unitId: string, cell: CellRef): string | null {
    const styles = this.workbook(unitId).getWorkbook().getStyles()
    return styles.getStyleByCell(this.raw(unitId, cell))?.n?.pattern ?? null
  }

  /** `$B$5`, or the cell's defined name when it has one. */
  labelOf(unitId: string, cell: CellRef): string {
    const sheetName = this.sheets(unitId).find((sheet) => sheet.id === cell.sheetId)?.name ?? ''
    const absolute = cellName(cell, true)
    const targets = new Set([`${sheetName}!${absolute}`, `${quoteSheetName(sheetName)}!${absolute}`].map((text) => text.toLowerCase()))
    const names = this.injector.get(IDefinedNamesService).getDefinedNameMap(unitId) ?? {}
    for (const item of Object.values(names)) {
      if (item && targets.has(item.formulaOrRefString.replace(/^=/, '').toLowerCase())) return item.name
    }
    return absolute
  }

  private inSheet(unitId: string, range: RangeRef): boolean {
    const sheet = this.sheet(unitId, range.sheetId)
    return range.endRow < sheet.getRowCount() && range.endColumn < sheet.getColumnCount()
  }

  // ------------------------------------------------------------------ evaluator

  /** The evaluator for a workbook: what cells would be under other inputs, without changing anything. */
  evaluator(unitId = this.activeUnitId()): Evaluator {
    this.engine ??= connectScratchEngine(this.injector)
    return createEvaluator(this.engine, unitId)
  }

  /**
   * Resolves once pending edits have been calculated, so an evaluation starts from settled values.
   * The pause lets edits made just before the call reach the formula worker first.
   *
   * Univer's own "wait for results" call waits half a second to see whether a calculation is about
   * to start, which is far too slow to sit in front of every Goal Seek. So this service keeps track
   * itself (see `trackCalculation`) and only falls back to that call when something is in flight.
   */
  async settled(): Promise<void> {
    // A message round trip rather than a timer: browsers slow timers to once a second in background tabs.
    await new Promise<void>((resolve) => {
      const channel = new MessageChannel()
      channel.port1.onmessage = () => {
        channel.port1.close()
        resolve()
      }
      channel.port2.postMessage(null)
    })
    if (!this.calculating && Date.now() - this.awaitingCalculation > 2000) return
    try {
      await this.api.getFormula().onCalculationResultApplied(CALCULATION_TIMEOUT_MS)
    } catch {
      // A calculation that never finishes is the engine's problem to report; evaluate with what there is.
    }
  }

  // ------------------------------------------------------------------ undo stack

  private mutation<T extends object>(id: string, params: T): IMutationInfo<T> {
    return { id, params }
  }

  /** Runs mutations as one undoable step. */
  private commit(unitId: string, redoMutations: IMutationInfo[], undoMutations: IMutationInfo[]): void {
    for (const { id, params } of redoMutations) this.commands.syncExecuteCommand(id, params)
    this.undoRedo.pushUndoRedo({ unitID: unitId, undoMutations, redoMutations })
  }

  // ------------------------------------------------------------------ Goal Seek

  /** Checks a Goal Seek request. Returns the changing cell's present value, or throws what is wrong with it. */
  async checkGoalSeek(setup: GoalSeekSetup, unitId = this.activeUnitId()): Promise<number> {
    const { setCell, changingCell, toValue } = setup
    if (!Number.isFinite(toValue)) throw new WhatIfError('To value: enter a number.')
    const sheets = this.sheets(unitId)
    const name = (cell: CellRef) => `${cell.sheetId === setCell.sheetId ? '' : `${sheets.find((s) => s.id === cell.sheetId)?.name}!`}${cellName(cell)}`
    const current = this.valueOf(unitId, changingCell)
    const base = {
      setCellHasFormula: this.hasFormula(unitId, setCell),
      changingCellHasFormula: this.hasFormula(unitId, changingCell),
      changingCellValue: current,
      setCellName: cellName(setCell),
      changingCellName: name(changingCell),
    }
    // Only ask the engine about dependency when the cheap checks pass.
    let problem = goalSeekProblem({ ...base, depends: true })
    if (!problem) {
      await this.settled()
      const [depends] = await this.evaluator(unitId).dependsOn([changingCell], [setCell])
      problem = goalSeekProblem({ ...base, depends })
    }
    if (problem) throw new WhatIfError(problem)
    return typeof current === 'number' ? current : 0
  }

  /** Searches for the value. Nothing in the workbook changes; `applyGoalSeek` keeps the answer. */
  async goalSeek(setup: GoalSeekSetup, options: GoalSeekOptions = {}, unitId = this.activeUnitId()): Promise<GoalSeekResult> {
    const startValue = await this.checkGoalSeek(setup, unitId)
    return goalSeek(this.evaluator(unitId), { ...setup, startValue }, options)
  }

  /** Writes the found value into the changing cell: one undoable edit. */
  applyGoalSeek(changingCell: CellRef, value: number, unitId = this.activeUnitId()): boolean {
    return this.commands.syncExecuteCommand(SetRangeValuesCommand.id, {
      unitId,
      subUnitId: changingCell.sheetId,
      range: { startRow: changingCell.row, endRow: changingCell.row, startColumn: changingCell.column, endColumn: changingCell.column },
      value: { v: value },
    })
  }

  // ---------------------------------------------------------------- data tables

  dataTables(sheetId?: string, unitId = this.activeUnitId()): DataTable[] {
    return this.store.tables(unitId, sheetId ?? this.activeSheetId(unitId))
  }

  /** A matrix that empties the contents of a range but keeps its formatting. */
  private clearing(range: CellRange): CellMatrix {
    const matrix: CellMatrix = {}
    for (let row = range.startRow; row <= range.endRow; row++) {
      const cells: Record<number, ICellData> = (matrix[row] = {})
      for (let column = range.startColumn; column <= range.endColumn; column++) cells[column] = { v: null, f: null, si: null, p: null }
    }
    return matrix
  }

  /**
   * Turns a range into a data table. The interior is emptied and then filled by calculation;
   * the whole thing is one undo step. Throws a `WhatIfError` when the table is not valid.
   */
  createDataTable(sheetId: string, table: Omit<DataTable, 'id'>, unitId = this.activeUnitId()): DataTable {
    const existing = this.store.tables(unitId, sheetId)
    const problem = dataTableProblem(sheetId, table, existing)
    if (problem) throw new WhatIfError(problem)
    if (!this.inSheet(unitId, { sheetId, ...table.range })) throw new WhatIfError('The table range is outside the sheet.')
    for (const input of [table.rowInput, table.columnInput]) {
      if (input && !this.inSheet(unitId, { sheetId: input.sheetId, startRow: input.row, endRow: input.row, startColumn: input.column, endColumn: input.column })) {
        throw new WhatIfError('Input cell reference is not valid.')
      }
    }
    const created: DataTable = { id: newId('table'), ...table }
    const clear = { unitId, subUnitId: sheetId, cellValue: this.clearing(interiorOf(table.range)) }
    const restore = this.injector.invoke(SetRangeValuesUndoMutationFactory, clear)
    this.commit(unitId, [
      this.mutation(SetRangeValuesMutation.id, clear),
      this.mutation<SetDataTablesParams>(SET_DATA_TABLES_MUTATION, { unitId, subUnitId: sheetId, tables: [...existing, created] }),
    ], [
      this.mutation<SetDataTablesParams>(SET_DATA_TABLES_MUTATION, { unitId, subUnitId: sheetId, tables: existing }),
      this.mutation(SetRangeValuesMutation.id, restore),
    ])
    return created
  }

  /** Removes data tables and empties `clear` (by default their interiors): one undo step. */
  removeDataTables(sheetId: string, ids: string[], unitId = this.activeUnitId(), clear?: CellRange): boolean {
    const existing = this.store.tables(unitId, sheetId)
    const removed = existing.filter((table) => ids.includes(table.id))
    if (!removed.length) return false
    const cellValue: CellMatrix = clear ? this.clearing(clear) : {}
    if (!clear) for (const table of removed) Object.assign(cellValue, this.clearing(interiorOf(table.range)))
    const empty = { unitId, subUnitId: sheetId, cellValue }
    const restore = this.injector.invoke(SetRangeValuesUndoMutationFactory, empty)
    this.commit(unitId, [
      this.mutation<SetDataTablesParams>(SET_DATA_TABLES_MUTATION, { unitId, subUnitId: sheetId, tables: existing.filter((table) => !ids.includes(table.id)) }),
      this.mutation(SetRangeValuesMutation.id, empty),
    ], [
      this.mutation(SetRangeValuesMutation.id, restore),
      this.mutation<SetDataTablesParams>(SET_DATA_TABLES_MUTATION, { unitId, subUnitId: sheetId, tables: existing }),
    ])
    return true
  }

  /** Recalculates the workbook's data tables soon. Calls made close together are served by one run. */
  scheduleTables(unitId: string, delay = TABLE_DEBOUNCE_MS): void {
    if (this.disposed) return
    this.generations.set(unitId, (this.generations.get(unitId) ?? 0) + 1)
    clearTimeout(this.timers.get(unitId))
    this.timers.set(unitId, setTimeout(() => {
      this.timers.delete(unitId)
      const previous = this.running.get(unitId) ?? Promise.resolve()
      // One run at a time per workbook; the superseded one stops at its next chunk.
      const run = previous.then(() => this.recalculateTables(unitId)).catch((error) => {
        if (!(error instanceof WhatIfError)) console.warn('[what-if] data table calculation failed', error)
      }).finally(() => {
        if (this.running.get(unitId) === run) this.running.delete(unitId)
      })
      this.running.set(unitId, run)
    }, delay))
  }

  /** Resolves when no data-table calculation is pending or running for the workbook. */
  async tablesSettled(unitId = this.activeUnitId()): Promise<void> {
    for (;;) {
      if (this.timers.has(unitId)) await new Promise((resolve) => setTimeout(resolve, TABLE_DEBOUNCE_MS))
      else if (this.running.has(unitId)) await this.running.get(unitId)
      else return
    }
  }

  private async recalculateTables(unitId: string): Promise<void> {
    const generation = this.generations.get(unitId) ?? 0
    const stale = () => this.disposed || this.generations.get(unitId) !== generation
    if (stale() || !this.store.hasTables(unitId) || !this.api.getWorkbook(unitId)) return
    await this.settled()
    if (stale()) return

    const tables = Object.entries(this.store.get(unitId).tables).flatMap(([sheetId, list]) => list.map((table) => ({ sheetId, table })))
    const plans = tables.flatMap(({ sheetId, table }) => {
      const sheet = this.workbook(unitId).getWorkbook().getSheetBySheetId(sheetId)
      if (!sheet) return []
      return [{ sheetId, table, plan: planTable(sheetId, table, (row, column) => valueOfCell(sheet.getCellRaw(row, column))) }]
    })
    const total = plans.reduce((sum, { plan }) => sum + plan.cases.length, 0)
    let finished = 0
    const report = (done: number, running: boolean) => this.hooks.onTableProgress?.({ unitId, done, total, running })
    const evaluator = this.evaluator(unitId)
    try {
      report(0, true)
      for (const { sheetId, table, plan } of plans) {
        const { values, cancelled } = await evaluator.evaluateBatch(plan.inputs, plan.cases, plan.targets, {
          isCancelled: stale,
          onProgress: (done) => report(finished + done, true),
        })
        if (cancelled || stale()) return
        finished += plan.cases.length
        this.writeInterior(unitId, sheetId, table, arrangeResults(table, plan, values))
      }
    } finally {
      report(finished, false)
    }
  }

  /** Stores calculated values in a table's interior. Only cells whose value changed are written. */
  private writeInterior(unitId: string, sheetId: string, table: DataTable, grid: Array<Array<CellValue | undefined>>): void {
    const sheet = this.workbook(unitId).getWorkbook().getSheetBySheetId(sheetId)
    // The table may have been deleted, or its sheet removed, while the values were being calculated.
    if (!sheet || !this.store.tables(unitId, sheetId).some((other) => other.id === table.id)) return
    const interior = interiorOf(table.range)
    const cellValue: CellMatrix = {}
    let changed = false
    grid.forEach((line, r) => line.forEach((value, c) => {
      if (value === undefined) return
      const row = interior.startRow + r
      const column = interior.startColumn + c
      const current = sheet.getCellRaw(row, column)
      if (sameValue(valueOfCell(current), value) && !current?.f && !current?.si) return
      ;(cellValue[row] ??= {})[column] = { ...cellOfValue(value), f: null, si: null }
      changed = true
    }))
    if (!changed) return
    this.writing = true
    try {
      this.commands.syncExecuteCommand(SetRangeValuesMutation.id, { unitId, subUnitId: sheetId, cellValue }, { onlyLocal: true })
    } finally {
      this.writing = false
    }
    // Local-only writes do not make formulas recalculate, so anything reading the table is told explicitly.
    this.echoes.set(unitId, Date.now())
    this.commands.syncExecuteCommand(SetTriggerFormulaCalculationStartMutation.id, {
      dirtyRanges: [{ unitId, sheetId, range: interior }],
    }, { onlyLocal: true })
  }

  /**
   * Decides whether a command may run. Returns true to refuse it: it would overwrite part of a
   * data table. Deleting a whole table's interior is turned into removing the table.
   */
  private guard(id: string, params: unknown): boolean {
    if (!CONTENT_COMMANDS.has(id)) return false
    const workbook = this.api.getActiveWorkbook()
    if (!workbook) return false
    const p = (params ?? {}) as {
      unitId?: string; subUnitId?: string; range?: CellRange; value?: unknown
      toRange?: CellRange; fromRange?: CellRange; selectionRange?: CellRange; targetRange?: CellRange
    }
    const unitId = p.unitId ?? workbook.getId()
    if (!this.store.hasTables(unitId)) return false
    const sheetId = p.subUnitId ?? workbook.getActiveSheet().getSheetId()
    const tables = this.store.tables(unitId, sheetId)
    if (!tables.length) return false

    let ranges: CellRange[] = []
    if (id === 'sheet.command.move-range') ranges = [p.fromRange, p.toRange].filter((r): r is CellRange => !!r)
    else if (p.range) ranges = [p.range]
    else if (id === 'sheet.command.set-range-values' && p.value && typeof p.value === 'object' && !Array.isArray(p.value) && !('v' in p.value) && !('f' in p.value)) {
      const box = bounds(p.value as Record<string, Record<string, unknown>>)
      if (box) ranges = [box]
    }
    if (p.selectionRange) ranges.push(p.selectionRange)
    if (p.targetRange) ranges.push(p.targetRange)
    if (!ranges.length) {
      if (workbook.getId() !== unitId || workbook.getActiveSheet().getSheetId() !== sheetId) return false
      ranges = (workbook.getActiveSheet().getSelection()?.getActiveRangeList() ?? []).map((range) => range.getRange())
    }
    const hit = ranges.filter((range) => touchesInterior(tables, range))
    if (!hit.length) return false

    if (CLEAR_COMMANDS.has(id) && ranges.length === 1) {
      const touched = tables.filter((table) => touchesInterior([table], ranges[0]))
      if (touched.every((table) => contains(ranges[0], interiorOf(table.range)))) {
        // Excel's way of deleting a data table: select all of its results and press Delete.
        queueMicrotask(() => this.removeDataTables(sheetId, touched.map((table) => table.id), unitId, ranges[0]))
        return true
      }
    }
    this.hooks.onBlockedEdit?.(DATA_TABLE_EDIT_MESSAGE)
    return true
  }

  /** The data table whose results include this cell, if any. */
  tableAt(cell: CellRef, unitId = this.activeUnitId()): DataTable | null {
    return tableAt(this.store.tables(unitId, cell.sheetId), cell.row, cell.column)
  }

  // ----------------------------------------------------------- following edits

  /** Notes edits that will be followed by a recalculation, and when recalculations start and finish. */
  private trackCalculation(command: ICommandInfo, options?: IExecutionOptions): void {
    if (command.id === SetFormulaCalculationStartMutation.id) {
      this.awaitingCalculation = 0
      this.calculating = true
    } else if (command.id === SetFormulaCalculationNotificationMutation.id) {
      // The notification that carries a final state (rather than progress) ends the run.
      if ((command.params as { functionsExecutedState?: unknown } | undefined)?.functionsExecutedState !== undefined) this.calculating = false
    } else if (command.id === SetTriggerFormulaCalculationStartMutation.id || (command.id.startsWith('sheet.mutation.') && !options?.onlyLocal)) {
      this.awaitingCalculation = Date.now()
    }
  }

  private onCommand(command: ICommandInfo, options?: IExecutionOptions): void {
    if (command.type !== CommandType.MUTATION) return
    this.trackCalculation(command, options)
    if (this.writing) return
    const params = command.params as { unitId?: string; subUnitId?: string } | undefined
    const unitId = params?.unitId
    if (!unitId || !command.id.startsWith('sheet.mutation.')) return

    // Remote changes arrive with their own resource mutations (collaboration): nothing to recompute.
    if (!options?.onlyLocal && !(options as { fromCollab?: boolean } | undefined)?.fromCollab) this.followStructure(unitId, command)
    if (!this.store.hasTables(unitId)) return
    if (options?.onlyLocal) {
      // Of the local-only mutations, only freshly applied formula results change what a table should show.
      if (!(options as { applyFormulaCalculationResult?: boolean }).applyFormulaCalculationResult) return
      const asked = this.echoes.get(unitId)
      if (asked !== undefined) {
        // This is the recalculation this service asked for after writing a table: nothing new to react to.
        this.echoes.delete(unitId)
        if (Date.now() - asked < 5000 && !this.timers.has(unitId)) return
      }
    }
    this.scheduleTables(unitId)
  }

  private followStructure(unitId: string, command: ICommandInfo): void {
    const state = this.store.get(unitId)
    const params = command.params as {
      subUnitId?: string; range?: CellRange; sourceRange?: CellRange; targetRange?: CellRange; sheet?: { id?: string }
    }
    if (command.id === 'sheet.mutation.insert-sheet') {
      // Undoing a sheet deletion: bring back what the sheet had.
      this.recall(unitId, `sheet:${params.sheet?.id}`)
      return
    }
    let change: StructureChange | null = null
    const sheetId = params.subUnitId
    if (!sheetId) return
    if (command.id === 'sheet.mutation.remove-sheet') change = { kind: 'remove-sheet', sheetId }
    const structure = STRUCTURE_MUTATIONS[command.id]
    if (structure) {
      const { kind, axis } = structure
      const span = (range: CellRange) => (axis === 'row' ? [range.startRow, range.endRow] : [range.startColumn, range.endColumn])
      if (kind === 'move' && params.sourceRange && params.targetRange) {
        const [from, last] = span(params.sourceRange)
        change = { kind, axis, sheetId, at: from, count: last - from + 1, to: span(params.targetRange)[0] }
      } else if (kind !== 'move' && params.range) {
        const [from, last] = span(params.range)
        change = { kind, axis, sheetId, at: from, count: last - from + 1 }
      }
    }
    if (!change) return
    const key = change.kind === 'remove-sheet' ? `sheet:${sheetId}` : `${sheetId}:${change.axis}:${change.at}:${change.count}`
    if (change.kind === 'insert' && this.recall(unitId, key)) return
    // Scenarios follow inserts and removals through the command interceptor (WhatIfStore), in the same undo step.
    const tablesOnly = change.kind === 'insert' || change.kind === 'remove'
    const next = shiftState(state, change, { scenarios: !tablesOnly })
    if (next === state) return
    if (change.kind === 'remove' || change.kind === 'remove-sheet') {
      this.memory.push({ unitId, key, before: state, after: JSON.stringify(tablesOnly ? next.tables : next), tablesOnly })
      if (this.memory.length > 100) this.memory.shift()
    }
    this.replaceState(unitId, state, next)
  }

  /** If the latest remembered removal with this key left the state as it is now, restores the state from before it. */
  private recall(unitId: string, key: string): boolean {
    for (let i = this.memory.length - 1; i >= 0; i--) {
      const entry = this.memory[i]
      if (entry.unitId !== unitId || entry.key !== key) continue
      const current = this.store.get(unitId)
      if (entry.after !== JSON.stringify(entry.tablesOnly ? current.tables : current)) return false
      this.memory.splice(i, 1)
      this.replaceState(unitId, current, entry.tablesOnly ? { ...current, tables: entry.before.tables } : entry.before)
      return true
    }
    return false
  }

  /**
   * Applies a state that follows from another edit. Plain mutations, no undo entry of their own:
   * undoing the edit fires its inverse, which lands here again.
   */
  private replaceState(unitId: string, from: WhatIfState, to: WhatIfState): void {
    for (const sheetId of new Set([...Object.keys(from.tables), ...Object.keys(to.tables)])) {
      if (JSON.stringify(from.tables[sheetId] ?? []) === JSON.stringify(to.tables[sheetId] ?? [])) continue
      this.commands.syncExecuteCommand(SET_DATA_TABLES_MUTATION, { unitId, subUnitId: sheetId, tables: to.tables[sheetId] ?? [] } satisfies SetDataTablesParams)
    }
    for (const sheetId of new Set([...Object.keys(from.scenarios), ...Object.keys(to.scenarios)])) {
      if (JSON.stringify(from.scenarios[sheetId] ?? []) === JSON.stringify(to.scenarios[sheetId] ?? [])) continue
      this.commands.syncExecuteCommand(SET_SCENARIOS_MUTATION, { unitId, subUnitId: sheetId, scenarios: to.scenarios[sheetId] ?? [] } satisfies SetScenariosParams)
    }
  }

  // ------------------------------------------------------------------ scenarios

  scenarios(sheetId?: string, unitId = this.activeUnitId()): Scenario[] {
    return this.store.scenarios(unitId, sheetId ?? this.activeSheetId(unitId))
  }

  private setScenarios(unitId: string, sheetId: string, next: Scenario[]): void {
    const previous = this.store.scenarios(unitId, sheetId)
    this.commit(
      unitId,
      [this.mutation<SetScenariosParams>(SET_SCENARIOS_MUTATION, { unitId, subUnitId: sheetId, scenarios: next })],
      [this.mutation<SetScenariosParams>(SET_SCENARIOS_MUTATION, { unitId, subUnitId: sheetId, scenarios: previous })],
    )
  }

  /** Adds a scenario, or replaces the one with `id`. Throws a `WhatIfError` when the draft is not valid. */
  saveScenario(sheetId: string, draft: ScenarioDraft, id?: string, unitId = this.activeUnitId()): Scenario {
    const existing = this.store.scenarios(unitId, sheetId)
    const problem = scenarioProblem(draft, existing, id)
    if (problem) throw new WhatIfError(problem)
    const sheet = this.sheet(unitId, sheetId)
    if (draft.cells.some((cell) => cell.row >= sheet.getRowCount() || cell.column >= sheet.getColumnCount())) {
      throw new WhatIfError('A changing cell is outside the sheet.')
    }
    const now = Date.now()
    const old = existing.find((scenario) => scenario.id === id)
    const saved: Scenario = {
      id: old?.id ?? newId('scenario'),
      name: draft.name.trim(),
      comment: draft.comment,
      cells: draft.cells.map(({ row, column, value }) => ({ row, column, value })),
      createdAt: old?.createdAt ?? now,
      modifiedAt: now,
    }
    this.setScenarios(unitId, sheetId, old ? existing.map((scenario) => (scenario === old ? saved : scenario)) : [...existing, saved])
    return saved
  }

  deleteScenario(sheetId: string, id: string, unitId = this.activeUnitId()): boolean {
    const existing = this.store.scenarios(unitId, sheetId)
    if (!existing.some((scenario) => scenario.id === id)) return false
    this.setScenarios(unitId, sheetId, existing.filter((scenario) => scenario.id !== id))
    return true
  }

  /** Puts a scenario's values into its changing cells: one undoable edit. */
  showScenario(sheetId: string, id: string, unitId = this.activeUnitId()): boolean {
    const scenario = this.store.scenarios(unitId, sheetId).find((item) => item.id === id)
    if (!scenario) return false
    if (scenarioBroken(scenario)) throw new WhatIfError(brokenScenarioMessage(scenario.name))
    const value: Record<number, Record<number, ICellData>> = {}
    for (const cell of scenario.cells) (value[cell.row] ??= {})[cell.column] = cellOfValue(cell.value)
    // The range is only what the command needs to run without a selection; the matrix says which cells change.
    return this.commands.syncExecuteCommand(SetRangeValuesCommand.id, { unitId, subUnitId: sheetId, range: bounds(value) ?? undefined, value })
  }

  /** Copies the scenarios of another sheet onto this one. Returns how many were added. */
  mergeScenarios(sheetId: string, fromSheetId: string, unitId = this.activeUnitId()): number {
    const source = this.store.scenarios(unitId, fromSheetId)
    if (!source.length) throw new WhatIfError('That sheet has no scenarios to merge.')
    const sourceName = this.sheets(unitId).find((sheet) => sheet.id === fromSheetId)?.name ?? 'merged'
    const existing = this.store.scenarios(unitId, sheetId)
    this.setScenarios(unitId, sheetId, mergeScenarios(existing, source, sourceName, () => newId('scenario'), Date.now()))
    return source.length
  }

  /**
   * Creates the "Scenario Summary" sheet. Result cells are evaluated under every scenario through
   * the evaluator, so the live sheet is never switched to a scenario to produce the report.
   */
  async scenarioSummary(sheetId: string, resultCells: CellRef[], kind: 'summary' | 'flat' = 'summary', unitId = this.activeUnitId()): Promise<string> {
    return (await this.compareScenarios(sheetId, resultCells, { kind }, unitId)).sheetId
  }

  /**
   * Scenario comparison: the summary (or flat) report for some or all scenarios and, with
   * `chart`, a block of chart data under it and the chart to draw over it (a clustered bar
   * chart of the result cells by scenario; drawn by the controller, which has the chart UI).
   */
  async compareScenarios(
    sheetId: string,
    resultCells: CellRef[],
    options: { kind?: 'summary' | 'flat'; scenarioIds?: string[]; chart?: boolean } = {},
    unitId = this.activeUnitId(),
  ): Promise<{ sheetId: string; charts: ReportChart[]; values: CellValue[][] }> {
    const kind = options.kind ?? 'summary'
    const all = this.store.scenarios(unitId, sheetId)
    if (!all.length) throw new WhatIfError('There are no scenarios on this sheet. Add one first.')
    const scenarios = options.scenarioIds ? all.filter((scenario) => options.scenarioIds!.includes(scenario.id)) : all
    if (!scenarios.length) throw new WhatIfError('Pick at least one scenario to compare.')
    if (options.chart && !resultCells.length) throw new WhatIfError('Result cells: the chart needs at least one result cell.')
    const broken = scenarios.find(scenarioBroken)
    if (broken) throw new WhatIfError(brokenScenarioMessage(broken.name))
    const cells = changingCells(scenarios).map((cell) => ({ sheetId, ...cell }))
    await this.settled()
    const { values, cancelled } = await this.evaluator(unitId).evaluateBatch(
      cells,
      scenarios.map((scenario) => cells.map((cell) => scenarioValue(scenario, cell.row, cell.column))),
      resultCells,
    )
    if (cancelled) throw new WhatIfError('The calculation was stopped.')
    const sheets = this.sheets(unitId)
    const label = (cell: CellRef) => {
      const text = this.labelOf(unitId, cell)
      // Result cells on other sheets say which sheet, unless a defined name already does.
      return cell.sheetId === sheetId || !text.startsWith('$') ? text : `${quoteSheetName(sheets.find((s) => s.id === cell.sheetId)?.name ?? '')}!${text}`
    }
    const input = {
      scenarios,
      changing: cells.map((cell) => ({ row: cell.row, column: cell.column, label: label(cell), current: this.valueOf(unitId, cell), format: this.formatOf(unitId, cell) })),
      results: resultCells.map((cell, i) => ({
        label: label(cell), current: this.valueOf(unitId, cell), values: values.map((row) => row[i]), format: this.formatOf(unitId, cell),
      })),
    }
    const layout = kind === 'flat' ? buildFlatSummary(input) : buildSummary(input)
    const charts: ReportChart[] = []
    if (options.chart) {
      const top = layout.reduce((max, cell) => Math.max(max, cell.row), 0) + 2
      const block = scenarioChartBlock(top, scenarios.map((scenario) => scenario.name), input.results)
      for (const cell of block.cells) layout.push({ row: cell.row, column: cell.column, value: cell.value, ...(cell.header ? { style: 'heading' as const } : {}), ...(cell.format ? { format: cell.format } : {}) })
      charts.push(block.chart)
    }
    const widths = kind === 'flat' ? [140, 140, 110] : [24, 110, 130, 110, ...scenarios.map(() => 110)]
    const id = this.insertSheet(unitId, kind === 'flat' ? 'Scenario PivotTable' : 'Scenario Summary', summaryCells(layout), widths)
    return { sheetId: id, charts, values }
  }

  /** Adds a sheet with the given contents as one undoable step, and returns its id. */
  private insertSheet(unitId: string, baseName: string, cellData: CellMatrix, widths: number[]): string {
    const names = new Set(this.sheets(unitId).map((sheet) => sheet.name.toLowerCase()))
    let name = baseName
    for (let n = 2; names.has(name.toLowerCase()); n++) name = `${baseName} ${n}`
    const id = newId('sheet')
    let rows = 0
    let columns = 0
    for (const rowKey in cellData) {
      rows = Math.max(rows, Number(rowKey) + 1)
      for (const columnKey in cellData[rowKey]) columns = Math.max(columns, Number(columnKey) + 1)
    }
    const columnData: Record<number, { w: number }> = {}
    widths.forEach((w, i) => { columnData[i] = { w } })
    const done = this.commands.syncExecuteCommand(InsertSheetCommand.id, {
      unitId,
      index: this.sheets(unitId).length,
      sheet: { id, name, cellData, columnData, rowCount: Math.max(rows + 50, 100), columnCount: Math.max(columns + 6, 20) },
    })
    if (!done) throw new WhatIfError('The sheet could not be created.')
    return id
  }

  // ------------------------------------------------------------- forecast sheet

  /** Reads the series in a selection, for the dialog to describe before anything is created. */
  previewForecast(source: RangeRef, unitId = this.activeUnitId()): ForecastPreview {
    const sheet = this.sheet(unitId, source.sheetId)
    const styles = this.workbook(unitId).getWorkbook().getStyles()
    const grid: CellValue[][] = []
    for (let row = source.startRow; row <= Math.min(source.endRow, sheet.getRowCount() - 1); row++) {
      const line: CellValue[] = []
      for (let column = source.startColumn; column <= Math.min(source.endColumn, sheet.getColumnCount() - 1); column++) line.push(this.valueOf(unitId, { sheetId: source.sheetId, row, column }))
      grid.push(line)
    }
    // A line counts as dates when most of its numbers are formatted as dates.
    const vertical = grid[0]?.length === 2
    const dated = [0, 1].map((line) => {
      let dates = 0
      let numbers = 0
      const length = vertical ? grid.length : grid[0]?.length ?? 0
      for (let i = 0; i < length; i++) {
        const row = source.startRow + (vertical ? i : line)
        const column = source.startColumn + (vertical ? line : i)
        const cell = sheet.getCellRaw(row, column)
        if (typeof valueOfCell(cell) !== 'number') continue
        numbers++
        if (isDatePattern(styles.getStyleByCell(cell)?.n?.pattern)) dates++
      }
      return numbers > 0 && dates * 2 > numbers
    }) as [boolean, boolean]
    let series: Series
    try {
      series = readSeries(grid, dated)
    } catch (error) {
      throw new WhatIfError(error instanceof Error ? error.message : String(error))
    }
    const isDate = dated[0] || dated[1]
    return { series, step: detectTimeline(series.timeline, isDate), isDate }
  }

  /**
   * Creates the forecast sheet: the history followed by future dates with FORECAST formulas, so
   * the forecast recalculates when the table is edited. Returns where the table is.
   */
  createForecast({ source, options }: ForecastRequest, unitId = this.activeUnitId()): { sheetId: string; range: CellRange } {
    const { series, step, isDate } = this.previewForecast(source, unitId)
    const problem = forecastProblem(series, step, options)
    if (problem || !step) throw new WhatIfError(problem ?? 'The timeline has no consistent step.')
    const table = buildForecastTable(series, step, options)

    // The new table shows dates and values the way the source does.
    const sheet = this.sheet(unitId, source.sheetId)
    const styles = this.workbook(unitId).getWorkbook().getStyles()
    const vertical = source.endColumn - source.startColumn === 1 && source.endRow > source.startRow
    const patternOf = (line: number): string | null => {
      const length = vertical ? source.endRow - source.startRow + 1 : source.endColumn - source.startColumn + 1
      for (let i = length - 1; i >= 0; i--) {
        const cell = sheet.getCellRaw(source.startRow + (vertical ? i : line), source.startColumn + (vertical ? line : i))
        if (typeof valueOfCell(cell) === 'number') return styles.getStyleByCell(cell)?.n?.pattern ?? null
      }
      return null
    }
    const patterns = [patternOf(0), patternOf(1)]
    const timelineFirst = isDatePattern(patterns[0]) || !isDatePattern(patterns[1])
    const timePattern = (timelineFirst ? patterns[0] : patterns[1]) ?? (isDate ? 'yyyy-mm-dd' : null)
    const valuePattern = timelineFirst ? patterns[1] : patterns[0]

    const cellData: CellMatrix = {}
    table.rows.forEach((line, r) => {
      const cells: Record<number, ICellData> = (cellData[r] = {})
      line.forEach((cell, c) => {
        if (cell.f === undefined && (cell.v === undefined || cell.v === null)) return
        const pattern = c === 0 ? timePattern : valuePattern
        const style = r === 0 ? { bl: 1 } : pattern ? { n: { pattern } } : undefined
        cells[c] = { ...(cell.f !== undefined ? { f: cell.f } : cellOfValue(cell.v ?? null)), ...(style ? { s: style } : {}) }
      })
    })
    const widths = table.headers.map((_, i) => (i === 0 ? 110 : i < 3 ? 130 : 210))
    const sheetId = this.insertSheet(unitId, 'Forecast', cellData, widths)
    return { sheetId, range: { startRow: 0, endRow: table.rows.length - 1, startColumn: 0, endColumn: table.headers.length - 1 } }
  }
}

/** Summary layout as sheet cells. */
function summaryCells(layout: SummaryCell[]): CellMatrix {
  const cellData: CellMatrix = {}
  for (const { row, column, value, style, format } of layout) {
    const s = { ...(style ? SUMMARY_STYLES[style] as object : {}), ...(format ? { n: { pattern: format } } : {}) }
    ;(cellData[row] ??= {})[column] = { ...cellOfValue(value), ...(Object.keys(s).length ? { s } : {}) }
  }
  return cellData
}
