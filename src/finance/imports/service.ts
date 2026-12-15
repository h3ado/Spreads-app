/**
 * Bank imports in the running app (lazy chunk): importing a file as a data table plus a query
 * with clean-up steps loaded onto a sheet (or into a data table), the "Category Rules" table,
 * learning rules, reconciliation sheets and the duplicate review. Everything the workbook gets
 * goes through Univer mutations (undoable, saved, shared in collaboration); the file itself is
 * read in the browser and never sent anywhere.
 */
import type { FUniver, ICellData, IDisposable, IMutationInfo, Injector, IStyleData, IWorksheetData, Workbook } from '@univerjs/presets'
import { ICommandService, IUndoRedoService, IUniverInstanceService, mergeWorksheetSnapshotWithDefault, UniverInstanceType } from '@univerjs/presets'
import {
  InsertSheetMutation, InsertSheetUndoMutationFactory, type ISetRangeValuesMutationParams, SetRangeValuesMutation, SetRangeValuesUndoMutationFactory,
  SetWorksheetActiveOperation, SetWorksheetRowCountMutation,
} from '@univerjs/sheets'
import { ADD_TABLE_MUTATION, DELETE_TABLE_MUTATION, tableManager } from '../../connections/sheet'
import { loadDataController } from '../../data'
import type { CellScalar } from '../../data/model'
import { nameUndoEntry } from '../../history/undo/recorder'
import { type CategoryRule, RULE_HEADERS, RULE_MATCH_LABELS, rulesFromRows } from '../../query/bank-steps'
import { getQueryController } from '../../query/current'
import type { QueryController } from '../../query/controller'
import { newQueryId, type Query, uniqueQueryName } from '../../query/model'
import type { KeyedResourceStore } from '../../util/keyed-resource'
import { type DuplicateGroup, findDuplicates, type TxRow } from './duplicates'
import { MAX_FILE_BYTES, readBankFile, type ReadFile } from './parse'
import { BIG_FILE_ROWS, type ImportChoices, importName, importSteps, rawRows, RULES_SHEET, RULES_TABLE } from './plan'
import { presetById, type PresetId } from './presets'
import { type ColumnPick, dayOf, guessColumns, itemKeys, itemsFromRows, type ReconItem, type ReconResult, reconcile } from './reconcile'
import { type BankItem, BANK_MUTATION, type ImportRecord, importKey, type ReconRecord, type ReconSide, reconKey } from './store'

export interface LoadedRows {
  columns: string[]
  rows: CellScalar[][]
}

export interface ImportSummary {
  query: Query
  rows: number
  uncategorised: number | null
  error: string | null
}

const DATE_STYLE: IStyleData = { n: { pattern: 'yyyy-mm-dd' } }
const MONEY_STYLE: IStyleData = { n: { pattern: '#,##0.00;-#,##0.00' } }
const BOLD: IStyleData = { bl: 1 }
const TITLE: IStyleData = { bl: 1, fs: 14 }

let runs = 0

export class BankService {
  constructor(readonly api: FUniver, readonly store: KeyedResourceStore<BankItem>) {}

  get injector(): Injector {
    return (this.api as unknown as { _injector: Injector })._injector
  }

  unitId(): string | null {
    return this.api.getActiveWorkbook()?.getId() ?? null
  }

  queries(): QueryController {
    const controller = getQueryController()
    if (!controller) throw new Error('Queries are not available.')
    return controller
  }

  private workbook(unitId: string): Workbook | null {
    return this.injector.get(IUniverInstanceService).getUnit<Workbook>(unitId, UniverInstanceType.UNIVER_SHEET) ?? null
  }

  // ------------------------------------------------------------ reading a file

  async readFile(file: File, forced?: PresetId): Promise<{ text: string; read: ReadFile } | string> {
    if (file.size > MAX_FILE_BYTES) return `"${file.name}" is larger than ${MAX_FILE_BYTES / 1024 / 1024} MB.`
    const text = await file.text()
    const read = readBankFile(text, forced)
    return typeof read === 'string' ? read : { text, read }
  }

  // ------------------------------------------------------------ imports

  imports(): Array<{ record: ImportRecord; query: Query }> {
    const unitId = this.unitId()
    if (!unitId) return []
    const queries = this.queries()
    return this.store.list(unitId)
      .map(([, item]) => item)
      .filter((item): item is ImportRecord => item.kind === 'import')
      .map((record) => ({ record, query: queries.get(record.queryId) }))
      .filter((x): x is { record: ImportRecord; query: Query } => !!x.query)
  }

  /**
   * Imports a file: the raw rows become a data table, a query with the clean-up steps reads it
   * and loads the result (a table on a new sheet, or a data table for big files). One undo group.
   */
  async importFile(fileName: string, read: ReadFile, choices: ImportChoices, destination: 'sheet' | 'duckdb'): Promise<ImportSummary> {
    const unitId = this.unitId()
    if (!unitId) throw new Error('No workbook is open.')
    const queries = this.queries()
    const undo = this.injector.get(IUndoRedoService)
    let group: IDisposable | null = null
    try {
      group = undo.beginUndoRedoGroup(unitId, `bank-import-${++runs}`, 'append')
    } catch {
      group = null
    }
    try {
      if (choices.categorise) this.ensureRulesTable(unitId)
      const data = await loadDataController()
      const name = importName(fileName, choices)
      const slug = name.replace(/^Bank – /, '').toLowerCase().replace(/[^a-z0-9]+/g, '_').replace(/^_+|_+$/g, '').slice(0, 40) || 'statement'
      const raw = await data.importRows(rawRows(read.detection), { name: `bank_raw_${slug}`, label: fileName.slice(0, 200) })
      const steps = importSteps(read.detection.headers, choices)
      const queryName = uniqueQueryName(name, queries.list().map((q) => q.name))
      let target: Query['destination']
      if (destination === 'duckdb') {
        const taken = data.tables(unitId).map((t) => t.table.name)
        let table = `bank_${slug}`
        for (let n = 2; taken.includes(table); n++) table = `bank_${slug}_${n}`
        target = { kind: 'duckdb', table }
      } else {
        const sheetId = queries.newSheet(queryName.replace(/^Bank – /, ''))
        if (!sheetId) throw new Error('Could not add a sheet for the result.')
        target = { kind: 'sheet', sheetId, row: 0, column: 0, table: true }
      }
      const query: Query = { id: newQueryId(), name: queryName, source: { kind: 'data-table', tableId: raw.id }, steps, destination: target }
      const error = await queries.closeAndLoad(query, { interactive: false })
      const record: ImportRecord = { kind: 'import', queryId: query.id, preset: choices.preset, account: choices.account.trim(), fileName: fileName.slice(0, 260), importedAt: new Date().toISOString() }
      this.store.set(unitId, importKey(query.id), record, { label: `Import bank file ${fileName}` })
      const saved = queries.get(query.id) ?? query
      const uncategorised = error ? null : await this.uncategorised(saved)
      return { query: saved, rows: saved.rowCount ?? 0, uncategorised, error }
    } finally {
      group?.dispose()
    }
  }

  /** The import's result rows (as the query loads them), up to `limit`. */
  async loadedRows(query: Query, limit = 200_000): Promise<LoadedRows> {
    const preview = await this.queries().preview(query, query.steps.length - 1, { limit })
    if (preview.error) throw new Error(preview.error)
    return { columns: preview.columns.map((c) => c.name), rows: preview.rows }
  }

  async uncategorised(query: Query): Promise<number | null> {
    if (!query.steps.some((s) => s.type === 'categorise')) return null
    try {
      const { columns, rows } = await this.loadedRows(query)
      const at = columns.indexOf('Category')
      return at < 0 ? null : rows.filter((r) => r[at] === null || r[at] === '').length
    } catch {
      return null
    }
  }

  /** Refreshes every import whose query categorises with the rules table. */
  async refreshCategorised(): Promise<void> {
    const queries = this.queries()
    for (const { query } of this.imports()) {
      if (query.steps.some((s) => s.type === 'categorise' && s.rulesTable?.toLowerCase() === RULES_TABLE.toLowerCase())) await queries.refresh(query.id, { sources: false })
    }
  }

  // ------------------------------------------------------------ the rules table

  rulesTable(unitId = this.unitId()): { tableId: string; sheetId: string; area: { row: number; column: number; rows: number; columns: number } } | null {
    return unitId ? this.queries().findSheetTable(unitId, RULES_TABLE) : null
  }

  /** The rules as the table holds them, with skipped rows. */
  rules(): ReturnType<typeof rulesFromRows> & { exists: boolean } {
    const unitId = this.unitId()
    const found = this.rulesTable(unitId)
    if (!unitId || !found) return { rules: [], problems: [], exists: false }
    const read = this.queries().readCells(unitId, found.sheetId, found.area)
    if (typeof read === 'string') return { rules: [], problems: [{ row: 0, message: read }], exists: true }
    return { ...rulesFromRows(read.rows), exists: true }
  }

  /** Makes the "Category Rules" sheet and table when there is none (one undo step). */
  ensureRulesTable(unitId: string): void {
    if (this.rulesTable(unitId)) return
    this.writeRules(unitId, [])
  }

  /** Adds rules below the existing ones (one undo step), then refreshes the imports. */
  async addRules(rules: CategoryRule[]): Promise<void> {
    const unitId = this.unitId()
    if (!unitId || !rules.length) return
    const found = this.rulesTable(unitId)
    let existing: unknown[][] = []
    if (found) {
      const read = this.queries().readCells(unitId, found.sheetId, found.area)
      if (typeof read !== 'string') existing = read.rows.slice(1).filter((r) => r.some((v) => v !== null && v !== ''))
    }
    const added = rules.map((r) => [RULE_MATCH_LABELS[r.match], r.pattern, r.min ?? null, r.max ?? null, r.category, r.priority ?? 10])
    this.writeRules(unitId, [...existing, ...added], `Add ${rules.length} category rule${rules.length === 1 ? '' : 's'}`)
    await this.refreshCategorised()
  }

  /** Writes the rules table (headings + rows) as one undo step, replacing the table with the same id. */
  private writeRules(unitId: string, rows: unknown[][], label = 'Add the Category Rules table'): void {
    const workbook = this.workbook(unitId)
    if (!workbook) return
    const found = this.rulesTable(unitId)
    const redo: IMutationInfo[] = []
    const undo: IMutationInfo[] = []
    const add = (r: IMutationInfo, u: IMutationInfo) => {
      redo.push(r)
      undo.unshift(u)
    }
    let sheetId = found?.sheetId ?? ''
    const row0 = found?.area.row ?? 0
    const col0 = found?.area.column ?? 0
    if (!found) {
      sheetId = `bank-rules-${Date.now().toString(36)}`
      const snapshot = mergeWorksheetSnapshotWithDefault({ id: sheetId, name: freeSheetName(workbook, RULES_SHEET), rowCount: 200, columnCount: 10, columnData: { 0: { w: 100 }, 1: { w: 220 }, 2: { w: 100 }, 3: { w: 100 }, 4: { w: 160 }, 5: { w: 70 } } } as Partial<IWorksheetData>)
      const params = { unitId, index: workbook.getSheets().length, sheet: snapshot }
      add({ id: InsertSheetMutation.id, params }, { id: 'sheet.mutation.remove-sheet', params: InsertSheetUndoMutationFactory(this.injector, params) })
    } else {
      const manager = tableManager(this.injector)
      const old = manager?.getTable(unitId, found.tableId)
      if (old) {
        const json = old.toJSON()
        add({ id: DELETE_TABLE_MUTATION, params: { unitId, subUnitId: sheetId, tableId: found.tableId } },
          { id: ADD_TABLE_MUTATION, params: { unitId, subUnitId: sheetId, tableId: found.tableId, name: json.name, range: json.range, options: json.options, header: json.columns?.map((c) => c.displayName ?? '') } })
      }
    }
    const body = rows.length ? rows : [[null, null, null, null, null, null]]
    const cells: Record<number, Record<number, ICellData | null>> = {}
    RULE_HEADERS.forEach((h, c) => ((cells[row0] ??= {})[col0 + c] = { v: h, t: 1, s: BOLD }))
    body.forEach((r, i) => {
      for (let c = 0; c < RULE_HEADERS.length; c++) {
        const v = r[c]
        ;(cells[row0 + 1 + i] ??= {})[col0 + c] = v === null || v === undefined || v === '' ? { v: null } : typeof v === 'number' ? { v, t: 2 } : { v: String(v), t: 1 }
      }
    })
    // Rows the old table had beyond the new end are cleared.
    if (found) for (let r = row0 + 1 + body.length; r < found.area.row + found.area.rows; r++) for (let c = 0; c < RULE_HEADERS.length; c++) (cells[r] ??= {})[col0 + c] = { v: null }
    const params: ISetRangeValuesMutationParams = { unitId, subUnitId: sheetId, cellValue: cells as ISetRangeValuesMutationParams['cellValue'] }
    const range = { startRow: row0, endRow: row0 + body.length, startColumn: col0, endColumn: col0 + RULE_HEADERS.length - 1 }
    const tableId = found?.tableId ?? `bank-rules-table-${Date.now().toString(36)}`
    this.apply(unitId, redo, undo, label, () => {
      // The cells' undo is computed once the sheet exists.
      const undoCells = this.injector.invoke((accessor) => SetRangeValuesUndoMutationFactory(accessor, params))
      return [
        [{ id: SetRangeValuesMutation.id, params }, { id: SetRangeValuesMutation.id, params: undoCells }],
        [{ id: ADD_TABLE_MUTATION, params: { unitId, subUnitId: sheetId, tableId, name: RULES_TABLE, range, header: [...RULE_HEADERS], options: { showAutoFilter: true } } }, { id: DELETE_TABLE_MUTATION, params: { unitId, subUnitId: sheetId, tableId } }],
      ]
    })
  }

  /**
   * Runs mutations as ONE undo step named `label`: `redo`/`undo` first, then the pairs `later`
   * builds (after the first ones ran, e.g. once a new sheet exists).
   */
  private apply(unitId: string, redo: IMutationInfo[], undo: IMutationInfo[], label: string, later?: () => Array<[IMutationInfo, IMutationInfo]>): void {
    const commands = this.injector.get(ICommandService)
    const run = (m: IMutationInfo) => {
      if (!commands.syncExecuteCommand(m.id, m.params)) throw new Error(`Could not change the workbook (${m.id}); is it protected?`)
    }
    redo.forEach(run)
    for (const [r, u] of later?.() ?? []) {
      run(r)
      redo.push(r)
      undo.unshift(u)
    }
    const item = { unitID: unitId, undoMutations: undo, redoMutations: redo }
    this.injector.get(IUndoRedoService).pushUndoRedo(item)
    nameUndoEntry(item, label)
  }

  // ------------------------------------------------------------ sides of a reconciliation

  /** Sheet tables of the workbook (for the ledger picker). */
  sheetTables(): Array<{ id: string; name: string; sheetId: string }> {
    const unitId = this.unitId()
    const workbook = unitId ? this.workbook(unitId) : null
    const manager = tableManager(this.injector)
    if (!unitId || !workbook || !manager) return []
    return workbook.getSheets().flatMap((sheet) => manager.getTablesBySubunitId(unitId, sheet.getSheetId()).map((t) => ({ id: t.getId(), name: t.getDisplayName(), sheetId: sheet.getSheetId() })))
  }

  /** Headings and data rows of one side. */
  async sideRows(side: ReconSide): Promise<LoadedRows> {
    const unitId = this.unitId()
    if (!unitId) throw new Error('No workbook is open.')
    if (side.kind === 'query') {
      const query = this.queries().get(side.queryId)
      if (!query) throw new Error('The import\'s query was deleted.')
      return this.loadedRows(query)
    }
    let sheetId: string
    let area: { row: number; column: number; rows: number; columns: number }
    if (side.kind === 'table') {
      const table = tableManager(this.injector)?.getTable(unitId, side.tableId)
      if (!table) throw new Error('The table was deleted.')
      const r = table.getRange()
      sheetId = table.getSubunitId()
      area = { row: r.startRow, column: r.startColumn, rows: r.endRow - r.startRow + 1, columns: r.endColumn - r.startColumn + 1 }
    } else {
      sheetId = side.sheetId
      area = side
    }
    const read = this.queries().readCells(unitId, sheetId, area)
    if (typeof read === 'string') throw new Error(read)
    return { columns: (read.rows[0] ?? []).map((v, i) => (v === null || v === '' ? `Column ${i + 1}` : String(v))), rows: read.rows.slice(1) }
  }

  sideLabel(side: ReconSide): string {
    if (side.kind === 'query') return this.queries().get(side.queryId)?.name ?? '(deleted import)'
    if (side.kind === 'table') return this.sheetTables().find((t) => t.id === side.tableId)?.name ?? '(deleted table)'
    const sheet = this.api.getActiveWorkbook()?.getSheetBySheetId(side.sheetId)
    return `${sheet?.getSheetName() ?? '(deleted sheet)'}!${columnLetters(side.column)}${side.row + 1}:${columnLetters(side.column + side.columns - 1)}${side.row + side.rows}`
  }

  /** A range typed as "Sheet!A1:D20" (or "A1:D20" on the active sheet). */
  parseRange(text: string): ReconSide | string {
    const workbook = this.api.getActiveWorkbook()
    if (!workbook) return 'No workbook is open.'
    const m = /^\s*(?:(?:'((?:[^']|'')+)'|([^!]+))!)?\$?([A-Z]{1,3})\$?(\d{1,7})\s*:\s*\$?([A-Z]{1,3})\$?(\d{1,7})\s*$/i.exec(text)
    if (!m) return 'Write the range as Sheet!A1:D20.'
    const sheetName = m[1]?.replace(/''/g, "'") ?? m[2]
    const sheet = sheetName ? workbook.getSheetByName(sheetName.trim()) : workbook.getActiveSheet()
    if (!sheet) return `There is no sheet "${sheetName}".`
    const c1 = columnNumber(m[3])
    const c2 = columnNumber(m[5])
    const r1 = Number(m[4]) - 1
    const r2 = Number(m[6]) - 1
    if (r2 <= r1) return 'The range needs a heading row and at least one row of data.'
    return { kind: 'range', sheetId: sheet.getSheetId(), row: r1, column: Math.min(c1, c2), rows: r2 - r1 + 1, columns: Math.abs(c2 - c1) + 1 }
  }

  reconRecords(): Array<{ id: string; record: ReconRecord }> {
    const unitId = this.unitId()
    return unitId ? this.store.list(unitId).filter((e): e is [string, ReconRecord] => e[1].kind === 'recon').map(([id, record]) => ({ id, record })) : []
  }

  /** Bank items from an import's rows (Date / Amount / Description / Reference / FITID columns). */
  bankItems(rows: LoadedRows): { items: ReconItem[]; skipped: number } {
    const at = (name: string) => rows.columns.findIndex((c) => c.toLowerCase() === name.toLowerCase())
    const pick: ColumnPick = { date: at('Date'), amount: at('Amount'), text: at('Description') >= 0 ? at('Description') : null, reference: at('Reference') >= 0 ? at('Reference') : null, id: at('FITID') >= 0 ? at('FITID') : null }
    if (pick.date < 0 || pick.amount < 0) {
      const guess = guessColumns(rows.columns)
      if (guess.date === undefined || guess.amount === undefined) throw new Error('The bank side needs Date and Amount columns.')
      return itemsFromRows(rows.rows, { date: guess.date, amount: guess.amount, text: guess.text ?? null, reference: guess.reference ?? null, id: guess.id ?? null })
    }
    return itemsFromRows(rows.rows, pick)
  }

  /**
   * Runs a reconciliation and writes its sheet, saving the record (and any change of decisions)
   * in the same undo step.
   */
  async reconcile(id: string, record: ReconRecord, label = 'Reconcile with ledger'): Promise<{ result: ReconResult; bank: LoadedRows; ledger: LoadedRows; skipped: { bank: number; ledger: number } }> {
    const unitId = this.unitId()
    if (!unitId) throw new Error('No workbook is open.')
    const bank = await this.sideRows(record.bank)
    const ledger = await this.sideRows(record.ledger)
    const bankItems = this.bankItems(bank)
    const ledgerItems = itemsFromRows(ledger.rows, { ...record.ledgerColumns, id: null })
    const result = reconcile(bankItems.items, ledgerItems.items, record.options, { matched: record.matched, separated: record.separated })
    this.writeRecon(unitId, id, record, result, label)
    return { result, bank, ledger, skipped: { bank: bankItems.skipped, ledger: ledgerItems.skipped } }
  }

  private writeRecon(unitId: string, id: string, record: ReconRecord, result: ReconResult, label: string): void {
    const workbook = this.workbook(unitId)
    if (!workbook) return
    const grid = reconGrid(record, result, this.sideLabel(record.bank), this.sideLabel(record.ledger))
    const columns = 9
    const redo: IMutationInfo[] = []
    const undo: IMutationInfo[] = []
    const add = (r: IMutationInfo, u: IMutationInfo) => {
      redo.push(r)
      undo.unshift(u)
    }
    const previous = record.output && workbook.getSheetBySheetId(record.output.sheetId) ? record.output : null
    const sheetId = previous?.sheetId ?? `bank-recon-${Date.now().toString(36)}`
    const needRows = grid.length + 20
    if (!previous) {
      const snapshot = mergeWorksheetSnapshotWithDefault({
        id: sheetId, name: freeSheetName(workbook, 'Reconciliation'), rowCount: Math.max(200, needRows), columnCount: 12,
        columnData: { 0: { w: 110 }, 1: { w: 240 }, 2: { w: 100 }, 3: { w: 110 }, 4: { w: 240 }, 5: { w: 100 }, 6: { w: 80 }, 7: { w: 70 }, 8: { w: 110 } },
      } as Partial<IWorksheetData>)
      const params = { unitId, index: workbook.getSheets().length, sheet: snapshot }
      add({ id: InsertSheetMutation.id, params }, { id: 'sheet.mutation.remove-sheet', params: InsertSheetUndoMutationFactory(this.injector, params) })
    } else {
      const sheet = workbook.getSheetBySheetId(sheetId)!
      const rowCount = sheet.getRowCount()
      if (needRows > rowCount) add({ id: SetWorksheetRowCountMutation.id, params: { unitId, subUnitId: sheetId, rowCount: needRows } }, { id: SetWorksheetRowCountMutation.id, params: { unitId, subUnitId: sheetId, rowCount } })
    }
    const cells: Record<number, Record<number, ICellData | null>> = {}
    grid.forEach((line, r) => line.forEach((cell, c) => {
      if (cell) (cells[r] ??= {})[c] = cell
    }))
    // Whatever the last run wrote beyond the new result is cleared.
    const oldRows = previous?.rows ?? 0
    for (let r = 0; r < Math.max(oldRows, grid.length); r++) for (let c = 0; c < columns; c++) if (!cells[r]?.[c]) (cells[r] ??= {})[c] = { v: null, s: null }
    const params: ISetRangeValuesMutationParams = { unitId, subUnitId: sheetId, cellValue: cells as ISetRangeValuesMutationParams['cellValue'] }
    const before = this.store.get(unitId, id)
    const saved: ReconRecord = { ...record, output: { sheetId, rows: grid.length, columns } }
    add({ id: BANK_MUTATION, params: { unitId, id, value: saved } }, { id: BANK_MUTATION, params: { unitId, id, value: before } })
    this.apply(unitId, redo, undo, label, () => {
      const undoCells = this.injector.invoke((accessor) => SetRangeValuesUndoMutationFactory(accessor, params))
      return [[{ id: SetRangeValuesMutation.id, params }, { id: SetRangeValuesMutation.id, params: undoCells }]]
    })
    this.injector.get(ICommandService).syncExecuteCommand(SetWorksheetActiveOperation.id, { unitId, subUnitId: sheetId })
  }

  newReconId(): string {
    return reconKey(`${Date.now().toString(36)}${Math.random().toString(36).slice(2, 6)}`)
  }

  // ------------------------------------------------------------ duplicates

  /** Likely duplicates across every import of the workbook, with where each row is. */
  async duplicates(): Promise<{ groups: DuplicateGroup[]; where: Map<string, { sheetId: string; row: number; column: number } | null> }> {
    const all: TxRow[] = []
    const where = new Map<string, { sheetId: string; row: number; column: number } | null>()
    for (const { record, query } of this.imports()) {
      let rows: LoadedRows
      try {
        rows = await this.loadedRows(query)
      } catch {
        continue
      }
      const at = (name: string) => rows.columns.findIndex((c) => c.toLowerCase() === name.toLowerCase())
      const [d, a, t, f, acc] = [at('Date'), at('Amount'), at('Description'), at('FITID'), at('Account')]
      if (d < 0 || a < 0) continue
      rows.rows.forEach((r, i) => {
        const day = dayOf(r[d])
        const amount = typeof r[a] === 'number' ? r[a] as number : null
        if (day === null || amount === null) return
        const account = (acc >= 0 && r[acc] ? String(r[acc]) : record.account) || presetById(record.preset).label
        all.push({ source: query.name, account, row: i, day, amount, description: t >= 0 ? String(r[t] ?? '') : '', ...(f >= 0 && r[f] ? { fitid: String(r[f]) } : {}) })
      })
      where.set(query.name, query.area ? { sheetId: query.area.sheetId, row: query.area.row + 1, column: query.area.column } : null)
    }
    return { groups: findDuplicates(all), where }
  }

  /** Selects a cell (Go to). */
  goTo(sheetId: string, row: number, column: number): void {
    const workbook = this.api.getActiveWorkbook()
    const sheet = workbook?.getSheetBySheetId(sheetId)
    if (!workbook || !sheet) return
    workbook.setActiveSheet(sheet)
    sheet.getRange(row, column).activate()
  }

  bigFile(read: ReadFile): boolean {
    return read.detection.rows.length > BIG_FILE_ROWS
  }
}

// ------------------------------------------------------------------ the reconciliation sheet

const iso = (day: number) => new Date(day * 86_400_000).toISOString().slice(0, 10)
const serial = (day: number) => day + 25569
const text = (v: string, s?: IStyleData): ICellData => ({ v, t: 1, ...(s ? { s } : {}) })
const num = (v: number, s?: IStyleData): ICellData => ({ v, t: 2, ...(s ? { s } : {}) })
const date = (day: number): ICellData => ({ v: serial(day), t: 2, s: DATE_STYLE })

/** The sheet's cells, top to bottom: title, summary, matched pairs, unmatched bank, unmatched ledger. */
export function reconGrid(record: ReconRecord, result: ReconResult, bankLabel: string, ledgerLabel: string): Array<Array<ICellData | null>> {
  const g: Array<Array<ICellData | null>> = []
  const line = (...cells: Array<ICellData | null>) => g.push(cells)
  const s = result.summary
  line(text('Bank reconciliation', TITLE))
  line(text(`Bank: ${bankLabel}`), null, null, text(`Ledger: ${ledgerLabel}`), null, null, text(`Dates within ±${record.options.windowDays} days${record.options.ledgerSign === -1 ? '; ledger signs reversed' : ''}`))
  line()
  line(text('Summary', BOLD))
  line(text('Bank items total'), null, num(s.bankTotal, MONEY_STYLE))
  line(text('Ledger items total'), null, num(s.ledgerTotal, MONEY_STYLE))
  line(text('Difference (bank − ledger)', BOLD), null, num(s.difference, { ...MONEY_STYLE, bl: 1 }))
  line(text(`Unmatched bank items (${result.unmatchedBank.length})`), null, num(s.unmatchedBankTotal, MONEY_STYLE))
  line(text(`Less unmatched ledger items (${result.unmatchedLedger.length})`), null, num(-s.unmatchedLedgerTotal, MONEY_STYLE))
  line(text('Unexplained difference', BOLD), null, num(s.unexplained, { ...MONEY_STYLE, bl: 1 }))
  line(text(`Matched pairs: ${result.matches.length}${result.matches.some((m) => m.ambiguous) ? ` (${result.matches.filter((m) => m.ambiguous).length} to review: another equally good match existed)` : ''}${result.staleDecisions ? `; ${result.staleDecisions} manual match(es) no longer apply` : ''}`))
  line()
  line(text(`Matched (${result.matches.length})`, BOLD))
  line(...['Bank date', 'Bank description', 'Bank amount', 'Ledger date', 'Ledger description', 'Ledger amount', 'Days apart', 'Score', 'How'].map((h) => text(h, BOLD)))
  for (const m of result.matches) {
    line(date(m.bank.day), text(m.bank.text), num(m.bank.amount, MONEY_STYLE), date(m.ledger.day), text(m.ledger.text || m.ledger.reference || ''), num(m.ledger.amount, MONEY_STYLE), num(m.days), num(m.score), text(m.manual ? 'Manual' : m.ambiguous ? 'Review' : 'Automatic'))
  }
  line()
  line(text(`Unmatched bank items (${result.unmatchedBank.length})`, BOLD))
  line(...['Date', 'Description', 'Amount', 'Row'].map((h) => text(h, BOLD)))
  for (const b of result.unmatchedBank) line(date(b.day), text(b.text), num(b.amount, MONEY_STYLE), num(b.row + 1))
  line()
  line(text(`Unmatched ledger items (${result.unmatchedLedger.length})`, BOLD))
  line(...['Date', 'Description', 'Amount', 'Row'].map((h) => text(h, BOLD)))
  for (const l of result.unmatchedLedger) line(date(l.day), text(l.text || l.reference || ''), num(l.amount, MONEY_STYLE), num(l.row + 1))
  return g
}

export { iso as isoDay, itemKeys }

function freeSheetName(workbook: Workbook, base: string): string {
  const taken = new Set(workbook.getSheets().map((s) => s.getName().toLowerCase()))
  let name = base
  for (let n = 2; taken.has(name.toLowerCase()); n++) name = `${base} ${n}`
  return name
}

function columnLetters(column: number): string {
  let out = ''
  for (let n = column + 1; n > 0; n = Math.floor((n - 1) / 26)) out = String.fromCharCode(65 + ((n - 1) % 26)) + out
  return out
}

function columnNumber(letters: string): number {
  let n = 0
  for (const ch of letters.toUpperCase()) n = n * 26 + (ch.charCodeAt(0) - 64)
  return n - 1
}
