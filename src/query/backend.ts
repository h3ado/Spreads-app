/**
 * Where queries run: the workbook's DuckDB (src/data). The controller reaches the
 * database only through this interface, so tests can give it the Node build of
 * DuckDB instead of the browser's.
 */
import type { QueryResult } from '../data/db/rows'
import { createRangeTableSql, rangeTable } from '../data/db/range-table'
import { ident, type Sql } from '../data/db/sql'
import type { CellScalar, Column } from '../data/model'
import type { SourceRows } from './compile'

/** Query compiler helpers, loaded with the first query that reads a source (not at start-up). */
const compiler = () => import('./compile')

export interface QueryBackend {
  /** Runs a statement for a workbook. */
  query(unitId: string, statement: Sql): Promise<QueryResult>
  /** The rows of a DuckDB data table of the workbook, or why they cannot be read. */
  dataTable(unitId: string, tableId: string): Promise<SourceRows | string>
  /** The workbook's DuckDB data tables (starts the database when needed). */
  dataTables(unitId: string): Promise<Array<{ id: string; name: string }>>
  /** A data table's name, for labels. */
  dataTableName(unitId: string, tableId: string): string | null
  /** Makes a temporary table from cell values (row 0 is the header). Same `key`, same table (replaced). */
  cellsTable(unitId: string, key: string, rows: CellScalar[][], isDate: boolean[]): Promise<SourceRows>
  /** Writes a statement's rows into a DuckDB data table named `name`, replacing `replaceId` when given. */
  saveTable(unitId: string, name: string, statement: Sql, replaceId: string | null): Promise<{ id: string; rowCount: number }>
}

/** The parts of the data controller (src/data/controller.ts) used here. */
export interface DataControllerLike {
  db(): Promise<{
    query(statement: Sql, connection?: unknown): Promise<QueryResult>
    describe(relation: Sql, connection?: unknown): Promise<Column[]>
    fileName(extension: string): string
    registerText(name: string, text: string): Promise<void>
    dropFile(name: string): Promise<void>
    exec(statement: Sql, connection?: unknown): Promise<void>
  }>
  attach(unitId: string): Promise<{ connection: unknown; status: Map<string, { state: string; message?: string }>; ready: Promise<void> } | null>
  physical(unit: never, tableId: string): Sql
  table(tableId: string, unitId?: string | null): { id: string; name: string } | null
  tables(unitId?: string | null): Array<{ table: { id: string; name: string } }>
  exportCsv(unitId: string, rows: Sql): Promise<Uint8Array>
  importFile(file: File, options: { name?: string; replaceId?: string; format?: 'csv' }): Promise<{ id: string; name: string; rowCount: number }>
}

export function dataBackend(load: () => Promise<DataControllerLike>): QueryBackend {
  const names = new Map<string, string>()
  let seq = 0
  let controller: DataControllerLike | null = null
  const get = async () => (controller ??= await load())
  const unitOf = async (unitId: string) => {
    const unit = await (await get()).attach(unitId)
    if (!unit) throw new Error('The workbook was closed.')
    return unit
  }
  return {
    async query(unitId, statement) {
      const unit = await unitOf(unitId)
      return (await (await get()).db()).query(statement, unit.connection)
    },
    async dataTable(unitId, tableId) {
      const data = await get()
      const unit = await unitOf(unitId)
      await unit.ready
      const table = data.table(tableId, unitId)
      if (!table) return 'The data table it reads was deleted.'
      const status = unit.status.get(tableId)
      if (status?.state !== 'ready') return `The data of "${table.name}" is not loaded on this computer${status?.message ? ` (${status.message})` : ''}.`
      const physical = data.physical(unit as never, tableId)
      const columns = await (await data.db()).describe(physical, unit.connection)
      return { rows: (await compiler()).tableRows(physical), columns }
    },
    async dataTables(unitId) {
      return (await get()).tables(unitId).map(({ table }) => ({ id: table.id, name: table.name }))
    },
    dataTableName(unitId, tableId) {
      return controller?.table(tableId, unitId)?.name ?? null
    },
    async cellsTable(unitId, key, rows, isDate) {
      const data = await get()
      const engine = await data.db()
      const unit = await unitOf(unitId)
      let name = names.get(`${unitId}|${key}`)
      if (!name) {
        name = `__query_src_${++seq}`
        names.set(`${unitId}|${key}`, name)
      }
      const table = rangeTable(rows, isDate)
      const file = engine.fileName('csv')
      try {
        if (table.rowCount) await engine.registerText(file, table.csv)
        await engine.exec(createRangeTableSql(ident(name), table, file, true), unit.connection)
      } finally {
        await engine.dropFile(file)
      }
      return { rows: (await compiler()).tableRows(ident(name)), columns: table.columns }
    },
    async saveTable(unitId, name, statement, replaceId) {
      const data = await get()
      const csv = await data.exportCsv(unitId, statement)
      const file = new File([csv as BlobPart], `${name}.csv`, { type: 'text/csv' })
      const existing = replaceId ? data.table(replaceId, unitId) : null
      const loaded = await data.importFile(file, { name, replaceId: existing?.id, format: 'csv' })
      return { id: loaded.id, rowCount: loaded.rowCount }
    },
  }
}

