/**
 * One open table viewer's connection to the database: it owns the index table for
 * the current sort and filter, hands out pages of rows and remembers the ones it
 * has already fetched.
 */
import type { Connection, Engine } from '../db/engine'
import { ident, type Sql, sql } from '../db/sql'
import type { CellScalar, Column, Filter } from '../model'
import {
  allRowsSql, type ColumnStats, distinctSql, EMPTY_VIEW, indexSql, isPlain, pageSql, readStats, statsSql, type ViewSpec,
} from './queries'

export const PAGE_SIZE = 200
/** Pages kept in memory: 60 pages of 200 rows is 12,000 rows, whatever the table's size. */
const MAX_PAGES = 60
/** A column with at most this many different values gets a pick list in its filter. */
export const PICK_LIST_LIMIT = 500

export interface ViewerSource {
  unitId: string
  title: string
  /** A physical table (it must have row ids, so not a view). */
  relation: Sql
  columns: Column[]
  /** Filters that are part of the source itself, e.g. the cell a drill-down started from. */
  baseFilters: Filter[]
  /** Rows in the relation, before any filter. */
  totalRows: number
  /** Shown under the title, e.g. the query the rows came from. */
  note?: string
  /** Called when the viewer lets go of the source (drops a temporary result table). */
  release?: () => void
}

let sessionSeq = 0

export class ViewSession {
  private readonly indexName = `__view_${++sessionSeq}`
  private readonly pages = new Map<number, CellScalar[][]>()
  private readonly loading = new Map<number, Promise<CellScalar[][]>>()
  private hasIndex = false
  /** Bumped whenever the view changes, so answers to old requests are ignored. */
  private generation = 0
  private spec: ViewSpec = EMPTY_VIEW
  /** The view the index table was built for, once it is built. */
  private applied: ViewSpec | null = null
  rowCount: number

  constructor(private readonly engine: Engine, private readonly connection: Connection, readonly source: ViewerSource) {
    this.rowCount = source.totalRows
  }

  private get index(): Sql | null {
    return this.hasIndex ? ident(this.indexName) : null
  }

  /** Applies a sort, filters and search. Resolves to the number of rows in view. */
  async setView(spec: ViewSpec): Promise<number> {
    const generation = ++this.generation
    this.spec = spec
    this.pages.clear()
    this.loading.clear()
    const { source } = this
    if (isPlain(spec, source.baseFilters)) {
      if (this.hasIndex) await this.dropIndex()
      this.rowCount = source.totalRows
      return this.rowCount
    }
    await this.engine.exec(indexSql(ident(this.indexName), source.relation, source.columns, spec, source.baseFilters), this.connection)
    this.hasIndex = true
    this.applied = spec
    const count = await this.engine.count(ident(this.indexName), this.connection)
    if (generation === this.generation) this.rowCount = count
    return count
  }

  /** A page already in memory, or undefined. */
  peek(page: number): CellScalar[][] | undefined {
    return this.pages.get(page)
  }

  /** Fetches a page (once). Resolves to null when the view changed in the meantime. */
  load(page: number): Promise<CellScalar[][] | null> {
    const cached = this.pages.get(page)
    if (cached) return Promise.resolve(cached)
    const generation = this.generation
    let request = this.loading.get(page)
    if (!request) {
      request = this.engine
        .query(pageSql(this.source.relation, this.source.columns, this.index, page * PAGE_SIZE, PAGE_SIZE), this.connection)
        .then((result) => result.rows)
      this.loading.set(page, request)
    }
    return request.then((rows) => {
      if (generation !== this.generation) return null
      this.loading.delete(page)
      this.pages.set(page, rows)
      // Forget the pages fetched longest ago; a Map keeps insertion order.
      while (this.pages.size > MAX_PAGES) this.pages.delete(this.pages.keys().next().value as number)
      return rows
    }, (error: unknown) => {
      this.loading.delete(page)
      throw error
    })
  }

  /** Statistics of one column over the rows a view shows (the current view unless another is given). */
  async stats(column: string, spec: ViewSpec = this.spec): Promise<ColumnStats> {
    // The index holds the rows of the applied view only; another view is computed from its filters.
    const index = this.applied === spec ? this.index : null
    const result = await this.engine.query(statsSql(this.source.relation, this.source.columns, column, spec, this.source.baseFilters, index), this.connection)
    return readStats(result.rows[0] ?? [])
  }

  /** Distinct values for a pick list; `complete` is false when there are too many to list. */
  async distinct(column: string): Promise<{ values: Array<{ value: CellScalar; count: number }>; complete: boolean }> {
    const result = await this.engine.query(distinctSql(this.source.relation, this.source.columns, column, PICK_LIST_LIMIT), this.connection)
    const complete = result.rows.length <= PICK_LIST_LIMIT
    return { values: result.rows.slice(0, PICK_LIST_LIMIT).map((row) => ({ value: row[0], count: Number(row[1]) })), complete }
  }

  /** The rows in view, in order, as a statement (for export and copy to sheet). */
  rowsSql(limit?: number): Sql {
    return allRowsSql(this.source.relation, this.source.columns, this.index, limit)
  }

  private async dropIndex(): Promise<void> {
    this.hasIndex = false
    this.applied = null
    await this.engine.exec(sql`DROP TABLE IF EXISTS ${ident(this.indexName)}`, this.connection).catch(() => {})
  }

  async dispose(): Promise<void> {
    this.generation++
    this.pages.clear()
    this.loading.clear()
    if (this.hasIndex) await this.dropIndex()
    this.source.release?.()
  }
}
