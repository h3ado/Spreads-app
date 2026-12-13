/**
 * One open data sheet's connection to its rows: the index table for the current
 * sort/filter/search, pages of rows fetched by key and kept in a small cache, and
 * the questions the grid asks (selection statistics, filter value lists).
 * Works on any `Database` (the app's DuckDB worker, or the blocking build in tests).
 */
import type { QueryResult } from '../data/db/rows'
import { ident, type Sql, sql } from '../data/db/sql'
import type { CellScalar } from '../data/model'
import { type DataSheetView, isPlainView } from './model'
import {
  allColumns, countSql, distinctSql, indexSql, pageSql, readSelectionStats, ridsSql, selectionStatsSql, type SelectionStats, type SheetSource, viewRowsSql,
} from './queries'

export interface Database {
  query(statement: Sql): Promise<QueryResult>
}

/** Rows per page: one round trip covers a few screens. */
export const PAGE_ROWS = 500
/** Pages kept: 40 × 500 = 20,000 rows, whatever the table's size. */
const MAX_PAGES = 40
export const PICK_LIST_LIMIT = 1000

export interface PageRow {
  /** Row id in storage order. */
  rid: number
  values: CellScalar[]
}

let seq = 0

export class SheetSession {
  private readonly indexName = `__bigsheet_view_${++seq}`
  private readonly pages = new Map<number, PageRow[]>()
  private readonly loading = new Map<number, Promise<PageRow[] | null>>()
  private hasIndex = false
  private generation = 0
  rowCount: number
  view: DataSheetView | null = null

  constructor(private readonly db: Database, public source: SheetSource, private totalRows: number) {
    this.rowCount = totalRows
  }

  get index(): Sql | null {
    return this.hasIndex ? ident(this.indexName) : null
  }

  get total(): number {
    return this.totalRows
  }

  /** Points the session at new rows or columns (a re-import, a calculated column); the view is applied again. */
  async reset(source: SheetSource, totalRows: number): Promise<number> {
    this.source = source
    this.totalRows = totalRows
    const view = this.view
    this.view = null
    if (view) return this.setView(view)
    this.clearPages()
    this.rowCount = totalRows
    return totalRows
  }

  private clearPages(): void {
    this.generation++
    this.pages.clear()
    this.loading.clear()
  }

  /** Applies sort, filters and search. Resolves to the number of rows in view. */
  async setView(view: DataSheetView): Promise<number> {
    const same = this.view && JSON.stringify([this.view.sort, this.view.filters, this.view.search]) === JSON.stringify([view.sort, view.filters, view.search])
    this.view = view
    if (same) return this.rowCount
    this.clearPages()
    const generation = this.generation
    if (isPlainView(view)) {
      if (this.hasIndex) await this.dropIndex()
      if (generation === this.generation) this.rowCount = this.totalRows
      return this.totalRows
    }
    await this.db.query(indexSql(ident(this.indexName), this.source, view))
    this.hasIndex = true
    const result = await this.db.query(countSql(ident(this.indexName)))
    const count = Number(result.rows[0]?.[0] ?? 0)
    if (generation === this.generation) this.rowCount = count
    return count
  }

  /** The row at a display position, when its page is in memory. */
  peek(position: number): PageRow | undefined {
    return this.pages.get(Math.floor(position / PAGE_ROWS))?.[position % PAGE_ROWS]
  }

  hasPage(page: number): boolean {
    return this.pages.has(page)
  }

  /** Fetches a page once. Resolves to null when the view changed meanwhile. */
  load(page: number): Promise<PageRow[] | null> {
    const cached = this.pages.get(page)
    if (cached) return Promise.resolve(cached)
    let request = this.loading.get(page)
    if (request) return request
    const generation = this.generation
    request = this.db.query(pageSql(this.source, this.index, page * PAGE_ROWS, PAGE_ROWS)).then((result) => {
      if (generation !== this.generation) return null
      const rows = result.rows.map((row) => ({ rid: Number(row[0]), values: row.slice(1) }))
      this.loading.delete(page)
      this.pages.set(page, rows)
      while (this.pages.size > MAX_PAGES) this.pages.delete(this.pages.keys().next().value as number)
      return rows
    }, (error: unknown) => {
      this.loading.delete(page)
      throw error
    })
    this.loading.set(page, request)
    return request
  }

  /** Sum/count/min/max of display rows `start`…`end` in the given columns. */
  async stats(start: number, end: number, columns: string[]): Promise<SelectionStats> {
    if (!columns.length || end < start) return { count: 0, numbers: 0, sum: 0, min: null, max: null }
    const result = await this.db.query(selectionStatsSql(this.source, this.index, start, end, columns))
    return readSelectionStats(result.rows[0] ?? [])
  }

  /** Distinct values of a column (whole table), for a filter's pick list. */
  async distinct(column: string, find = ''): Promise<{ values: Array<{ value: CellScalar; count: number }>; complete: boolean }> {
    const result = await this.db.query(distinctSql(this.source, column, PICK_LIST_LIMIT, find))
    return { values: result.rows.slice(0, PICK_LIST_LIMIT).map((row) => ({ value: row[0], count: Number(row[1]) })), complete: result.rows.length <= PICK_LIST_LIMIT }
  }

  /** Display rows as a statement, for copying and extracting. */
  rowsSql(start: number, count: number, columns?: string[]): Sql {
    return viewRowsSql(this.source, this.index, start, count, columns)
  }

  /** Row ids of display positions (plain views need no query). */
  async rids(start: number, count: number): Promise<number[]> {
    if (!this.index) return Array.from({ length: Math.max(0, Math.min(count, this.rowCount - start)) }, (_, i) => start + i)
    const result = await this.db.query(ridsSql(this.index, start, count))
    return result.rows.map((row) => Number(row[0]))
  }

  columns() {
    return allColumns(this.source)
  }

  private async dropIndex(): Promise<void> {
    this.hasIndex = false
    await this.db.query(sql`DROP TABLE IF EXISTS ${ident(this.indexName)}`).catch(() => undefined)
  }

  async dispose(): Promise<void> {
    this.clearPages()
    if (this.hasIndex) await this.dropIndex()
  }
}
