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
  allColumns, copyFromIndexSql, copyPageSql, countSql, distinctSql, indexSql, pageSql, sortedCopySql, readSelectionStats, ridsSql, selectionStatsSql, type SelectionStats, type SheetSource, viewRowsSql,
} from './queries'

export interface Database {
  query(statement: Sql): Promise<QueryResult>
}

/** Rows per page: one round trip covers a few screens. */
export const PAGE_ROWS = 500
/** Pages kept: 40 × 500 = 20,000 rows, whatever the table's size. */
const MAX_PAGES = 40
export const PICK_LIST_LIMIT = 1000

export interface SessionOptions {
  /**
   * Views of at most this many rows are copied, sorted, in one step (pages then read
   * straight from the copy). Larger views first get an index of row ids (quick to
   * build; pages join back to the table) and the copy is made in the background.
   */
  directCopyRows?: number
  /** Views with more cells than this keep the index only (memory). */
  maxCopyCells?: number
}

export interface PageRow {
  /** Row id in storage order. */
  rid: number
  values: CellScalar[]
}

let seq = 0

export class SheetSession {
  private readonly indexName = `__bigsheet_view_${++seq}`
  private readonly copyName = `__bigsheet_copy_${seq}`
  /** Which table answers pages: none (plain view), the index of row ids, or the sorted copy. */
  private mode: 'plain' | 'index' | 'copy' = 'plain'
  private readonly options: Required<SessionOptions>
  /** The background copy in progress, for tests. */
  copying: Promise<void> | null = null
  private copyStarter: (() => void) | null = null
  private readonly pages = new Map<number, PageRow[]>()
  private readonly loading = new Map<number, Promise<PageRow[] | null>>()
  private generation = 0
  rowCount: number
  view: DataSheetView | null = null

  constructor(private readonly db: Database, public source: SheetSource, private totalRows: number, options: SessionOptions = {}) {
    this.rowCount = totalRows
    this.options = { directCopyRows: options.directCopyRows ?? 2_000_000, maxCopyCells: options.maxCopyCells ?? 120_000_000 }
  }

  /** A table of the row ids in view (its own row ids are display positions), or null for a plain view. */
  get index(): Sql | null {
    if (this.mode === 'copy') return ident(this.copyName)
    return this.mode === 'index' ? ident(this.indexName) : null
  }

  /** How pages are read: 'plain', 'index' or 'copy'. */
  get pagingMode(): 'plain' | 'index' | 'copy' {
    return this.mode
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
    this.copyStarter = null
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
    let generation = this.generation
    if (isPlainView(view)) {
      await this.dropTables()
      if (generation === this.generation) this.settle(this.totalRows)
      return this.totalRows
    }
    const width = allColumns(this.source).length + 1
    if (this.totalRows <= this.options.directCopyRows) {
      await this.db.query(sortedCopySql(ident(this.copyName), this.source, view))
      await this.db.query(sql`DROP TABLE IF EXISTS ${ident(this.indexName)}`).catch(() => undefined)
      this.mode = 'copy'
      const count = Number((await this.db.query(countSql(ident(this.copyName)))).rows[0]?.[0] ?? 0)
      if (generation === this.generation) this.settle(count)
      return count
    }
    await this.db.query(indexSql(ident(this.indexName), this.source, view))
    this.mode = 'index'
    const count = Number((await this.db.query(countSql(ident(this.indexName)))).rows[0]?.[0] ?? 0)
    if (generation !== this.generation) return count
    this.settle(count)
    generation = this.generation
    if (count * width <= this.options.maxCopyCells) {
      // The copy waits until the first page was read (or a moment passed): the database works one
      // statement at a time, and the rows on screen come first.
      let start!: () => void
      const started = new Promise<void>((resolve) => {
        start = resolve
      })
      this.copyStarter = () => {
        this.copyStarter = null
        start()
      }
      this.copying = started.then(() => this.copyInBackground(generation))
      setTimeout(() => this.copyStarter?.(), 400)
    }
    return count
  }

  /** The view's tables are in place: pages asked for while they were being built (from the old tables) are dropped. */
  private settle(count: number): void {
    this.rowCount = count
    this.pages.clear()
    this.loading.clear()
    this.generation++
  }

  /** Makes the sorted copy from the index; pages switch to it when it is ready (same order, so cached pages stay valid). */
  private async copyInBackground(generation: number): Promise<void> {
    try {
      await this.db.query(copyFromIndexSql(ident(this.copyName), ident(this.indexName), this.source))
      if (generation !== this.generation || this.mode !== 'index') return
      this.mode = 'copy'
      await this.db.query(sql`DROP TABLE IF EXISTS ${ident(this.indexName)}`).catch(() => undefined)
    } catch {
      // Out of memory or cancelled: the index keeps working.
    }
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
    const statement = this.mode === 'copy' ? copyPageSql(ident(this.copyName), page * PAGE_ROWS, PAGE_ROWS) : pageSql(this.source, this.index, page * PAGE_ROWS, PAGE_ROWS)
    request = this.db.query(statement).then((result) => {
      if (generation !== this.generation) return null
      const rows = result.rows.map((row) => ({ rid: Number(row[0]), values: row.slice(1) }))
      this.loading.delete(page)
      this.pages.set(page, rows)
      while (this.pages.size > MAX_PAGES) this.pages.delete(this.pages.keys().next().value as number)
      this.copyStarter?.()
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

  private async dropTables(): Promise<void> {
    const had = this.mode !== 'plain'
    this.mode = 'plain'
    if (!had) return
    await this.db.query(sql`DROP TABLE IF EXISTS ${ident(this.indexName)}`).catch(() => undefined)
    await this.db.query(sql`DROP TABLE IF EXISTS ${ident(this.copyName)}`).catch(() => undefined)
  }

  async dispose(): Promise<void> {
    this.clearPages()
    await this.dropTables()
  }
}
