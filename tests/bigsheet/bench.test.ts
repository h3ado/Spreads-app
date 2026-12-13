import { describe, expect, it } from 'vitest'
import { FormulaAnswerer, type FormulaTable } from '../../src/bigsheet/answer'
import { EMPTY_VIEW } from '../../src/bigsheet/model'
import type { SheetSource } from '../../src/bigsheet/queries'
import { PAGE_ROWS, SheetSession } from '../../src/bigsheet/session'
import { ident, int, sql } from '../../src/data/db/sql'
import type { Column } from '../../src/data/model'
import { openTestDb } from '../data/helpers'

/**
 * Data sheet benchmark: 1M and 10M-row tables made in DuckDB.
 *
 *   BIGSHEET_BENCH=1 npx vitest run tests/bigsheet/bench.test.ts --silent=false
 *
 * BIGSHEET_BENCH_ROWS overrides the sizes (comma-separated). Runs on DuckDB's WebAssembly
 * build for Node, single-threaded like the browser. Times what the grid and formulas ask:
 * the first page, a page in the middle and at the end (keyset), the same by OFFSET for
 * comparison, a sort (rows in view, first page, deep page), a filter, the selection
 * statistics of a whole column, and SUMIFS/COUNTIFS/XLOOKUP formulas over the whole table
 * (one formula, then a family of 100 that share a shape). Targets: first rows < 1 s,
 * deep jump < 300 ms, sort of 1M < 2 s.
 */

const BENCH = !!process.env.BIGSHEET_BENCH
const SIZES = (process.env.BIGSHEET_BENCH_ROWS ?? '1000000,10000000').split(',').map(Number)

const COLUMNS: Column[] = [
  { name: 'id', type: 'BIGINT', kind: 'number' },
  { name: 'region', type: 'VARCHAR', kind: 'text' },
  { name: 'product', type: 'VARCHAR', kind: 'text' },
  { name: 'amount', type: 'DOUBLE', kind: 'number' },
  { name: 'qty', type: 'INTEGER', kind: 'number' },
  { name: 'day', type: 'DATE', kind: 'date' },
  { name: 'customer', type: 'VARCHAR', kind: 'text' },
]

async function time<T>(f: () => Promise<T> | T): Promise<[T, number]> {
  const start = performance.now()
  const out = await f()
  return [out, Math.round(performance.now() - start)]
}

describe.skipIf(!BENCH)('data sheet benchmark', () => {
  it.each(SIZES)('%d rows', async (rows) => {
    const db = await openTestDb()
    const database = { query: async (statement: Parameters<typeof db.run>[0]) => db.run(statement) }
    const results: Record<string, number | string> = {}
    ;[, results.create] = await time(() => db.run(sql`CREATE TABLE big AS SELECT i + 1 AS id, ['East','West','North','South'][1 + CAST(i % 4 AS INTEGER)] AS region,
      'P' || CAST((i * 37) % 500 AS VARCHAR) AS product, CAST((i * 7919) % 100000 AS DOUBLE) / 100 AS amount, CAST(1 + (i * 13) % 20 AS INTEGER) AS qty,
      DATE '2020-01-01' + CAST(i % 1826 AS INTEGER) AS day, 'C' || CAST((i * 2654435761) % 1000003 AS VARCHAR) AS customer FROM range(${int(rows)}) t(i)`))
    const source: SheetSource = { table: ident('big'), base: COLUMNS, calc: [], calcColumns: [] }
    const session = new SheetSession(database, source, rows)
    const last = Math.floor((rows - 1) / PAGE_ROWS)
    ;[, results.firstPage] = await time(async () => {
      await session.setView(EMPTY_VIEW)
      await session.load(0)
    })
    ;[, results.middlePage] = await time(() => session.load(Math.floor(last / 2)))
    ;[, results.lastPage] = await time(() => session.load(last))
    ;[, results.middleByOffset] = await time(() => db.run(sql`SELECT * FROM big LIMIT ${int(PAGE_ROWS)} OFFSET ${int(Math.floor(rows / 2))}`))
    ;[, results.columnStats] = await time(() => session.stats(0, rows - 1, ['amount']))

    const sortView = { ...EMPTY_VIEW, sort: [{ column: 'amount', descending: true }, { column: 'region', descending: false }] }
    ;[, results.sort] = await time(() => session.setView(sortView))
    results.sortMode = session.pagingMode
    if (session.pagingMode === 'index') {
      // Large views: the first pages come from the index; the sorted copy is made afterwards.
      // (This test database answers synchronously, so the index pages are timed on a session without the copy.)
      const indexOnly = new SheetSession(database, source, rows, { directCopyRows: 0, maxCopyCells: 0 })
      await indexOnly.setView(sortView)
      ;[, results.sortFirstPage] = await time(() => indexOnly.load(0))
      ;[, results.sortDeepPageByIndex] = await time(() => indexOnly.load(Math.floor(last * 0.77)))
      await indexOnly.dispose()
      ;[, results.sortBackgroundCopy] = await time(async () => {
        await session.load(0)
        await session.copying
      })
    } else {
      ;[, results.sortFirstPage] = await time(() => session.load(0))
    }
    results.sortModeAfter = session.pagingMode
    ;[, results.sortDeepPage] = await time(() => session.load(Math.floor(last * 0.77)))

    const filterView = { ...EMPTY_VIEW, filters: [{ column: 'region', op: 'in' as const, values: ['West'] }, { column: 'qty', op: 'range' as const, min: 5, max: 10 }] }
    ;[, results.filter] = await time(() => session.setView(filterView))
    results.filterRows = session.rowCount
    ;[, results.filterFirstPage] = await time(() => session.load(0))
    await session.copying

    const answerer = new FormulaAnswerer(async (statement) => db.run(statement))
    const table: FormulaTable = { source, rowCount: rows, key: 'v1' }
    const ask = (op: string, ranges: string, args: Array<string | number | boolean | null | undefined>) => answerer.answer({ unitId: 'u', sheet: 'Big', op, ranges, args }, table)
    ;[, results.sum] = await time(() => ask('SUM', 'D:D', []))
    ;[, results.sumifs] = await time(() => ask('SUMIFS', 'D:D;B:B;E:E', ['West', '>10']))
    ;[, results.countifs] = await time(() => ask('COUNTIFS', 'F:F', ['>=2024-01-01']))
    ;[, results.xlookupLast] = await time(() => ask('XLOOKUP', 'A:A;G:G', [rows]))
    ;[, results.sumifsFamily100] = await time(async () => {
      for (let i = 0; i < 100; i++) await ask('SUMIFS', 'D:D;C:C;B:B', [`P${i}`, 'West'])
    })
    const family = await ask('SUMIFS', 'D:D;C:C;B:B', ['P1', 'West'])
    const direct = db.run(sql`SELECT CAST(sum(amount) AS DOUBLE) FROM big WHERE product = 'P1' AND region = 'West'`).rows[0][0] as number
    expect((family as { value: number }).value).toBeCloseTo(direct ?? 0, 4)

    let memory = ''
    try {
      const used = db.run(sql`SELECT CAST(sum(memory_usage_bytes) AS DOUBLE) FROM duckdb_memory()`).rows[0][0] as number
      memory = `${Math.round(used / 1e6)} MB in DuckDB`
    } catch {
      memory = 'duckdb_memory() not available'
    }
    results.memory = `${memory}; Node RSS ${Math.round(process.memoryUsage().rss / 1e6)} MB`
    console.log(`\nData sheet benchmark, ${rows.toLocaleString('en-US')} rows (ms unless noted)\n${Object.entries(results).map(([k, v]) => `  ${k.padEnd(20)} ${v}`).join('\n')}`)
    await session.dispose()
    db.close()
  }, 600_000)
})
