import { describe, expect, it } from 'vitest'
import { ident, int, sql } from '../../src/data/db/sql'
import { type CompiledQuery } from '../../src/query/compile'
import { fetchedTableOf } from '../../src/query/controller'
import type { Query } from '../../src/query/model'
import { openTestDb } from '../data/helpers'
import { compileWith, step } from './helpers'

/**
 * A 200k-row table through eight typical cleaning steps.
 *
 *   QUERY_BENCH=1 npx vitest run tests/query/bench.test.ts
 *
 * QUERY_BENCH_ROWS sets the row count (default 200,000). Runs on DuckDB's WebAssembly
 * build for Node (the engine the browser runs, single-threaded here as there). Timed:
 * compiling; the preview (first 1,000 rows of the last step, as the editor asks);
 * the row count (asked separately, after the preview); the preview of a middle step;
 * the full result as rows (what a sheet load fetches) and into a table (the DuckDB
 * destination's work without the CSV round trip).
 */

const BENCH = !!process.env.QUERY_BENCH
const ROWS = Number(process.env.QUERY_BENCH_ROWS ?? 200_000)

const time = <T>(f: () => T): [T, number] => {
  const start = performance.now()
  const out = f()
  return [out, performance.now() - start]
}

describe.skipIf(!BENCH)('query benchmark', () => {
  it(`runs 8 steps over ${ROWS.toLocaleString()} rows`, async () => {
    const db = await openTestDb()
    db.run(sql`CREATE TABLE big AS SELECT
      i AS id,
      DATE '2020-01-01' + CAST(i % 2000 AS INTEGER) AS day,
      ['  north ', 'South', ' east', 'WEST'][1 + i % 4] AS region,
      CAST(((i * 7919) % 100000) / 100.0 AS VARCHAR) AS amount_text,
      'cust-' || CAST(i % 5000 AS VARCHAR) || '-' || CAST(i % 7 AS VARCHAR) AS code,
      CASE WHEN i % 10 = 0 THEN NULL ELSE 'note ' || CAST(i AS VARCHAR) END AS note
      FROM range(${int(ROWS)}) t(i)`)
    const query: Query = {
      id: 'bench', name: 'Bench', source: { kind: 'data-table', tableId: 'big' }, destination: { kind: 'none' },
      steps: [
        step({ type: 'transform', columns: ['region'], op: 'trim' }),
        step({ type: 'transform', columns: ['region'], op: 'proper' }),
        step({ type: 'changeType', changes: [{ column: 'amount_text', to: 'number' }] }),
        step({ type: 'filter', group: { join: 'and', items: [{ column: 'amount_text', op: 'gt', value: 50 }, { column: 'note', op: 'notBlank' }] } }),
        step({ type: 'split', column: 'code', mode: 'delimiter', delimiter: '-', at: 'each', parts: 3 }),
        step({ type: 'addColumn', name: 'Year', expression: 'YEAR([day])' }),
        step({ type: 'fill', columns: ['note'], direction: 'down' }),
        step({ type: 'sort', keys: [{ column: 'amount_text', descending: true }] }),
      ],
    }
    let compiled!: CompiledQuery
    const [, compileMs] = time(() => (compiled = compileWith(db, query)))
    expect(compiled.error).toBeNull()
    const last = query.steps.length - 1
    // Warm-up, as the editor's first preview is not the one people wait on most.
    db.run(compiled.select(last, { limit: 10 })!)
    const [preview, previewMs] = time(() => db.run(compiled.select(last, { limit: 1000 })!))
    const [count, countMs] = time(() => db.run(compiled.count(last)!))
    const [, middleMs] = time(() => db.run(compiled.select(3, { limit: 1000 })!))
    const [full, fullMs] = time(() => db.run(compiled.select(last)!))
    const [, convertMs] = time(() => fetchedTableOf(full))
    const [, tableMs] = time(() => db.run(sql`CREATE OR REPLACE TABLE ${ident('bench_out')} AS ${compiled.select(last)!}`))
    const rows = Number(count.rows[0][0])
    expect(preview.rows).toHaveLength(1000)
    expect(full.rows).toHaveLength(rows)
    console.log([
      `query benchmark: ${ROWS.toLocaleString()} source rows, ${query.steps.length} steps -> ${rows.toLocaleString()} rows x ${full.columns.length} columns`,
      `  compile                     ${compileMs.toFixed(1)} ms`,
      `  preview (1,000 rows, last)  ${previewMs.toFixed(0)} ms`,
      `  row count                   ${countMs.toFixed(0)} ms`,
      `  preview of step 4           ${middleMs.toFixed(0)} ms`,
      `  full result as rows         ${fullMs.toFixed(0)} ms (+ ${convertMs.toFixed(0)} ms to cell values)`,
      `  full result into a table    ${tableMs.toFixed(0)} ms`,
    ].join('\n'))
    expect(previewMs).toBeLessThan(500)
    db.close()
  }, 120_000)
})
