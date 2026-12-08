import { createRequire } from 'node:module'
import path from 'node:path'
import { type QueryResult, toResult } from '../../src/data/db/rows'
import { ident, type Sql, sql } from '../../src/data/db/sql'

/**
 * A real DuckDB (the WebAssembly build's Node bundle, the same engine the browser
 * runs) for executing generated SQL in tests. Synchronous, in-process, no network:
 * only what is compiled into the package is available, so no Parquet or JSON here.
 */
export interface TestDb {
  run(statement: Sql): QueryResult
  /** Runs text as is. For fixtures only. */
  script(text: string): void
  registerText(name: string, text: string): void
  /**
   * Whether `json_serialize_sql` works. It lives in DuckDB's json extension, which the
   * database downloads on first use; offline, the tests that need it are skipped.
   */
  canSerialize: boolean
  /** `json_serialize_sql` of a statement, as the SQL guard's structural check reads it. */
  serialize(text: string): string
  close(): void
}

interface BlockingStatement {
  query(...params: unknown[]): Parameters<typeof toResult>[0]
  close(): void
}

interface BlockingConnection {
  query(text: string): Parameters<typeof toResult>[0]
  prepare(text: string): BlockingStatement
  close(): void
}

interface BlockingDb {
  instantiate(): Promise<unknown>
  open(config: unknown): void
  connect(): BlockingConnection
  registerFileText(name: string, text: string): void
}

export async function openTestDb(): Promise<TestDb> {
  const require = createRequire(import.meta.url)
  const dist = path.dirname(require.resolve('@duckdb/duckdb-wasm/dist/duckdb-node-blocking.cjs'))
  const duckdb = require('@duckdb/duckdb-wasm/dist/duckdb-node-blocking.cjs') as {
    createDuckDB(bundles: unknown, logger: unknown, runtime: unknown): Promise<BlockingDb>
    VoidLogger: new () => unknown
    NODE_RUNTIME: unknown
  }
  const db = await duckdb.createDuckDB({
    mvp: { mainModule: path.join(dist, 'duckdb-mvp.wasm'), mainWorker: '' },
    eh: { mainModule: path.join(dist, 'duckdb-eh.wasm'), mainWorker: '' },
  }, new duckdb.VoidLogger(), duckdb.NODE_RUNTIME)
  await db.instantiate()
  // Same result settings as the app (src/data/db/engine.ts).
  db.open({ query: { castBigIntToDouble: true, castDecimalToDouble: true } })
  const connection = db.connect()
  const run = (statement: Sql): QueryResult => {
    if (statement.params.length === 0) return toResult(connection.query(statement.text))
    const prepared = connection.prepare(statement.text)
    try {
      return toResult(prepared.query(...statement.params))
    } finally {
      prepared.close()
    }
  }
  let canSerialize = true
  try {
    run(sql`SELECT json_serialize_sql(CAST(${'select 1'} AS VARCHAR))`)
  } catch {
    canSerialize = false
  }
  return {
    run,
    canSerialize,
    script: (text) => {
      // One statement per call; fixtures never contain a semicolon inside a value.
      for (const statement of text.split(';')) if (statement.trim()) connection.query(statement)
    },
    registerText: (name, text) => db.registerFileText(name, text),
    serialize: (text) => String(run(sql`SELECT json_serialize_sql(CAST(${text} AS VARCHAR)) AS j`).rows[0][0]),
    close: () => connection.close(),
  }
}

export const SALES = ident('sales')

/**
 * Eight sales rows whose totals are easy to check by hand:
 * amount = qty * price; East 80, West 240, Apple 160, Pear 160, all 320.
 */
export const SALES_FIXTURE = `
  CREATE TABLE sales (day DATE, region VARCHAR, product VARCHAR, qty INTEGER, price DOUBLE, amount DOUBLE);
  INSERT INTO sales VALUES
    ('2024-01-05', 'East', 'Apple', 2, 10, 20),
    ('2024-01-20', 'East', 'Pear', 1, 20, 20),
    ('2024-02-10', 'East', 'Apple', 3, 10, 30),
    ('2024-02-11', 'West', 'Apple', 4, 10, 40),
    ('2024-03-01', 'West', 'Pear', 5, 20, 100),
    ('2024-04-15', 'West', 'Pear', 2, 20, 40),
    ('2024-04-16', 'East', 'Apple', 1, 10, 10),
    ('2025-01-02', 'West', 'Apple', 6, 10, 60);
`

export const SALES_COLUMNS = [
  { name: 'day', type: 'DATE', kind: 'date' as const },
  { name: 'region', type: 'VARCHAR', kind: 'text' as const },
  { name: 'product', type: 'VARCHAR', kind: 'text' as const },
  { name: 'qty', type: 'INTEGER', kind: 'number' as const },
  { name: 'price', type: 'DOUBLE', kind: 'number' as const },
  { name: 'amount', type: 'DOUBLE', kind: 'number' as const },
]
