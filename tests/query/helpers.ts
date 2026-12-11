import { ident, sql } from '../../src/data/db/sql'
import { type Column, isoDate, isoDateTime, kindOfType } from '../../src/data/model'
import { type CompiledQuery, compileQuery, tableRows } from '../../src/query/compile'
import type { Query, Step, StepBody } from '../../src/query/model'
import type { TestDb } from '../data/helpers'

export const PEOPLE_FIXTURE = `
  CREATE TABLE people (id INTEGER, name VARCHAR, city VARCHAR, amount DOUBLE, joined DATE, code VARCHAR);
  INSERT INTO people VALUES
    (1, ' Ann ', 'Paris', 10.5, '2024-01-05', 'a-b-c'),
    (2, 'bob', 'london', 20, '2024-02-10', 'x-y'),
    (3, NULL, 'Paris', NULL, NULL, NULL),
    (4, 'Cara', 'Berlin', 5, '2023-12-31', 'p'),
    (5, 'bob', 'london', 20, '2024-02-10', 'x-y');
  CREATE TABLE cities (city VARCHAR, country VARCHAR, pop DOUBLE);
  INSERT INTO cities VALUES ('Paris', 'FR', 2.1), ('London', 'UK', 8.9), ('Rome', 'IT', 2.8), ('Paris', 'FR-dup', 0);
  CREATE TABLE more_people (id INTEGER, name VARCHAR, extra BOOLEAN);
  INSERT INTO more_people VALUES (10, 'Zed', true), (11, 'Yan', NULL);
  CREATE TABLE raw (txt VARCHAR, num_text VARCHAR, de_num VARCHAR, dmy VARCHAR, flag VARCHAR, serial DOUBLE);
  INSERT INTO raw VALUES
    ('a', '1,234.5', '1.234,5', '05/03/2024', 'yes', 45292),
    ('b', '12%', '7,25', '31.12.2023', 'no', 45292.5),
    ('c', 'oops', 'x', 'nope', 'maybe', NULL),
    ('d', '', NULL, '2024-02-29', 'TRUE', 1),
    ('e', NULL, NULL, '45292', NULL, NULL)
`

export function describeTable(db: TestDb, table: string): Column[] {
  return db.run(sql`DESCRIBE SELECT * FROM ${ident(table)}`).rows.map((row) => ({ name: String(row[0]), type: String(row[1]), kind: kindOfType(String(row[1])) }))
}

let stepSeq = 0
export const step = (body: StepBody, name?: string): Step => ({ ...body, id: `t${++stepSeq}`, ...(name ? { name } : {}) }) as Step

export function tableQuery(table: string, steps: Step[], id = `q_${table}`, name = table): Query {
  return { id, name, source: { kind: 'data-table', tableId: table }, steps, destination: { kind: 'none' } }
}

export function compileWith(db: TestDb, query: Query, others: Query[] = []): CompiledQuery {
  const all = [query, ...others]
  return compileQuery(query, {
    source: (q) => {
      if (q.source.kind !== 'data-table') return 'Unsupported source in tests.'
      try {
        return { rows: tableRows(ident(q.source.tableId)), columns: describeTable(db, q.source.tableId) }
      } catch {
        return `There is no table "${q.source.tableId}".`
      }
    },
    query: (id) => all.find((q) => q.id === id) ?? null,
  })
}

/** Rows as plain values: dates as ISO text. */
export function rowsOf(db: TestDb, compiled: CompiledQuery, at = compiled.query.steps.length - 1, limit?: number): { columns: string[]; types: string[]; rows: unknown[][] } {
  const statement = compiled.select(at, limit === undefined ? {} : { limit })
  if (!statement) throw new Error(`Cannot run: ${compiled.error}`)
  const result = db.run(statement)
  const columns = compiled.query.steps.length && at >= 0 ? compiled.steps[at].columns! : compiled.sourceColumns!
  return {
    columns: result.columns.map((c) => c.name),
    types: columns.map((c) => c.type),
    rows: result.rows.map((row) => row.map((value, i) => {
      if (value === null) return null
      if (result.columns[i].kind === 'date') return isoDate(value as number)
      if (result.columns[i].kind === 'datetime') return isoDateTime(value as number)
      return value
    })),
  }
}

/** Runs a query to the end and returns its rows. */
export function run(db: TestDb, query: Query, others: Query[] = []): { columns: string[]; types: string[]; rows: unknown[][] } {
  const compiled = compileWith(db, query, others)
  if (compiled.error) throw new Error(compiled.error)
  return rowsOf(db, compiled)
}
