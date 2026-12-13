import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import { compileExpression } from '../../src/query/expr'
import { ident, int, sql } from '../../src/data/db/sql'
import type { Column } from '../../src/data/model'
import { EMPTY_VIEW, type DataSheetView } from '../../src/bigsheet/model'
import { offsetPageSql, type SheetSource, summarySql } from '../../src/bigsheet/queries'
import { PAGE_ROWS, SheetSession } from '../../src/bigsheet/session'
import { openTestDb, type TestDb } from '../data/helpers'

const N = 2_345
const BASE: Column[] = [
  { name: 'id', type: 'BIGINT', kind: 'number' },
  { name: 'region', type: 'VARCHAR', kind: 'text' },
  { name: 'amount', type: 'DOUBLE', kind: 'number' },
  { name: 'day', type: 'DATE', kind: 'date' },
]

let db: TestDb
let source: SheetSource
const database = { query: async (statement: Parameters<TestDb['run']>[0]) => db.run(statement) }

beforeAll(async () => {
  db = await openTestDb()
  db.run(sql`CREATE TABLE big AS SELECT i AS id, CASE WHEN i % 11 = 0 THEN NULL ELSE ['East','west','North','South','east'][1 + i % 5] END AS region,
    CAST((i * 7919) % 1000 AS DOUBLE) / 10 AS amount, DATE '2024-01-01' + CAST(i % 400 AS INTEGER) AS day FROM range(${int(N)}) t(i)`)
  // A calculated column through the safe expression language.
  const compiled = compileExpression('[amount] * 2 + 1', BASE)
  if (!compiled.ok) throw new Error(compiled.error)
  source = { table: ident('big'), base: BASE, calc: [sql`${compiled.sql} AS ${ident('double_plus')}`], calcColumns: [{ name: 'double_plus', type: 'DOUBLE', kind: 'number' }] }
})
afterAll(() => db.close())

async function allKeyset(session: SheetSession): Promise<unknown[][]> {
  const out: unknown[][] = []
  for (let page = 0; page * PAGE_ROWS < session.rowCount; page++) {
    const rows = await session.load(page)
    for (const row of rows ?? []) out.push([row.rid, ...row.values])
  }
  return out
}

const views: Array<[string, DataSheetView]> = [
  ['plain', EMPTY_VIEW],
  ['sorted by text then number desc', { ...EMPTY_VIEW, sort: [{ column: 'region', descending: false }, { column: 'amount', descending: true }] }],
  ['filtered by value list', { ...EMPTY_VIEW, filters: [{ column: 'region', op: 'in', values: ['East', null] }] }],
  ['filtered by range, sorted by calculated column', { ...EMPTY_VIEW, filters: [{ column: 'amount', op: 'range', min: 20, max: 60 }], sort: [{ column: 'double_plus', descending: true }] }],
  ['searched', { ...EMPTY_VIEW, search: 'nor' }],
  ['date filter, sort by date', { ...EMPTY_VIEW, filters: [{ column: 'day', op: 'dateRange', from: '2024-03-01', to: '2024-06-30' }], sort: [{ column: 'day', descending: false }] }],
]

const MODES = [
  ['sorted copy', {}],
  ['index only', { directCopyRows: 0, maxCopyCells: 0 }],
  ['index, then copy in the background', { directCopyRows: 0 }],
] as const

describe('keyset pages equal LIMIT/OFFSET pages', () => {
  for (const [mode, options] of MODES) {
    it.each(views)(`%s (${mode})`, async (_, view) => {
      const session = new SheetSession(database, source, N, options)
      const count = await session.setView(view)
      const keyset = await allKeyset(session)
      expect(keyset).toHaveLength(count)
      const offset: unknown[][] = []
      for (let start = 0; start < count; start += 700) offset.push(...db.run(offsetPageSql(source, view, start, 700)).rows)
      expect(keyset).toEqual(offset)
      if (mode === 'index, then copy in the background' && view !== EMPTY_VIEW) {
        await session.copying
        expect(session.pagingMode).toBe('copy')
        // Pages read again from the copy are the same rows.
        const again = new SheetSession(database, source, N, options)
        await again.setView(view)
        await again.copying
        expect(await allKeyset(again)).toEqual(offset)
        expect(await again.rids(3, 2)).toEqual(offset.slice(3, 5).map((row) => row[0]))
        await again.dispose()
      }
      await session.dispose()
    })
  }

  it('sorts text without regard to case, empty cells last both ways', async () => {
    const session = new SheetSession(database, source, N)
    await session.setView({ ...EMPTY_VIEW, sort: [{ column: 'region', descending: true }] })
    const rows = await allKeyset(session)
    const regions = rows.map((row) => row[2])
    expect(regions.slice(-5)).toEqual([null, null, null, null, null])
    expect(new Set(regions.slice(0, 5).map((r) => String(r).toLowerCase()))).toEqual(new Set(['west']))
    await session.dispose()
  })

  it('the calculated column is computed per row', async () => {
    const session = new SheetSession(database, source, N)
    await session.setView(EMPTY_VIEW)
    const [first] = (await session.load(0))!
    expect(first.values[4]).toBe((first.values[2] as number) * 2 + 1)
  })
})

describe('selection, pick lists, summaries', () => {
  it('statistics of a selection come from the database and follow the view', async () => {
    const session = new SheetSession(database, source, N)
    await session.setView({ ...EMPTY_VIEW, sort: [{ column: 'amount', descending: true }] })
    const stats = await session.stats(0, 9, ['amount', 'region'])
    const top = db.run(sql`SELECT amount FROM big ORDER BY amount DESC, rowid LIMIT 10`).rows.map((row) => row[0] as number)
    expect(stats.sum).toBeCloseTo(top.reduce((a, b) => a + b, 0), 6)
    expect(stats.numbers).toBe(10)
    expect(stats.max).toBe(top[0])
    const plain = new SheetSession(database, source, N)
    expect((await plain.stats(0, N - 1, ['id'])).sum).toBe((N * (N - 1)) / 2)
  })

  it('filter value lists come from SELECT DISTINCT with a limit, and match the filter keys', async () => {
    const session = new SheetSession(database, source, N)
    const list = await session.distinct('region')
    expect(list.complete).toBe(true)
    expect(list.values.map((entry) => entry.value)).toEqual(['East', 'North', 'South', 'east', 'west', null])
    const ids = await session.distinct('id')
    expect(ids.complete).toBe(false)
    expect(ids.values).toHaveLength(1000)
    const found = await session.distinct('region', 'or')
    expect(found.values.map((entry) => entry.value)).toEqual(['North'])
    const days = await session.distinct('day')
    // Dates are listed as the filter compares them, so a picked value matches.
    expect(days.values[0].value).toBe('2024-01-01')
    await session.setView({ ...EMPTY_VIEW, filters: [{ column: 'day', op: 'in', values: ['2024-01-01'] }] })
    expect(session.rowCount).toBe(days.values[0].count)
  })

  it('group-by summary over the rows in view', () => {
    const result = db.run(summarySql(source, { filters: [{ column: 'region', op: 'notIn', values: [null] }], search: '' }, { groups: ['region'], values: [{ column: 'amount', aggregate: 'sum' }, { column: 'id', aggregate: 'count' }] }, 100))
    const expected = db.run(sql`SELECT region, CAST(sum(amount) AS DOUBLE), CAST(count(id) AS DOUBLE) FROM big WHERE region IS NOT NULL GROUP BY 1 ORDER BY 1`).rows
    expect(result.rows).toEqual(expected)
  })

  it('rows of a display range in display order, for copy and extract', async () => {
    const session = new SheetSession(database, source, N)
    await session.setView({ ...EMPTY_VIEW, sort: [{ column: 'id', descending: true }] })
    const rows = db.run(session.rowsSql(5, 3, ['id', 'double_plus'])).rows
    expect(rows.map((row) => row[0])).toEqual([N - 6, N - 7, N - 8])
    expect(await session.rids(5, 3)).toEqual([N - 6, N - 7, N - 8])
    const plain = new SheetSession(database, source, N)
    expect(db.run(plain.rowsSql(0, 2, ['id'])).rows).toEqual([[0], [1]])
  })
})
