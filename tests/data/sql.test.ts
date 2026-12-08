import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import { filterSql, keyExpression, keyLabel, searchSql, whereSql } from '../../src/data/db/filters'
import { createRangeTableSql, headerNames, rangeTable } from '../../src/data/db/range-table'
import { and, ident, inline, int, join, or, param, sql, values } from '../../src/data/db/sql'
import type { Column, Filter } from '../../src/data/model'
import { openTestDb, SALES, SALES_COLUMNS, SALES_FIXTURE, type TestDb } from './helpers'

let db: TestDb

beforeAll(async () => {
  db = await openTestDb()
  db.script(SALES_FIXTURE)
})

afterAll(() => db.close())

describe('sql builder', () => {
  it('quotes identifiers and doubles embedded quotes', () => {
    expect(ident('amount').text).toBe('"amount"')
    expect(ident('we"ird').text).toBe('"we""ird"')
    expect(ident('main', 'my table').text).toBe('"main"."my table"')
    expect(ident('a; DROP TABLE sales; --').text).toBe('"a; DROP TABLE sales; --"')
  })

  it('refuses empty and NUL identifiers', () => {
    expect(() => ident('')).toThrow()
    expect(() => ident('a\0b')).toThrow()
    expect(() => ident()).toThrow()
  })

  it('turns interpolated values into parameters, never text', () => {
    const evil = "x'; DROP TABLE sales; --"
    const statement = sql`SELECT * FROM ${ident('sales')} WHERE region = ${evil} AND qty > ${3}`
    expect(statement.text).toBe('SELECT * FROM "sales" WHERE region = ? AND qty > ?')
    expect(statement.params).toEqual([evil, 3])
  })

  it('splices fragments and keeps their parameters in order', () => {
    const inner = sql`qty BETWEEN ${1} AND ${2}`
    const statement = sql`SELECT ${'a'} FROM t WHERE ${inner} AND region = ${'East'}`
    expect(statement.text).toBe('SELECT ? FROM t WHERE qty BETWEEN ? AND ? AND region = ?')
    expect(statement.params).toEqual(['a', 1, 2, 'East'])
  })

  it('joins, ands and ors', () => {
    expect(join([ident('a'), ident('b')]).text).toBe('"a", "b"')
    expect(and([]).text).toBe('TRUE')
    expect(or([]).text).toBe('FALSE')
    expect(and([sql`a = ${1}`, sql`b = ${2}`])).toMatchObject({ text: '(a = ?) AND (b = ?)', params: [1, 2] })
    expect(values(['x', null, 2])).toMatchObject({ text: '?, ?, ?', params: ['x', null, 2] })
  })

  it('only writes safe whole numbers into the text', () => {
    expect(int(200).text).toBe('200')
    expect(() => int(-1)).toThrow()
    expect(() => int(1.5)).toThrow()
    expect(() => int(Number.NaN)).toThrow()
    expect(() => int('1; DROP TABLE x' as unknown as number)).toThrow()
    expect(() => param(Number.POSITIVE_INFINITY)).toThrow()
  })

  it('inlines parameters as escaped literals, leaving quoted text alone', () => {
    const statement = sql`SELECT ${"it's"} AS ${ident('what?')}, ${null}, ${true}, ${1.5}, '?' AS q`
    expect(inline(statement)).toBe(`SELECT 'it''s' AS "what?", NULL, TRUE, 1.5, '?' AS q`)
  })

  it('survives injection attempts when executed', () => {
    const name = 'col"; DROP TABLE sales; --'
    db.script('CREATE TABLE odd AS SELECT 1 AS x')
    db.run(sql`ALTER TABLE odd RENAME COLUMN x TO ${ident(name)}`)
    const result = db.run(sql`SELECT ${ident(name)} AS v, ${"'; DROP TABLE sales; --"} AS t FROM ${ident('odd')}`)
    expect(result.rows).toEqual([[1, "'; DROP TABLE sales; --"]])
    // The table the injected text tried to drop is still there.
    expect(db.run(sql`SELECT count(*) FROM ${SALES}`).rows[0][0]).toBe(8)
  })

  it('handles a table whose name is hostile', () => {
    const table = ident('t"; DROP TABLE sales; SELECT "1')
    db.run(sql`CREATE TABLE ${table} AS SELECT 42 AS answer`)
    expect(db.run(sql`SELECT answer FROM ${table}`).rows).toEqual([[42]])
    expect(db.run(sql`SELECT count(*) FROM ${SALES}`).rows[0][0]).toBe(8)
  })
})

describe('filters', () => {
  const count = (filters: Filter[]) => db.run(sql`SELECT count(*) FROM ${SALES} AS s WHERE ${whereSql(filters, SALES_COLUMNS, sql`s`)}`).rows[0][0]

  it('picks listed values, including blanks', () => {
    expect(count([{ column: 'region', op: 'in', values: ['East'] }])).toBe(4)
    expect(count([{ column: 'region', op: 'in', values: ['East', 'West'] }])).toBe(8)
    expect(count([{ column: 'region', op: 'in', values: [] }])).toBe(0)
    expect(count([{ column: 'region', op: 'notIn', values: ['East'] }])).toBe(4)
    db.script("CREATE TABLE gaps AS SELECT * FROM (VALUES ('a'), (NULL), ('b')) t(x)")
    const gaps: Column[] = [{ name: 'x', type: 'VARCHAR', kind: 'text' }]
    const n = (filter: Filter) => db.run(sql`SELECT count(*) FROM gaps WHERE ${filterSql(filter, gaps)}`).rows[0][0]
    expect(n({ column: 'x', op: 'in', values: [null] })).toBe(1)
    expect(n({ column: 'x', op: 'in', values: ['a', null] })).toBe(2)
    // Excluding "a" keeps the blank row, as a pick list would.
    expect(n({ column: 'x', op: 'notIn', values: ['a'] })).toBe(2)
    expect(n({ column: 'x', op: 'notIn', values: [null] })).toBe(2)
    expect(n({ column: 'x', op: 'empty', empty: true })).toBe(1)
    expect(n({ column: 'x', op: 'empty', empty: false })).toBe(2)
  })

  it('matches text', () => {
    expect(count([{ column: 'product', op: 'text', match: 'contains', text: 'pp' }])).toBe(5)
    expect(count([{ column: 'product', op: 'text', match: 'contains', text: 'PP' }])).toBe(5)
    expect(count([{ column: 'product', op: 'text', match: 'contains', text: 'PP', caseSensitive: true }])).toBe(0)
    expect(count([{ column: 'product', op: 'text', match: 'equals', text: 'pear' }])).toBe(3)
    expect(count([{ column: 'product', op: 'text', match: 'startsWith', text: 'Pe' }])).toBe(3)
    expect(count([{ column: 'product', op: 'text', match: 'endsWith', text: 'le' }])).toBe(5)
    expect(count([{ column: 'product', op: 'text', match: 'notContains', text: 'ea' }])).toBe(5)
    // Wildcards in the needle are literal.
    expect(count([{ column: 'product', op: 'text', match: 'contains', text: '%' }])).toBe(0)
    expect(count([{ column: 'product', op: 'text', match: 'contains', text: '_' }])).toBe(0)
    expect(count([{ column: 'product', op: 'text', match: 'contains', text: "'; DROP TABLE sales; --" }])).toBe(0)
  })

  it('filters number and date ranges, inclusive', () => {
    expect(count([{ column: 'qty', op: 'range', min: 2, max: 4 }])).toBe(4)
    expect(count([{ column: 'qty', op: 'range', min: 5 }])).toBe(2)
    expect(count([{ column: 'qty', op: 'range' }])).toBe(8)
    expect(count([{ column: 'day', op: 'dateRange', from: '2024-02-10', to: '2024-03-01' }])).toBe(3)
    expect(count([{ column: 'day', op: 'dateRange', to: '2024-01-31' }])).toBe(2)
    expect(() => whereSql([{ column: 'day', op: 'dateRange', from: "2024-01-01'; --" }], SALES_COLUMNS)).toThrow()
  })

  it('combines filters with AND and filters on grouped keys', () => {
    expect(count([{ column: 'region', op: 'in', values: ['West'] }, { column: 'product', op: 'in', values: ['Pear'] }])).toBe(2)
    expect(count([{ column: 'day', op: 'in', values: ['2024-01'], group: { kind: 'date', by: 'month' } }])).toBe(2)
    expect(count([{ column: 'day', op: 'in', values: [2025], group: { kind: 'date', by: 'year' } }])).toBe(1)
    expect(count([{ column: 'amount', op: 'in', values: [0], group: { kind: 'bin', size: 50 } }])).toBe(6)
  })

  it('rejects unknown columns', () => {
    expect(() => whereSql([{ column: 'nope', op: 'empty', empty: true }], SALES_COLUMNS)).toThrow(/no column/)
  })

  it('searches every column', () => {
    const search = (text: string) => db.run(sql`SELECT count(*) FROM ${SALES} WHERE ${searchSql(text, SALES_COLUMNS)}`).rows[0][0]
    expect(search('pear')).toBe(3)
    expect(search('2025')).toBe(1)
    expect(search('100')).toBe(1)
  })
})

describe('grouping', () => {
  const keys = (column: string, group: Parameters<typeof keyExpression>[1]) => {
    const key = keyExpression(SALES_COLUMNS.find((c) => c.name === column)!, group)
    return db.run(sql`SELECT DISTINCT ${key.expr} AS k FROM ${SALES} ORDER BY 1`).rows.map((row) => row[0])
  }

  it('groups dates by year, quarter, month, week and day', () => {
    expect(keys('day', { kind: 'date', by: 'year' })).toEqual([2024, 2025])
    expect(keys('day', { kind: 'date', by: 'quarter' })).toEqual(['2024-Q1', '2024-Q2', '2025-Q1'])
    expect(keys('day', { kind: 'date', by: 'month' })).toEqual(['2024-01', '2024-02', '2024-03', '2024-04', '2025-01'])
    // 5 Jan 2024 is in ISO week 1, 20 Jan in week 3, 2 Jan 2025 in week 1 of 2025.
    expect(keys('day', { kind: 'date', by: 'week' })).toEqual(['2024-W01', '2024-W03', '2024-W06', '2024-W09', '2024-W16', '2025-W01'])
    expect(keys('day', { kind: 'date', by: 'day' })).toHaveLength(8)
    expect(keys('day', undefined)[0]).toBe('2024-01-05')
  })

  it('puts the last days of a year in the right ISO week', () => {
    const key = keyExpression({ name: 'd', type: 'DATE', kind: 'date' }, { kind: 'date', by: 'week' })
    const result = db.run(sql`SELECT ${key.expr} FROM (SELECT DATE '2024-12-30' AS d)`)
    expect(result.rows[0][0]).toBe('2025-W01')
  })

  it('bins numbers', () => {
    expect(keys('amount', { kind: 'bin', size: 50 })).toEqual([0, 50, 100])
    expect(keys('qty', { kind: 'bin', size: 2 })).toEqual([0, 2, 4, 6])
    expect(() => keyExpression(SALES_COLUMNS[1], { kind: 'bin', size: 10 })).toThrow()
    expect(() => keyExpression(SALES_COLUMNS[3], { kind: 'bin', size: 0 })).toThrow()
    expect(() => keyExpression(SALES_COLUMNS[3], { kind: 'date', by: 'year' })).toThrow()
  })

  it('labels keys', () => {
    expect(keyLabel(null, undefined)).toBe('(blank)')
    expect(keyLabel(50, { kind: 'bin', size: 50 })).toBe('50 – 100')
    expect(keyLabel(0.30000000000000004, { kind: 'bin', size: 0.1 })).toBe('0.3 – 0.4')
    expect(keyLabel(2024, { kind: 'date', by: 'year' })).toBe('2024')
    expect(keyLabel(true, undefined)).toBe('TRUE')
    expect(keyLabel('2024-Q1', { kind: 'date', by: 'quarter' })).toBe('2024-Q1')
  })
})

describe('range tables', () => {
  it('names columns from the header row', () => {
    expect(headerNames(['Region', null, 'region', '', 'a b'])).toEqual(['Region', 'column_2', 'region_2', 'column_4', 'a b'])
  })

  it('detects types and loads through the database', () => {
    const table = rangeTable([
      ['name', 'qty', 'ok', 'when', 'mixed'],
      ['a "quoted", name', 1.5, true, 45292, 1],
      ['line\nbreak', 2, false, 45293, 'x'],
      [null, null, null, null, null],
      ["it's", 3, true, 45294, true],
    ], [false, false, false, true, false])
    expect(table.types).toEqual(['VARCHAR', 'DOUBLE', 'BOOLEAN', 'DATE', 'VARCHAR'])
    expect(table.rowCount).toBe(4)
    db.registerText('range1.csv', table.csv)
    db.run(createRangeTableSql(ident('range1'), table, 'range1.csv', true))
    const result = db.run(sql`SELECT * FROM ${ident('range1')}`)
    expect(result.columns.map((c) => c.name)).toEqual(['name', 'qty', 'ok', 'when', 'mixed'])
    expect(result.rows).toEqual([
      ['a "quoted", name', 1.5, true, Date.UTC(2024, 0, 1), '1'],
      ['line\nbreak', 2, false, Date.UTC(2024, 0, 2), 'x'],
      [null, null, null, null, null],
      ["it's", 3, true, Date.UTC(2024, 0, 3), 'TRUE'],
    ])
  })

  it('keeps hostile header text as a plain column name', () => {
    const table = rangeTable([['x"; DROP TABLE sales; --', 'b'], [1, 2]])
    db.registerText('range2.csv', table.csv)
    db.run(createRangeTableSql(ident('range2'), table, 'range2.csv', true))
    expect(db.run(sql`SELECT ${ident('x"; DROP TABLE sales; --')} FROM ${ident('range2')}`).rows).toEqual([[1]])
    expect(db.run(sql`SELECT count(*) FROM ${SALES}`).rows[0][0]).toBe(8)
  })

  it('creates an empty table from a header alone', () => {
    const table = rangeTable([['a', 'b']])
    db.run(createRangeTableSql(ident('range3'), table, 'unused.csv', true))
    expect(db.run(sql`SELECT count(*) FROM ${ident('range3')}`).rows[0][0]).toBe(0)
  })
})
