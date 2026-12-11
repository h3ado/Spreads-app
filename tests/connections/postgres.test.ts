import { describe, expect, it } from 'vitest'
import { checkQuery, pgValue, runReadOnlyQuery, stripLiterals, type PgClient } from '../../server/connections/postgres.mjs'

interface Call { text: string; values?: unknown[]; queryMode?: string; rowMode?: string }

function fakeClient(answer: { rows: unknown[][]; fields: Array<{ name: string; dataTypeID: number }> } | Error) {
  const calls: Call[] = []
  const state = { connected: false, ended: false }
  const client: PgClient = {
    connect: async () => {
      state.connected = true
    },
    query: async (config) => {
      calls.push(config as Call)
      if (config.text.includes('connection_query')) {
        if (answer instanceof Error) throw answer
        return answer
      }
      return { rows: [], fields: [] }
    },
    end: async () => {
      state.ended = true
    },
  }
  return { client, calls, state }
}

describe('Postgres query checks', () => {
  it('allows one reading statement, with a trailing semicolon', () => {
    expect(checkQuery('select 1;')).toBe('select 1')
    expect(checkQuery("SELECT ';' AS semi, $$a;b$$ AS d -- ; comment\n")).toContain('SELECT')
    expect(checkQuery('with t as (select 1) select * from t')).toBeTruthy()
    expect(checkQuery('(select 1) union (select 2)')).toBeTruthy()
    expect(checkQuery('VALUES (1), (2)')).toBeTruthy()
    expect(checkQuery('TABLE sales')).toBeTruthy()
  })

  it('refuses several statements and anything that is not a read', () => {
    expect(() => checkQuery('select 1; select 2')).toThrow(/one statement/)
    expect(() => checkQuery('select 1; drop table x;')).toThrow(/one statement/)
    expect(() => checkQuery('/* x */ delete from t')).toThrow(/Only queries that read/)
    expect(() => checkQuery('update t set a = 1')).toThrow(/Only queries that read/)
    expect(() => checkQuery('set role admin')).toThrow(/Only queries that read/)
    expect(() => checkQuery('select * into newtable from t')).toThrow(/INTO/)
    expect(() => checkQuery("select 'unterminated")).toThrow(/unfinished/)
    expect(() => checkQuery('')).toThrow()
  })

  it('blanks strings, quoted names and comments (nested too) before looking for keywords', () => {
    expect(stripLiterals(`select 'a;b', "c;d", /* x /* y */ ; */ 1 -- ;\n`)).not.toContain(';')
  })
})

describe('read-only query wrapper', () => {
  it('runs inside a read-only transaction with a timeout, the row cap in the database, values as parameters', async () => {
    const { client, calls, state } = fakeClient({ rows: [['1', 't'], ['2', 'f'], ['3', null]], fields: [{ name: 'id', dataTypeID: 23 }, { name: 'ok', dataTypeID: 16 }] })
    const table = await runReadOnlyQuery(() => client, { sql: 'select id, ok from t where region = $1;', params: ["EU'; drop table t; --"], maxRows: 2, timeoutMs: 5000 })
    expect(calls.map((c) => c.text.split('\n')[0])).toEqual(['BEGIN READ ONLY', 'SET LOCAL statement_timeout = 5000', "SET LOCAL TimeZone = 'UTC'", 'SELECT * FROM (', 'ROLLBACK'])
    const main = calls[3]
    expect(main.text).toBe('SELECT * FROM (\nselect id, ok from t where region = $1\n) AS connection_query LIMIT 3')
    expect(main.values).toEqual(["EU'; drop table t; --"])
    expect(main.queryMode).toBe('extended')
    expect(main.rowMode).toBe('array')
    expect(table).toEqual({ columns: [{ name: 'id', type: 'number' }, { name: 'ok', type: 'boolean' }], rows: [[1, true], [2, false]], truncated: true })
    expect(state.ended).toBe(true)
  })

  it('rolls back and closes the client when the query fails, and checks before connecting', async () => {
    const failing = fakeClient(Object.assign(new Error('relation "t" does not exist'), { code: '42P01' }))
    await expect(runReadOnlyQuery(() => failing.client, { sql: 'select * from t', maxRows: 10, timeoutMs: 1000 })).rejects.toThrow(/does not exist/)
    expect(failing.calls.at(-1)?.text).toBe('ROLLBACK')
    expect(failing.state.ended).toBe(true)

    const unused = fakeClient({ rows: [], fields: [] })
    await expect(runReadOnlyQuery(() => unused.client, { sql: 'select 1; delete from t', maxRows: 10, timeoutMs: 1000 })).rejects.toThrow()
    await expect(runReadOnlyQuery(() => unused.client, { sql: 'select 1', params: [{ a: 1 }], maxRows: 10, timeoutMs: 1000 })).rejects.toThrow(/parameter/)
    expect(unused.state.connected).toBe(false)
  })

  it('converts Postgres types: numbers, unsafe bigints, dates, timestamps, json, booleans', () => {
    expect(pgValue('42', 20)).toBe(42)
    expect(pgValue('9223372036854775807', 20)).toBe('9223372036854775807')
    expect(pgValue('12.50', 1700)).toBe(12.5)
    expect(pgValue('1.5e10', 701)).toBe(1.5e10)
    expect(pgValue('2024-03-01', 1082)).toBe('2024-03-01')
    expect(pgValue('infinity', 1082)).toBe('infinity')
    expect(pgValue('2024-03-01 09:30:00.123456', 1114)).toBe('2024-03-01T09:30:00.123')
    expect(pgValue('2024-03-01 09:30:00+00', 1184)).toBe('2024-03-01T09:30:00')
    expect(pgValue('{"a": 1}', 3802)).toBe('{"a": 1}')
    expect(pgValue('t', 16)).toBe(true)
    expect(pgValue(null, 23)).toBeNull()
  })
})
