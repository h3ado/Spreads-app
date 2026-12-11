import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import { ident, sql } from '../../src/data/db/sql'
import { compileExpression, parse } from '../../src/query/expr'
import { openTestDb, type TestDb } from '../data/helpers'
import { compileWith, describeTable, PEOPLE_FIXTURE, run, step, tableQuery } from './helpers'

let db: TestDb

beforeAll(async () => {
  db = await openTestDb()
  db.script(PEOPLE_FIXTURE)
  // Made with the builder: the fixture script splits on semicolons.
  db.run(sql`CREATE TABLE weird (${ident('we"ird]')} VARCHAR, ${ident('a; DROP TABLE people; --')} DOUBLE, ${ident("x'y")} VARCHAR)`)
  db.run(sql`INSERT INTO weird VALUES ('v1', 3, 'q')`)
})

afterAll(() => db.close())

/** Evaluates an expression over the people table and returns the values. */
function evaluate(expression: string, table = 'people'): unknown[] {
  const columns = describeTable(db, table)
  const compiled = compileExpression(expression, columns)
  if (!compiled.ok) throw new Error(compiled.error)
  return db.run(sql`SELECT ${compiled.sql} FROM ${ident(table)} ORDER BY rowid`).rows.map((r) => r[0])
}

const errorOf = (expression: string, table = 'people') => {
  const compiled = compileExpression(expression, describeTable(db, table))
  return compiled.ok ? null : compiled.error
}

describe('parsing', () => {
  it('builds trees with the usual precedence', () => {
    expect(parse('1 + 2 * 3')).toEqual({ k: 'bin', op: '+', l: { k: 'num', v: 1 }, r: { k: 'bin', op: '*', l: { k: 'num', v: 2 }, r: { k: 'num', v: 3 } } })
    expect(parse('-2 ^ 2')).toEqual({ k: 'neg', e: { k: 'bin', op: '^', l: { k: 'num', v: 2 }, r: { k: 'num', v: 2 } } })
    expect(parse('[a]]b] & "say ""hi"""')).toEqual({ k: 'bin', op: '&', l: { k: 'col', name: 'a]b' }, r: { k: 'str', v: 'say "hi"' } })
    expect(parse('if a > 1 and not b then 1 else 2')).toMatchObject({ k: 'if', c: { k: 'bin', op: 'and' } })
  })

  it('reports syntax errors', () => {
    expect(() => parse('')).toThrow(/empty/)
    expect(() => parse('1 +')).toThrow(/ends too early/)
    expect(() => parse('"open')).toThrow(/not closed/)
    expect(() => parse('[open')).toThrow(/not closed/)
    expect(() => parse('1 2')).toThrow(/Unexpected "2"/)
    expect(() => parse('if 1 then 2')).toThrow(/Expected "else"/)
    expect(() => parse('a; b')).toThrow(/Unexpected character ";"/)
    expect(() => parse('(' .repeat(500) + '1' + ')'.repeat(500))).toThrow(/nested too deeply/)
  })
})

describe('evaluating', () => {
  it('does arithmetic with blanks and division by zero as blank', () => {
    expect(evaluate('[amount] * 2 + 1')).toEqual([22, 41, null, 11, 41])
    expect(evaluate('[amount] / ([id] - 3)')).toEqual([-5.25, -20, null, 5, 10])
    expect(evaluate('2 ^ 3 - -1')).toEqual([9, 9, 9, 9, 9])
  })

  it('joins text and formats whole numbers without decimals', () => {
    expect(evaluate('TRIM([name]) & "#" & [id]')).toEqual(['Ann#1', 'bob#2', '#3', 'Cara#4', 'bob#5'])
    expect(evaluate('TEXT([amount])')).toEqual(['10.5', '20', null, '5', '20'])
  })

  it('compares and branches', () => {
    expect(evaluate('if [amount] > 10 then "hi" else if [amount] > 0 then "lo" else "none"')).toEqual(['hi', 'hi', 'none', 'lo', 'hi'])
    expect(evaluate('IF([city] = "Paris", 1, 0)')).toEqual([1, 0, 1, 0, 0])
    expect(evaluate('[amount] > "6"')).toEqual([true, true, null, false, true])
    expect(evaluate('ISBLANK([name]) or [id] = 4')).toEqual([false, false, true, true, false])
    expect(evaluate('COALESCE([name], "?")')).toEqual([' Ann ', 'bob', '?', 'Cara', 'bob'])
  })

  it('has text functions', () => {
    expect(evaluate('UPPER(LEFT([city], 3))')).toEqual(['PAR', 'LON', 'PAR', 'BER', 'LON'])
    expect(evaluate('MID([code], 3, 1)')).toEqual(['b', 'y', null, '', 'y'])
    expect(evaluate('LEN(RIGHT([city], 2)) + FIND("o", [city])')).toEqual([2, 4, 2, 2, 4])
    expect(evaluate('PROPER([city])')).toEqual(['Paris', 'London', 'Paris', 'Berlin', 'London'])
    expect(evaluate('SUBSTITUTE([code], "-", "")')).toEqual(['abc', 'xy', null, 'p', 'xy'])
    expect(evaluate('CONTAINS([code], "y") and STARTSWITH([code], "x") and ENDSWITH([code], "y")')).toEqual([false, true, null, false, true])
  })

  it('has number and date functions', () => {
    expect(evaluate('ROUND([amount] / 3, 1)')).toEqual([3.5, 6.7, null, 1.7, 6.7])
    expect(evaluate('MOD([id], 3) + ABS(-1) + MAX([id], 3)')).toEqual([5, 6, 4, 6, 8])
    expect(evaluate('YEAR([joined]) * 100 + MONTH([joined])')).toEqual([202401, 202402, null, 202312, 202402])
    expect(evaluate('WEEKDAY([joined])')).toEqual([6, 7, null, 1, 7])
    expect(evaluate('DAYS([joined], DATE(2024, 1, 1))')).toEqual([4, 40, null, -1, 40])
    expect(evaluate('TEXT([joined] + 1)')).toEqual(['2024-01-06', '2024-02-11', null, '2024-01-01', '2024-02-11'])
    expect(evaluate('QUARTER(DATEVALUE("2024-05-02"))')).toEqual([2, 2, 2, 2, 2])
  })

  it('checks names and argument counts', () => {
    expect(errorOf('[nope]')).toBe('Column "nope" not found.')
    expect(errorOf('nope + 1')).toBe('Column "nope" not found.')
    expect(errorOf('LEFT()')).toMatch(/LEFT\(\) takes 1 to 2 arguments, not 0/)
    expect(errorOf('YEAR([amount])')).toMatch(/Expected a date/)
    expect(errorOf('[joined] * 2')).toMatch(/date cannot be used as a number/)
  })
})

describe('injection attempts', () => {
  it('cannot call database functions that are not on the list', () => {
    for (const fn of ['read_csv("/etc/passwd")', 'getenv("HOME")', 'query("select 1")', 'read_parquet("x")', 'current_setting("x")', 'regexp_replace("a", "a", "b")', 'json_serialize_sql("select 1")']) {
      expect(errorOf(fn)).toMatch(/^Unknown function/)
    }
  })

  it('treats quotes in values as text and in names as part of the name', () => {
    expect(evaluate('"x\'); DROP TABLE people; --" & ""', 'weird')).toEqual(["x'); DROP TABLE people; --"])
    expect(evaluate('[we"ird]]]', 'weird')).toEqual(['v1'])
    expect(evaluate('[a; DROP TABLE people; --] * 2', 'weird')).toEqual([6])
    expect(evaluate("[x'y] & \"'\"", 'weird')).toEqual(["q'"])
    expect(db.run(sql`SELECT count(*) FROM people`).rows[0][0]).toBe(5)
  })

  it('never puts user text into the statement', () => {
    const compiled = compileExpression('"it\'s" & [name] & """ OR 1=1 --"', describeTable(db, 'people'))
    expect(compiled.ok).toBe(true)
    if (!compiled.ok) return
    expect(compiled.sql.text).not.toContain("it's")
    expect(compiled.sql.text).not.toContain('OR 1=1')
    expect(compiled.sql.params).toContain("it's")
  })

  it('rejects SQL syntax that is not part of the language', () => {
    expect(errorOf('1; DROP TABLE people')).toMatch(/Unexpected character ";"/)
    expect(errorOf('(SELECT 1)')).toMatch(/Unexpected|not found|Expected/)
    expect(errorOf("'text'")).toMatch(/Unexpected character "'"/)
    expect(errorOf('[id] -- comment')).toMatch(/Unexpected|ends too early|not found/)
    expect(errorOf('[id] /* x */')).toMatch(/Unexpected|ends too early/)
  })

  it('quotes odd column names and values everywhere in compiled steps', () => {
    const q = tableQuery('weird', [
      step({ type: 'rename', renames: [{ from: 'we"ird]', to: 'n"ew' }] }),
      step({ type: 'filter', group: { join: 'and', items: [{ column: 'n"ew', op: 'equals', value: "v1' OR '1'='1" }] } }),
    ])
    expect(run(db, q).rows).toEqual([])
    const ok = tableQuery('weird', [step({ type: 'filter', group: { join: 'and', items: [{ column: 'x\'y', op: 'contains', value: "q" }] } }), step({ type: 'addColumn', name: '"; DROP TABLE people; --', expression: '[x\'y] & "\'"' })])
    expect(run(db, ok).rows).toEqual([['v1', 3, 'q', "q'"]])
    const compiled = compileWith(db, q)
    expect(compiled.select(1)!.text).not.toContain("OR '1'='1")
    expect(db.run(sql`SELECT count(*) FROM people`).rows[0][0]).toBe(5)
  })
})
