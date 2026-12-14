import { afterAll, describe, expect, it } from 'vitest'
import { bindArguments, checkAst, guardSelect, tokenize } from '../../src/data/db/guard'
import { openTestDb, SALES_FIXTURE, type TestDb } from './helpers'

const db: TestDb = await openTestDb()
db.script(SALES_FIXTURE)

afterAll(() => db.close())

const reason = (query: string) => {
  const result = guardSelect(query)
  return result.ok ? null : result.reason
}

describe('statement guard (lexical)', () => {
  it('accepts SELECT and WITH', () => {
    expect(guardSelect('select region, sum(amount) from sales group by 1 order by 2 desc')).toEqual({ ok: true, statement: 'select region, sum(amount) from sales group by 1 order by 2 desc' })
    expect(guardSelect('  WITH t AS (SELECT 1 AS x) SELECT * FROM t ;  ')).toEqual({ ok: true, statement: 'WITH t AS (SELECT 1 AS x) SELECT * FROM t' })
    expect(reason('SELECT * FROM $1 WHERE qty > $2')).toBeNull()
    expect(reason("select 'DROP TABLE x; COPY' as words, \"update\" from sales")).toBeNull()
    expect(reason('select * replace (upper(region) as region) from sales -- drop table')).toBeNull()
    expect(reason('select /* ; delete */ 1')).toBeNull()
    expect(reason('select $$a;b$$, $tag$ c;d $tag$')).toBeNull()
  })

  it.each([
    ['', /empty/],
    ['   ;', /empty/],
    ['DROP TABLE sales', /start with SELECT/],
    ['INSERT INTO sales SELECT * FROM sales', /start with SELECT/],
    ['UPDATE sales SET qty = 0', /start with SELECT/],
    ['DELETE FROM sales', /start with SELECT/],
    ["ATTACH 'x.db'", /start with SELECT/],
    ["COPY sales TO 'out.csv'", /start with SELECT/],
    ['INSTALL httpfs', /start with SELECT/],
    ['LOAD httpfs', /start with SELECT/],
    ["PRAGMA database_list", /start with SELECT/],
    ["SET enable_external_access = true", /start with SELECT/],
    ['CREATE TABLE x AS SELECT 1', /start with SELECT/],
    ['EXPLAIN SELECT 1', /start with SELECT/],
    ['(SELECT 1)', /start with SELECT/],
    ['FROM sales', /start with SELECT/],
    ['SELECT 1; DROP TABLE sales', /one statement/],
    ['SELECT 1; SELECT 2', /one statement/],
    ['SELECT 1;;DROP TABLE sales;', /one statement/],
    ["SELECT * FROM read_csv('/etc/passwd')", /read_csv\(\) is not allowed/],
    ["SELECT * FROM read_parquet('https://example.com/x.parquet')", /read_parquet\(\) is not allowed/],
    ["SELECT * FROM READ_JSON_AUTO ('x')", /not allowed/],
    ["SELECT * FROM parquet_scan('x')", /not allowed/],
    ["SELECT * FROM glob('*')", /not allowed/],
    ["SELECT * FROM query('drop table sales')", /not allowed/],
    ["SELECT * FROM query_table('sales')", /not allowed/],
    ["SELECT getenv('HOME')", /not allowed/],
    ['SELECT * FROM duckdb_settings()', /not allowed/],
    ["SELECT * FROM 'data.csv'", /Reading files/],
    ["SELECT * FROM sales JOIN 'https://example.com/x.csv' ON true", /Reading files/],
    ['WITH x AS (DELETE FROM sales RETURNING *) SELECT * FROM x', /DELETE is not allowed/],
    ['SELECT * FROM sales WHERE qty > ?', /\$1/],
    ['SELECT 1 -- ok\n; ATTACH \'x\'', /one statement/],
    ["SELECT 'unclosed", /not closed/],
    ['SELECT "unclosed', /not closed/],
    ['SELECT /* unclosed', /not closed/],
    ['SELECT $$ unclosed', /not closed/],
    ['SELECT $x', /argument number/],
    ['SELECT 1\0', /cannot be used/],
  ])('rejects %j', (query, expected) => {
    expect(reason(query)).toMatch(expected)
  })

  it('is not fooled by comments or case', () => {
    expect(reason('/* SELECT */ drop table sales')).toMatch(/start with SELECT/)
    expect(reason('select 1 /* */ ; /* */ drop table sales')).toMatch(/one statement/)
    expect(reason('SeLeCt * FrOm ReAd_CsV(\'x\')')).toMatch(/not allowed/)
    expect(reason('select * from read_csv/**/(\'x\')')).toMatch(/not allowed/)
    // A nested comment does not end at the first close marker.
    expect(reason('select 1 /* a /* b */ ; drop table sales */')).toBeNull()
  })

  it('tokenizes placeholders and dollar-quoted text apart', () => {
    const tokens = tokenize('select $1, $12, $$ $3 $$')
    expect(Array.isArray(tokens) && tokens.filter((t) => t.kind === 'placeholder').map((t) => t.text)).toEqual(['$1', '$12'])
  })
})

describe('argument binding', () => {
  it('replaces table arguments with quoted names and values with parameters', () => {
    const bound = bindArguments('select * from $1 where qty > $2 and note <> \'$3\' and x = $2', [
      { kind: 'table', name: '__arg_1' },
      { kind: 'value', value: 5 },
    ])
    expect(bound).toMatchObject({ ok: true })
    if (!bound.ok) return
    expect(bound.sql.text).toBe('select * from "__arg_1" where qty > ? and note <> \'$3\' and x = ?')
    expect(bound.sql.params).toEqual([5, 5])
  })

  it('never writes a value into the text', () => {
    const bound = bindArguments('select $1', [{ kind: 'value', value: "1; DROP TABLE sales; --" }])
    expect(bound.ok && bound.sql.text).toBe('select ?')
    expect(bound.ok && db.run(bound.sql).rows).toEqual([['1; DROP TABLE sales; --']])
  })

  it('reports a missing argument', () => {
    const bound = bindArguments('select * from $2', [{ kind: 'value', value: 1 }])
    expect(bound).toEqual({ ok: false, reason: 'The query uses $2, but only 1 argument was given.' })
  })
})

// Needs DuckDB's json extension (downloaded by the database on first use); skipped when offline.
describe.skipIf(!db.canSerialize)('statement guard (parse tree)', () => {
  const check = (query: string, allowed: string[] = ['sales']) => checkAst(db.serialize(query), allowed)

  it('accepts queries over the allowed tables', () => {
    expect(check('select region, sum(amount) from sales group by 1')).toBeNull()
    expect(check('SELECT * FROM Sales s JOIN sales t ON s.qty = t.qty')).toBeNull()
    expect(check('with a as (select * from sales), b as (select * from a) select * from b where qty in (select qty from a)')).toBeNull()
    expect(check('select * from range(10) r(i), (values (1), (2)) v(x)')).toBeNull()
    expect(check('select * from sales union all select * from sales')).toBeNull()
    expect(check('select 1')).toBeNull()
    expect(check('select * from "__arg_1"', ['__arg_1'])).toBeNull()
  })

  it.each([
    ['select * from secrets', /no data table named "secrets"/],
    ['select * from main.sales', /by name only/],
    ['select * from memory.main.sales', /by name only/],
    ["select * from 'file.csv'", /no data table named "file.csv"/],
    ['select * from sales, "https://example.com/data.parquet"', /no data table named/],
    ["select * from read_csv('x.csv')", /read_csv\(\) is not allowed/],
    ["select * from sales where qty in (select a from read_text('/etc/hosts') t(a))", /read_text\(\) is not allowed/],
    ['select * from duckdb_tables()', /duckdb_tables\(\) is not allowed/],
    ["select * from query('select 1')", /query\(\) is not allowed/],
    ["select getenv('HOME')", /getenv\(\) is not allowed/],
    ['select * from information_schema.tables', /by name only/],
    ['select * from sqlite_master', /no data table named/],
  ])('rejects %j', (query, expected) => {
    expect(check(query)).toMatch(expected)
  })

  it('rejects anything that is not a SELECT', () => {
    for (const query of ['drop table sales', "attach 'x.db'", 'insert into sales select * from sales', "copy sales to 'x.csv'", 'install httpfs', 'pragma version']) {
      expect(check(query), query).not.toBeNull()
    }
    expect(check('select 1; select 2')).toMatch(/one statement/)
    expect(check('select from where')).not.toBeNull()
    expect(checkAst('not json', [])).toMatch(/could not be checked/)
  })

  it('lets a WITH name shadow nothing dangerous', () => {
    // The name is defined by the query itself, so reading it reads the query's own rows.
    expect(check('with "file.csv" as (select 1 as x) select * from "file.csv"')).toBeNull()
  })

  it('refuses WITH and table names that look like paths or addresses, in any scope', () => {
    // The WITH name is defined in one sub-query, the "table" read in another, where DuckDB would fetch it.
    expect(check('select * from (with "https://evil.example/x.csv" as (select 1 as a) select a from "https://evil.example/x.csv") t, "https://evil.example/x.csv"')).toMatch(/cannot be a WITH name/)
    expect(check('with "/etc/hosts" as (select 1) select * from "/etc/hosts"')).toMatch(/cannot be a WITH name/)
    expect(check('with "c:\\x.csv" as (select 1) select 1')).toMatch(/cannot be a WITH name/)
    expect(check('select * from "data/x.csv"', ['data/x.csv'])).toMatch(/files and web addresses/)
  })
})
