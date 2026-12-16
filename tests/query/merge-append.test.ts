/**
 * Merge and append queries (Power Query style): every join kind on small tables, null keys,
 * duplicate keys, type mismatches, case/trim matching, fuzzy merges, nested-table columns with
 * Expand, append by name and by position, tables as targets, the match report, statement
 * snapshots and quoted identifiers.
 */
import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import { ident, inline, sql } from '../../src/data/db/sql'
import { compileQuery } from '../../src/query/compile'
import { describeStep } from '../../src/query/describe'
import { connectionsOf, dependentsOfConnections, refreshOrder } from '../../src/query/deps'
import { type JoinKind, type MergeMatch, type Query, readStep, referencedQueries, type StepBody } from '../../src/query/model'
import { openTestDb, type TestDb } from '../data/helpers'
import { compileWith, rowsOf, run, step, tableQuery } from './helpers'

let db: TestDb

const FIXTURE = `
  CREATE TABLE orders (id INTEGER, cust VARCHAR, amt DOUBLE);
  INSERT INTO orders VALUES (1, 'A', 10), (2, 'B', 20), (3, 'C', 30), (4, NULL, 40), (5, 'A', 50);
  CREATE TABLE customers (cust VARCHAR, name VARCHAR);
  INSERT INTO customers VALUES ('A', 'Ann'), ('B', 'Bob'), ('D', 'Dee'), (NULL, 'Nobody'), ('A', 'Ann2');
  CREATE TABLE codes (code VARCHAR, note VARCHAR);
  INSERT INTO codes VALUES (' 7', 'spaced'), ('007', 'padded'), ('x', 'text'), (NULL, 'blank'), ('7.5', 'decimal');
  CREATE TABLE numbers (num INTEGER, label VARCHAR);
  INSERT INTO numbers VALUES (7, 'seven'), (8, 'eight'), (NULL, 'none');
  CREATE TABLE decimals (num DOUBLE, label VARCHAR);
  INSERT INTO decimals VALUES (7.5, 'seven and a half');
  CREATE TABLE messy (cust VARCHAR, amt DOUBLE);
  INSERT INTO messy VALUES (' a ', 1), ('b', 2), ('B ', 3);
  CREATE TABLE companies (company VARCHAR);
  INSERT INTO companies VALUES ('Jon Smith'), ('Acme Corp.'), ('Zed Ltd'), ('Smith John');
  CREATE TABLE register (company VARCHAR, reg VARCHAR);
  INSERT INTO register VALUES ('John Smith', 'R1'), ('ACME Corporation', 'R2'), ('Globex', 'R3');
  CREATE TABLE north (Region VARCHAR, Sales DOUBLE, Rep VARCHAR);
  INSERT INTO north VALUES ('N', 1, 'Ann'), ('N', 2, 'Bob');
  CREATE TABLE south (sales DOUBLE, region VARCHAR, Units INTEGER);
  INSERT INTO south VALUES (3, 'S', 30);
  CREATE TABLE west (a VARCHAR, b DOUBLE);
  INSERT INTO west VALUES ('W', 4);
`
const KEY = 'k" ; DROP TABLE orders; --'
const VALUE = 'v); DELETE FROM orders; --'

beforeAll(async () => {
  db = await openTestDb()
  db.script(FIXTURE)
  // Names with semicolons cannot go through script(), which splits on them.
  db.run(sql`CREATE TABLE weird (${ident(KEY)} VARCHAR, ${ident(VALUE)} VARCHAR)`)
  db.run(sql`INSERT INTO weird VALUES ('A', 'alpha'), ('B', 'beta')`)
})

afterAll(() => db.close())

const customers = tableQuery('customers', [], 'q_customers', 'Customers')
const orders = (...steps: Parameters<typeof tableQuery>[1]) => tableQuery('orders', steps, 'q_orders', 'Orders')
const merge = (join: JoinKind, extra: Partial<Extract<StepBody, { type: 'merge' }>> = {}) =>
  step({ type: 'merge', queryId: 'q_customers', join, keys: [{ left: 'cust', right: 'cust' }], expand: ['name'], ...extra })

describe('join kinds (keys: cust; null keys match null keys; "A" twice on the right)', () => {
  it('left outer keeps every order, repeating those with two matches', () => {
    const out = run(db, orders(merge('left')), [customers])
    expect(out.columns).toEqual(['id', 'cust', 'amt', 'name'])
    expect(out.rows).toEqual([
      [1, 'A', 10, 'Ann'], [1, 'A', 10, 'Ann2'], [2, 'B', 20, 'Bob'], [3, 'C', 30, null], [4, null, 40, 'Nobody'], [5, 'A', 50, 'Ann'], [5, 'A', 50, 'Ann2'],
    ])
  })

  it('inner keeps only matches', () => {
    expect(run(db, orders(merge('inner')), [customers]).rows).toEqual([
      [1, 'A', 10, 'Ann'], [1, 'A', 10, 'Ann2'], [2, 'B', 20, 'Bob'], [4, null, 40, 'Nobody'], [5, 'A', 50, 'Ann'], [5, 'A', 50, 'Ann2'],
    ])
  })

  it('right outer keeps every customer; the unmatched one comes last with blank order columns', () => {
    expect(run(db, orders(merge('right')), [customers]).rows).toEqual([
      [1, 'A', 10, 'Ann'], [1, 'A', 10, 'Ann2'], [2, 'B', 20, 'Bob'], [4, null, 40, 'Nobody'], [5, 'A', 50, 'Ann'], [5, 'A', 50, 'Ann2'], [null, null, null, 'Dee'],
    ])
  })

  it('full outer keeps both sides', () => {
    const rows = run(db, orders(merge('full')), [customers]).rows
    expect(rows).toHaveLength(8)
    expect(rows).toContainEqual([3, 'C', 30, null])
    expect(rows.at(-1)).toEqual([null, null, null, 'Dee'])
  })

  it('left anti keeps orders without a customer, with the order columns only', () => {
    const out = run(db, orders(merge('anti')), [customers])
    expect(out.columns).toEqual(['id', 'cust', 'amt'])
    expect(out.rows).toEqual([[3, 'C', 30]])
  })

  it('right anti keeps customers without an order, with the chosen columns', () => {
    const out = run(db, orders(merge('rightAnti', { expand: ['cust', 'name'] })), [customers])
    expect(out.columns).toEqual(['id', 'cust', 'amt', 'Customers.cust', 'name'])
    expect(out.rows).toEqual([[null, null, null, 'D', 'Dee']])
  })

  it('a prefix names the added columns whose names are taken', () => {
    const out = run(db, orders(merge('inner', { expand: ['cust'], prefix: 'C' })), [customers])
    expect(out.columns).toEqual(['id', 'cust', 'amt', 'C.cust'])
  })

  it('several key pairs must all match', () => {
    const left = tableQuery('messy', [step({ type: 'transform', columns: ['cust'], op: 'trim' }), step({ type: 'transform', columns: ['cust'], op: 'upper' })], 'q_m', 'M')
    const both = step({ type: 'merge', queryId: 'q_customers', join: 'inner', keys: [{ left: 'cust', right: 'cust' }, { left: 'cust', right: 'name' }], expand: ['name'] })
    expect(run(db, { ...left, steps: [...left.steps, both] }, [customers]).rows).toEqual([])
  })
})

describe('key matching', () => {
  const messy = (match?: MergeMatch) => tableQuery('messy', [step({ type: 'merge', queryId: 'q_customers', join: 'left', keys: [{ left: 'cust', right: 'cust' }], expand: ['name'], ...(match ? { match } : {}) })], 'q_messy', 'Messy')

  it('compares text exactly by default', () => {
    expect(run(db, messy(), [customers]).rows.map((r) => r[2])).toEqual([null, null, null])
  })

  it('can ignore case and surrounding spaces', () => {
    expect(run(db, messy({ ignoreCase: true }), [customers]).rows.map((r) => r[2])).toEqual([null, 'Bob', null])
    expect(run(db, messy({ ignoreCase: true, trim: true }), [customers]).rows.map((r) => r[2])).toEqual(['Ann', 'Ann2', 'Bob', 'Bob'])
  })

  it('a number key against a text key compares the text read as a number (null matches null)', () => {
    const numbers = tableQuery('numbers', [], 'q_numbers', 'Numbers')
    const q = tableQuery('codes', [step({ type: 'merge', queryId: 'q_numbers', join: 'left', keys: [{ left: 'code', right: 'num' }], expand: ['label'] })], 'q_codes', 'Codes')
    expect(run(db, q, [numbers]).rows).toEqual([
      [' 7', 'spaced', 'seven'], ['007', 'padded', 'seven'], ['x', 'text', null], [null, 'blank', 'none'], ['7.5', 'decimal', null],
    ])
    // The other way round, and with decimals.
    const decimals = tableQuery('decimals', [], 'q_dec', 'Dec')
    const back = tableQuery('decimals', [step({ type: 'merge', queryId: 'q_codes2', join: 'inner', keys: [{ left: 'num', right: 'code' }], expand: ['note'] })], 'q_back', 'Back')
    expect(run(db, back, [decimals, tableQuery('codes', [], 'q_codes2', 'Codes2')]).rows).toEqual([[7.5, 'seven and a half', 'decimal']])
  })

  it('reports how many rows matched on each side', async () => {
    const compiled = compileWith(db, orders(merge('left')), [customers])
    const report = compiled.mergeReport(0)!
    expect(db.run(report.stats).rows[0]).toEqual([5, 4, 5, 4])
    expect(report.fuzzy).toBeNull()
    expect(compiled.mergeReport(-1)).toBeNull()
  })
})

describe('fuzzy merge', () => {
  const register = tableQuery('register', [], 'q_register', 'Register')
  const fuzzy = (threshold: number, extra: Partial<NonNullable<MergeMatch['fuzzy']>> = {}, join: JoinKind = 'left') =>
    tableQuery('companies', [step({ type: 'merge', queryId: 'q_register', join, keys: [{ left: 'company', right: 'company' }], expand: ['reg'], match: { fuzzy: { threshold, ...extra } } })], 'q_companies', 'Companies')
  const matched = (q: Query) => run(db, q, [register]).rows.map((r) => `${r[0]}→${r[1] ?? '-'}`)

  it('Jaro-Winkler: a high threshold takes close spellings only, a lower one more', () => {
    expect(matched(fuzzy(0.95))).toEqual(['Jon Smith→R1', 'Acme Corp.→-', 'Zed Ltd→-', 'Smith John→-'])
    expect(matched(fuzzy(0.85))).toEqual(['Jon Smith→R1', 'Acme Corp.→R2', 'Zed Ltd→-', 'Smith John→-'])
    expect(matched(fuzzy(1))).toEqual(['Jon Smith→-', 'Acme Corp.→-', 'Zed Ltd→-', 'Smith John→-'])
  })

  it('words in common, in any order', () => {
    expect(matched(fuzzy(0.99, { method: 'tokens' }))).toEqual(['Jon Smith→-', 'Acme Corp.→-', 'Zed Ltd→-', 'Smith John→R1'])
    expect(matched(fuzzy(0.3, { method: 'tokens' }))).toEqual(['Jon Smith→R1', 'Acme Corp.→R2', 'Zed Ltd→-', 'Smith John→R1'])
  })

  it('a threshold of 0 matches everything; at most N best matches per row', () => {
    expect(run(db, fuzzy(0), [register]).rows).toHaveLength(12)
    expect(matched(fuzzy(0, { maxMatches: 1 }))).toEqual(['Jon Smith→R1', 'Acme Corp.→R2', 'Zed Ltd→R2', 'Smith John→R2'])
  })

  it('reports the pairs it matched approximately, best first', () => {
    const compiled = compileWith(db, fuzzy(0.85), [register])
    const report = compiled.mergeReport(0)!
    expect(db.run(report.stats).rows[0]).toEqual([4, 2, 3, 2])
    const pairs = db.run(report.fuzzy!).rows
    expect(pairs.map((r) => [r[0], r[1]])).toEqual([['Jon Smith', 'John Smith'], ['Acme Corp.', 'ACME Corporation']])
    expect(pairs[0][2]).toBeGreaterThan(pairs[1][2] as number)
    expect(pairs[0][3]).toBe(2)
  })

  it('needs a text key pair', () => {
    const q = orders(step({ type: 'merge', queryId: 'q_orders2', join: 'left', keys: [{ left: 'id', right: 'id' }], expand: [], match: { fuzzy: { threshold: 0.8 } } }))
    expect(compileWith(db, q, [tableQuery('orders', [], 'q_orders2', 'O2')]).steps[0].error).toMatch(/text/)
  })
})

describe('nested table column and Expand', () => {
  const nested = (join: JoinKind) => orders(step({ type: 'merge', queryId: 'q_customers', join, keys: [{ left: 'cust', right: 'cust' }], expand: [], nested: 'Customers' }))

  it('puts the matching rows in one column, one row per order', () => {
    const compiled = compileWith(db, nested('left'), [customers])
    expect(compiled.columns!.map((c) => c.name)).toEqual(['id', 'cust', 'amt', 'Customers'])
    expect(compiled.columns![3].fields!.map((f) => f.name)).toEqual(['cust', 'name'])
    expect(rowsOf(db, compiled).rows).toEqual([
      [1, 'A', 10, 'Table (2 rows)'], [2, 'B', 20, 'Table (1 row)'], [3, 'C', 30, 'Table (0 rows)'], [4, null, 40, 'Table (1 row)'], [5, 'A', 50, 'Table (2 rows)'],
    ])
  })

  it('expanding gives the same rows as adding the columns directly, for every join kind', () => {
    for (const join of ['left', 'right', 'full', 'inner', 'rightAnti'] as JoinKind[]) {
      const expanded = nested(join)
      expanded.steps.push(step({ type: 'expand', column: 'Customers', columns: ['name'] }))
      expect(run(db, expanded, [customers]).rows, join).toEqual(run(db, orders(merge(join)), [customers]).rows)
    }
    const anti = nested('anti')
    anti.steps.push(step({ type: 'expand', column: 'Customers', columns: ['name'] }))
    expect(run(db, anti, [customers]).rows).toEqual([[3, 'C', 30, null]])
  })

  it('expands in place with an optional prefix; taken names get the column name as prefix', () => {
    const q = nested('inner')
    q.steps.push(step({ type: 'expand', column: 'Customers', columns: ['cust', 'name'] }))
    q.steps.push(step({ type: 'keepRows', mode: 'top', count: 1 }))
    const out = run(db, q, [customers])
    expect(out.columns).toEqual(['id', 'cust', 'amt', 'Customers.cust', 'name'])
    expect(out.rows).toEqual([[1, 'A', 10, 'A', 'Ann']])
    q.steps[1] = step({ type: 'expand', column: 'Customers', columns: ['name'], prefix: 'C' })
    expect(run(db, q, [customers]).columns).toEqual(['id', 'cust', 'amt', 'C.name'])
  })

  it('refuses to expand a column that is not a table, or with nothing chosen', () => {
    const q = orders(step({ type: 'expand', column: 'cust', columns: ['x'] }))
    expect(compileWith(db, q).steps[0].error).toMatch(/not a table column/)
    const none = nested('left')
    none.steps.push(step({ type: 'expand', column: 'Customers', columns: [] }))
    expect(compileWith(db, none, [customers]).steps[1].error).toMatch(/at least one column/)
  })
})

describe('append', () => {
  const south = tableQuery('south', [], 'q_south', 'South')
  const west = tableQuery('west', [], 'q_west', 'West')

  it('matches columns by name (without case), filling missing ones with blanks', () => {
    const out = run(db, tableQuery('north', [step({ type: 'append', queryIds: ['q_south', 'q_west'] })], 'q_north', 'North'), [south, west])
    expect(out.columns).toEqual(['Region', 'Sales', 'Rep', 'Units', 'a', 'b'])
    expect(out.rows).toEqual([
      ['N', 1, 'Ann', null, null, null], ['N', 2, 'Bob', null, null, null], ['S', 3, null, 30, null, null], [null, null, null, null, 'W', 4],
    ])
  })

  it('or by position, under the first table\'s names (types made common)', () => {
    const out = run(db, tableQuery('north', [step({ type: 'append', queryIds: ['q_south', 'q_west'], byPosition: true })], 'q_north', 'North'), [south, west])
    expect(out.columns).toEqual(['Region', 'Sales', 'Rep'])
    expect(out.rows).toEqual([['N', '1', 'Ann'], ['N', '2', 'Bob'], ['3', 'S', '30'], ['W', '4', null]])
  })

  it('reads data tables directly, as merge does', () => {
    const out = run(db, tableQuery('west', [step({ type: 'append', queryIds: ['@data-table:west'] })], 'q_w', 'W'))
    expect(out.rows).toEqual([['W', 4], ['W', 4]])
    const merged = run(db, orders(step({ type: 'merge', queryId: '@data-table:customers', join: 'inner', keys: [{ left: 'cust', right: 'cust' }], expand: ['cust'] })))
    expect(merged.columns).toEqual(['id', 'cust', 'amt', 'Table.cust'])
  })
})

describe('statements and names', () => {
  it('compiles to the same SQL (snapshot)', () => {
    const q = orders(step({ type: 'merge', queryId: 'q_customers', join: 'left', keys: [{ left: 'cust', right: 'cust' }], expand: ['name'], match: { ignoreCase: true, trim: true } }))
    const compiled = compileWith(db, q, [customers])
    expect(inline(compiled.select(0)!)).toMatchSnapshot()
    const fuzzy = orders(step({ type: 'merge', queryId: 'q_customers', join: 'full', keys: [{ left: 'cust', right: 'cust' }], expand: [], nested: 'T', match: { fuzzy: { threshold: 0.9, method: 'tokens', maxMatches: 2 } } }), step({ type: 'expand', column: 'T', columns: ['name'] }))
    expect(inline(compileWith(db, fuzzy, [customers]).select(1)!)).toMatchSnapshot()
    const append = orders(step({ type: 'append', queryIds: ['q_customers'], byPosition: true }))
    expect(inline(compileWith(db, append, [customers]).select(0)!)).toMatchSnapshot()
  })

  it('quotes hostile column and query names; values are parameters', () => {
    const key = KEY
    const value = VALUE
    const weird: Query = tableQuery('weird', [], 'q_weird', 'W"); DROP TABLE orders; --')
    const q = orders(step({ type: 'merge', queryId: 'q_weird', join: 'left', keys: [{ left: 'cust', right: key }], expand: [value, key], match: { fuzzy: { threshold: 0.5 } } }))
    const compiled = compileWith(db, q, [weird])
    const statement = compiled.select(0)!
    expect(statement.text).toContain('"k"" ; DROP TABLE orders; --"')
    expect(statement.text).not.toContain("'v); DELETE")
    expect(statement.params).toContain(0.5)
    const out = rowsOf(db, compiled)
    expect(out.columns).toEqual(['id', 'cust', 'amt', value, key])
    expect(out.rows[0]).toEqual([1, 'A', 10, 'alpha', 'A'])
    // Hostile names as the nested column, the expand prefix and the merged query's name for the prefix.
    const nested = orders(
      step({ type: 'merge', queryId: 'q_weird', join: 'inner', keys: [{ left: 'cust', right: key }], expand: [], nested: '"x"; DROP TABLE orders' }),
      step({ type: 'expand', column: '"x"; DROP TABLE orders', columns: [key], prefix: "'); DROP TABLE orders; --" }),
    )
    expect(run(db, nested, [weird]).columns).toEqual(['id', 'cust', 'amt', `'); DROP TABLE orders; --.${key}`])
    const prefixed = run(db, orders(step({ type: 'merge', queryId: 'q_weird', join: 'inner', keys: [{ left: 'cust', right: key }], expand: [value, key] }), step({ type: 'merge', queryId: 'q_weird', join: 'inner', keys: [{ left: 'cust', right: key }], expand: [value] })), [weird])
    expect(prefixed.columns.at(-1)).toBe(`W"); DROP TABLE orders; --.${value}`)
    expect(db.run({ text: 'SELECT count(*) FROM orders', params: [] } as never).rows[0][0]).toBe(5)
  })

  it('reads stored merge, append and expand steps, dropping what it does not know', () => {
    const merge = readStep({ id: 's1', type: 'merge', queryId: 'q', join: 'rightAnti', keys: [{ left: 'a', right: 'b' }], expand: ['x'], nested: 'T', match: { ignoreCase: true, trim: 'yes', fuzzy: { threshold: 3, method: 'tokens', maxMatches: 0 }, evil: 1 } })
    expect(merge).toEqual({ id: 's1', type: 'merge', queryId: 'q', join: 'rightAnti', keys: [{ left: 'a', right: 'b' }], expand: ['x'], nested: 'T', match: { ignoreCase: true, fuzzy: { threshold: 1, method: 'tokens', maxMatches: 1 } } })
    expect(readStep({ id: 's2', type: 'append', queryIds: ['a', '@data-table:t'], byPosition: true })).toEqual({ id: 's2', type: 'append', queryIds: ['a', '@data-table:t'], byPosition: true })
    expect(readStep({ id: 's3', type: 'expand', column: 'T', columns: ['x', 1], prefix: 'P' })).toEqual({ id: 's3', type: 'expand', column: 'T', columns: ['x'], prefix: 'P' })
    expect(readStep({ id: 's4', type: 'expand', columns: [] })).toBeNull()
    expect(readStep({ id: 's5', type: 'merge', queryId: 'q', join: 'sideways', keys: [], expand: [] })).toMatchObject({ join: 'left' })
  })

  it('describes the steps in words', () => {
    const name = (id: string) => (id === 'q' ? 'Customers' : id)
    expect(describeStep(step({ type: 'merge', queryId: 'q', join: 'anti', keys: [{ left: 'a', right: 'b' }], expand: [], nested: 'T', match: { ignoreCase: true, fuzzy: { threshold: 0.8, maxMatches: 1 } } }), name))
      .toBe('Merge with "Customers" (Left anti) on [a] = [b] (ignoring case, fuzzy ≥ 0.8 (Jaro-Winkler, best 1)), as table column [T]')
    expect(describeStep(step({ type: 'append', queryIds: ['q'], byPosition: true }), name)).toBe('Append "Customers" (columns by position)')
    expect(describeStep(step({ type: 'expand', column: 'T', columns: ['x', 'y'], prefix: 'T' }))).toBe('Expand [T]: [x], [y] with prefix "T"')
  })
})

describe('dependencies', () => {
  const q = (id: string, steps: Query['steps'], source: Query['source'] = { kind: 'data-table', tableId: 't' }): Query => ({ id, name: id, source, steps, destination: { kind: 'none' } })

  it('records merged and appended queries, not tables; tables of a connection make the query refresh with it', () => {
    const a = q('a', [], { kind: 'connection', connectionId: 'c1' })
    const b = q('b', [step({ type: 'merge', queryId: 'a', join: 'left', keys: [], expand: [] }), step({ type: 'append', queryIds: ['@data-table:t', '@connection:c2'] })])
    expect(referencedQueries(b)).toEqual(['a'])
    expect(connectionsOf([a, b], b).sort()).toEqual(['c1', 'c2'])
    expect(dependentsOfConnections([a, b], ['c2'])).toEqual(['b'])
    expect(refreshOrder([b, a], ['a']).order).toEqual(['a', 'b'])
  })

  it('refuses a merge that closes a circle', () => {
    const a = q('a', [step({ type: 'merge', queryId: 'b', join: 'left', keys: [{ left: 'x', right: 'x' }], expand: [] })])
    const b = q('b', [step({ type: 'append', queryIds: ['a'] })])
    expect(refreshOrder([a, b], ['a']).cyclic.sort()).toEqual(['a', 'b'])
    const compiled = compileQuery(a, { source: () => ({ rows: { text: 'SELECT 1 AS x, 0 AS __sa_ord', params: [] }, columns: [{ name: 'x', type: 'INTEGER', kind: 'number' }] }), query: (id) => (id === 'a' ? a : b) })
    expect(compiled.steps[0].error).toMatch(/circle/)
  })
})
