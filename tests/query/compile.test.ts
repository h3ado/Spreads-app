import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import type { Query } from '../../src/query/model'
import { openTestDb, SALES_FIXTURE, type TestDb } from '../data/helpers'
import { compileWith, PEOPLE_FIXTURE, rowsOf, run, step, tableQuery } from './helpers'

let db: TestDb

beforeAll(async () => {
  db = await openTestDb()
  db.script(PEOPLE_FIXTURE)
  db.script(SALES_FIXTURE)
})

afterAll(() => db.close())

const people = (...steps: Parameters<typeof tableQuery>[1]) => tableQuery('people', steps)
const ids = (rows: unknown[][]) => rows.map((r) => r[0])

describe('source', () => {
  it('reads the table in insertion order with its columns', () => {
    const out = run(db, people())
    expect(out.columns).toEqual(['id', 'name', 'city', 'amount', 'joined', 'code'])
    expect(ids(out.rows)).toEqual([1, 2, 3, 4, 5])
    expect(out.rows[0]).toEqual([1, ' Ann ', 'Paris', 10.5, '2024-01-05', 'a-b-c'])
  })

  it('reports a missing source on the source, and blocks every step', () => {
    const compiled = compileWith(db, tableQuery('nope', [step({ type: 'sort', keys: [{ column: 'x' }] })]))
    expect(compiled.sourceError).toMatch(/no table "nope"/)
    expect(compiled.steps[0].blocked).toBe(true)
    expect(compiled.select(0)).toBeNull()
    expect(compiled.error).toMatch(/^Source:/)
  })
})

describe('filter rows', () => {
  const filter = (items: unknown[], join: 'and' | 'or' = 'and') => run(db, people(step({ type: 'filter', group: { join, items: items as never } })))

  it('equals ignores case for text unless asked', () => {
    expect(ids(filter([{ column: 'city', op: 'equals', value: 'LONDON' }]).rows)).toEqual([2, 5])
    expect(ids(filter([{ column: 'city', op: 'equals', value: 'LONDON', caseSensitive: true }]).rows)).toEqual([])
    expect(ids(filter([{ column: 'amount', op: 'equals', value: 20 }]).rows)).toEqual([2, 5])
    expect(ids(filter([{ column: 'amount', op: 'equals', value: '20' }]).rows)).toEqual([2, 5])
  })

  it('does not equal keeps blanks', () => {
    expect(ids(filter([{ column: 'city', op: 'notEquals', value: 'paris' }]).rows)).toEqual([2, 4, 5])
    expect(ids(filter([{ column: 'name', op: 'notEquals', value: 'bob' }]).rows)).toEqual([1, 3, 4])
  })

  it('contains, begins, ends and their negation', () => {
    expect(ids(filter([{ column: 'name', op: 'contains', value: 'A' }]).rows)).toEqual([1, 4])
    expect(ids(filter([{ column: 'name', op: 'notContains', value: 'o' }]).rows)).toEqual([1, 3, 4])
    expect(ids(filter([{ column: 'city', op: 'beginsWith', value: 'par' }]).rows)).toEqual([1, 3])
    expect(ids(filter([{ column: 'code', op: 'endsWith', value: '-y' }]).rows)).toEqual([2, 5])
  })

  it('compares numbers and dates, between is inclusive', () => {
    expect(ids(filter([{ column: 'amount', op: 'gt', value: 10 }]).rows)).toEqual([1, 2, 5])
    expect(ids(filter([{ column: 'amount', op: 'lte', value: 10.5 }]).rows)).toEqual([1, 4])
    expect(ids(filter([{ column: 'amount', op: 'between', value: 5, value2: 10.5 }]).rows)).toEqual([1, 4])
    expect(ids(filter([{ column: 'joined', op: 'gte', value: '2024-01-05' }]).rows)).toEqual([1, 2, 5])
    expect(ids(filter([{ column: 'joined', op: 'lt', value: '2024-01-01' }]).rows)).toEqual([4])
  })

  it('blank and not blank', () => {
    expect(ids(filter([{ column: 'name', op: 'blank' }]).rows)).toEqual([3])
    expect(ids(filter([{ column: 'amount', op: 'notBlank' }]).rows)).toEqual([1, 2, 4, 5])
  })

  it('AND / OR groups nest', () => {
    const out = filter([
      { column: 'city', op: 'equals', value: 'paris' },
      { join: 'and', items: [{ column: 'city', op: 'equals', value: 'london' }, { column: 'id', op: 'gt', value: 4 }] },
    ], 'or')
    expect(ids(out.rows)).toEqual([1, 3, 5])
    expect(ids(filter([]).rows)).toEqual([1, 2, 3, 4, 5])
  })

  it('a filter on a removed column is an error on that step', () => {
    const compiled = compileWith(db, people(
      step({ type: 'removeColumns', columns: ['city'] }),
      step({ type: 'filter', group: { join: 'and', items: [{ column: 'city', op: 'equals', value: 'Paris' }] } }, 'Paris only'),
      step({ type: 'sort', keys: [{ column: 'id', descending: true }] }),
    ))
    expect(compiled.steps.map((s) => s.error)).toEqual([null, 'Column "city" not found.', null])
    expect(compiled.steps[2].blocked).toBe(true)
    expect(compiled.error).toBe('Paris only: Column "city" not found.')
    expect(compiled.firstError).toBe(1)
    expect(compiled.select(0)).not.toBeNull()
    expect(compiled.select(1)).toBeNull()
    expect(compiled.select(2)).toBeNull()
  })
})

describe('columns', () => {
  it('keeps, removes and reorders', () => {
    expect(run(db, people(step({ type: 'keepColumns', columns: ['name', 'id'] }))).columns).toEqual(['id', 'name'])
    expect(run(db, people(step({ type: 'removeColumns', columns: ['code', 'joined', 'amount'] }))).columns).toEqual(['id', 'name', 'city'])
    expect(run(db, people(step({ type: 'reorderColumns', columns: ['code', 'name'] }))).columns).toEqual(['code', 'name', 'id', 'city', 'amount', 'joined'])
    const compiled = compileWith(db, people(step({ type: 'removeColumns', columns: ['id', 'name', 'city', 'amount', 'joined', 'code'] })))
    expect(compiled.steps[0].error).toMatch(/At least one column/)
  })

  it('renames, and refuses a name that is taken', () => {
    const out = run(db, people(step({ type: 'rename', renames: [{ from: 'name', to: 'Who' }, { from: 'city', to: 'Town "x"' }] })))
    expect(out.columns).toEqual(['id', 'Who', 'Town "x"', 'amount', 'joined', 'code'])
    expect(out.rows[1].slice(0, 3)).toEqual([2, 'bob', 'london'])
    const clash = compileWith(db, people(step({ type: 'rename', renames: [{ from: 'name', to: 'CITY' }] })))
    expect(clash.steps[0].error).toMatch(/two columns named/)
    const later = compileWith(db, people(step({ type: 'rename', renames: [{ from: 'name', to: 'who' }] }), step({ type: 'keepColumns', columns: ['name'] })))
    expect(later.steps[1].error).toBe('Column "name" not found.')
  })
})

describe('change type', () => {
  const raw = (...steps: Parameters<typeof tableQuery>[1]) => tableQuery('raw', steps)

  it('parses numbers with the locale, percentages, and counts failures', () => {
    const q = raw(step({ type: 'changeType', changes: [{ column: 'num_text', to: 'number' }, { column: 'de_num', to: 'number' }], locale: { decimal: ',', dateOrder: 'dmy' } }))
    const compiled = compileWith(db, q)
    const out = rowsOf(db, compiled)
    // read with a comma decimal: "1.234,5" -> 1234.5, and "1,234.5" -> 1.2345 (the dot is a thousands separator)
    expect(out.rows.map((r) => r[2])).toEqual([1234.5, 7.25, null, null, null])
    expect(out.rows.map((r) => r[1])).toEqual([1.2345, 0.12, null, null, null])
    expect(out.types.slice(1, 3)).toEqual(['DOUBLE', 'DOUBLE'])
    const errors = db.run(compiled.errorCounts(0)!).rows[0]
    // num_text: "1,234.5" parses, "oops" fails, "" is blank (not an error); de_num: "x" fails
    expect(errors).toEqual([1, 1])
    const dot = run(db, raw(step({ type: 'changeType', changes: [{ column: 'num_text', to: 'number' }, { column: 'de_num', to: 'integer' }], locale: { decimal: '.', dateOrder: 'mdy' } })))
    expect(dot.rows.map((r) => r[1])).toEqual([1234.5, 0.12, null, null, null])
    expect(dot.rows.map((r) => r[2])).toEqual([1, 725, null, null, null])
  })

  it('parses dates by the day order, booleans, and serial numbers', () => {
    const out = run(db, raw(step({ type: 'changeType', changes: [{ column: 'dmy', to: 'date' }, { column: 'flag', to: 'boolean' }, { column: 'serial', to: 'date' }], locale: { decimal: '.', dateOrder: 'dmy' } })))
    // The last one is a date serial read as text (a date cell in a column that also holds text).
    expect(out.rows.map((r) => r[3])).toEqual(['2024-03-05', '2023-12-31', null, '2024-02-29', '2024-01-01'])
    expect(out.rows.map((r) => r[4])).toEqual([true, false, null, true, null])
    expect(out.rows.map((r) => r[5])).toEqual(['2024-01-01', '2024-01-01', null, '1899-12-31', null])
    const mdy = run(db, raw(step({ type: 'changeType', changes: [{ column: 'dmy', to: 'date' }, { column: 'serial', to: 'datetime' }], locale: { decimal: '.', dateOrder: 'mdy' } })))
    expect(mdy.rows.map((r) => r[3])).toEqual(['2024-05-03', null, null, '2024-02-29', '2024-01-01'])
    expect(mdy.rows[1][5]).toBe('2024-01-01 12:00:00')
  })

  it('turns numbers and dates into text', () => {
    const out = run(db, people(step({ type: 'changeType', changes: [{ column: 'amount', to: 'text' }, { column: 'joined', to: 'text' }, { column: 'id', to: 'number' }] })))
    expect(out.rows.map((r) => r[3])).toEqual(['10.5', '20', null, '5', '20'])
    expect(out.rows[0][4]).toBe('2024-01-05')
    expect(out.types).toEqual(['DOUBLE', 'VARCHAR', 'VARCHAR', 'VARCHAR', 'VARCHAR', 'VARCHAR'])
  })
})

describe('split and merge columns', () => {
  it('splits at each delimiter into N columns, in place', () => {
    const out = run(db, people(step({ type: 'split', column: 'code', mode: 'delimiter', delimiter: '-', at: 'each', parts: 3 }), step({ type: 'keepColumns', columns: ['id', 'code.1', 'code.2', 'code.3'] })))
    expect(out.columns).toEqual(['id', 'code.1', 'code.2', 'code.3'])
    expect(out.rows).toEqual([[1, 'a', 'b', 'c'], [2, 'x', 'y', null], [3, null, null, null], [4, 'p', null, null], [5, 'x', 'y', null]])
  })

  it('splits at the left-most and right-most delimiter', () => {
    const left = run(db, people(step({ type: 'split', column: 'code', mode: 'delimiter', delimiter: '-', at: 'left' }), step({ type: 'keepColumns', columns: ['code.1', 'code.2'] })))
    expect(left.rows.slice(0, 4)).toEqual([['a', 'b-c'], ['x', 'y'], [null, null], ['p', null]])
    const right = run(db, people(step({ type: 'split', column: 'code', mode: 'delimiter', delimiter: '-', at: 'right' }), step({ type: 'keepColumns', columns: ['code.1', 'code.2'] })))
    expect(right.rows.slice(0, 4)).toEqual([['a-b', 'c'], ['x', 'y'], [null, null], ['p', null]])
  })

  it('splits by number of characters', () => {
    const out = run(db, people(step({ type: 'split', column: 'code', mode: 'chars', chars: 2, parts: 3 }), step({ type: 'keepColumns', columns: ['code.1', 'code.2', 'code.3'] })))
    expect(out.rows[0]).toEqual(['a-', 'b-', 'c'])
    expect(out.rows[3]).toEqual(['p', null, null])
  })

  it('splits into rows, keeping row order and blank rows', () => {
    const out = run(db, people(step({ type: 'split', column: 'code', mode: 'delimiter', delimiter: '-', at: 'each', intoRows: true }), step({ type: 'keepColumns', columns: ['id', 'code'] })))
    expect(out.rows).toEqual([[1, 'a'], [1, 'b'], [1, 'c'], [2, 'x'], [2, 'y'], [3, null], [4, 'p'], [5, 'x'], [5, 'y']])
    const chars = run(db, people(step({ type: 'split', column: 'code', mode: 'chars', chars: 2, intoRows: true }), step({ type: 'keepColumns', columns: ['id', 'code'] }), step({ type: 'keepRows', mode: 'top', count: 3 })))
    expect(chars.rows).toEqual([[1, 'a-'], [1, 'b-'], [1, 'c']])
  })

  it('merges columns with a separator, skipping blanks', () => {
    const out = run(db, people(step({ type: 'mergeColumns', columns: ['name', 'city', 'id'], separator: ' / ', name: 'Label' })))
    expect(out.columns).toEqual(['Label', 'amount', 'joined', 'code'])
    expect(out.rows.map((r) => r[0])).toEqual([' Ann  / Paris / 1', 'bob / london / 2', 'Paris / 3', 'Cara / Berlin / 4', 'bob / london / 5'])
  })
})

describe('unpivot and pivot', () => {
  it('unpivots selected columns, dropping blanks, row by row', () => {
    const out = run(db, people(step({ type: 'keepColumns', columns: ['id', 'name', 'city'] }), step({ type: 'unpivot', columns: ['name', 'city'], mode: 'selected', attribute: 'Field', value: 'Text' }), step({ type: 'keepRows', mode: 'top', count: 6 })))
    expect(out.columns).toEqual(['id', 'Field', 'Text'])
    expect(out.rows).toEqual([[1, 'name', ' Ann '], [1, 'city', 'Paris'], [2, 'name', 'bob'], [2, 'city', 'london'], [3, 'city', 'Paris'], [4, 'name', 'Cara']])
  })

  it('unpivots other columns; mixed types become text', () => {
    const out = run(db, people(step({ type: 'keepColumns', columns: ['id', 'name', 'amount'] }), step({ type: 'unpivot', columns: ['id'], mode: 'other', attribute: 'A', value: 'V' }), step({ type: 'keepRows', mode: 'top', count: 3 })))
    expect(out.types).toEqual(['INTEGER', 'VARCHAR', 'VARCHAR'])
    expect(out.rows).toEqual([[1, 'name', ' Ann '], [1, 'amount', '10.5'], [2, 'name', 'bob']])
  })

  it('pivots a column into new columns with an aggregate', () => {
    const q = tableQuery('sales', [
      step({ type: 'keepColumns', columns: ['region', 'product', 'amount'] }),
      step({ type: 'pivot', column: 'product', valueColumn: 'amount', aggregate: 'sum', values: ['Apple', 'Pear', 'Kiwi'] }),
    ])
    const out = run(db, q)
    expect(out.columns).toEqual(['region', 'Apple', 'Pear', 'Kiwi'])
    // East: Apple 20+30+10 = 60, Pear 20; West: Apple 40+60 = 100, Pear 140
    expect(out.rows).toEqual([['East', 60, 20, null], ['West', 100, 140, null]])
    const counted = run(db, tableQuery('sales', [step({ type: 'keepColumns', columns: ['region', 'product'] }), step({ type: 'pivot', column: 'region', valueColumn: 'product', aggregate: 'countRows', values: ['East', 'West'] })]))
    expect(counted.rows).toEqual([[4, 4]])
  })

  it('lists distinct values of a column for the pivot picker', () => {
    const compiled = compileWith(db, tableQuery('sales', []))
    expect(db.run(compiled.distinct(-1, 'product')!).rows.map((r) => r[0])).toEqual(['Apple', 'Pear'])
    expect(db.run(compiled.distinct(-1, 'qty')!).rows.map((r) => r[0])).toEqual(['1', '2', '3', '4', '5', '6'])
  })
})

describe('group by and remove duplicates', () => {
  it('groups by several keys with every aggregate, in first-seen order', () => {
    const out = run(db, tableQuery('sales', [step({
      type: 'groupBy', keys: ['region', 'product'], aggregates: [
        { name: 'Rows', op: 'countRows' }, { name: 'Total', op: 'sum', column: 'amount' }, { name: 'Avg qty', op: 'avg', column: 'qty' },
        { name: 'First', op: 'min', column: 'day' }, { name: 'Last', op: 'max', column: 'day' }, { name: 'Prices', op: 'countDistinct', column: 'price' }, { name: 'N', op: 'count', column: 'qty' },
      ],
    })]))
    expect(out.columns).toEqual(['region', 'product', 'Rows', 'Total', 'Avg qty', 'First', 'Last', 'Prices', 'N'])
    expect(out.rows).toEqual([
      ['East', 'Apple', 3, 60, 2, '2024-01-05', '2024-04-16', 1, 3],
      ['East', 'Pear', 1, 20, 1, '2024-01-20', '2024-01-20', 1, 1],
      ['West', 'Apple', 2, 100, 5, '2024-02-11', '2025-01-02', 1, 2],
      ['West', 'Pear', 2, 140, 3.5, '2024-03-01', '2024-04-15', 1, 2],
    ])
    expect(out.types).toEqual(['VARCHAR', 'VARCHAR', 'BIGINT', 'DOUBLE', 'DOUBLE', 'DATE', 'DATE', 'BIGINT', 'BIGINT'])
  })

  it('groups everything into one row without keys', () => {
    expect(run(db, tableQuery('sales', [step({ type: 'groupBy', keys: [], aggregates: [{ name: 'Total', op: 'sum', column: 'amount' }] })])).rows).toEqual([[320]])
  })

  it('removes duplicates keeping the first row', () => {
    expect(ids(run(db, people(step({ type: 'removeDuplicates', columns: ['name', 'city'] }))).rows)).toEqual([1, 2, 3, 4])
    expect(ids(run(db, people(step({ type: 'removeDuplicates', columns: [] }))).rows)).toEqual([1, 2, 3, 4, 5])
    expect(run(db, people(step({ type: 'keepColumns', columns: ['city'] }), step({ type: 'removeDuplicates', columns: [] }))).rows).toEqual([['Paris'], ['london'], ['Berlin']])
  })
})

describe('cleaning values', () => {
  it('fills down and up', () => {
    const down = run(db, people(step({ type: 'fill', columns: ['name', 'amount'], direction: 'down' })))
    expect(down.rows[2].slice(0, 4)).toEqual([3, 'bob', 'Paris', 20])
    const up = run(db, people(step({ type: 'fill', columns: ['name'], direction: 'up' })))
    expect(up.rows[2][1]).toBe('Cara')
  })

  it('replaces whole values and parts of text', () => {
    const exact = run(db, people(step({ type: 'replace', columns: ['city'], find: 'LONDON', replace: 'London', match: 'exact' })))
    expect(exact.rows.map((r) => r[2])).toEqual(['Paris', 'London', 'Paris', 'Berlin', 'London'])
    const caseSensitive = run(db, people(step({ type: 'replace', columns: ['city'], find: 'LONDON', replace: 'London', match: 'exact', caseSensitive: true })))
    expect(caseSensitive.rows[1][2]).toBe('london')
    const part = run(db, people(step({ type: 'replace', columns: ['code'], find: '-', replace: '+', match: 'contains' })))
    expect(part.rows.map((r) => r[5])).toEqual(['a+b+c', 'x+y', null, 'p', 'x+y'])
    const regexChars = run(db, people(step({ type: 'replace', columns: ['city'], find: 'P.R', replace: '\\1$0', match: 'contains' })))
    expect(regexChars.rows[0][2]).toBe('Paris')
    const ci = run(db, people(step({ type: 'replace', columns: ['city'], find: 'PAR', replace: '\\1$0', match: 'contains' })))
    expect(ci.rows[0][2]).toBe('\\1$0is')
    const number = run(db, people(step({ type: 'replace', columns: ['amount'], find: 20, replace: 25, match: 'exact' })))
    expect(number.rows.map((r) => r[3])).toEqual([10.5, 25, null, 5, 25])
    const blanks = run(db, people(step({ type: 'replace', columns: ['name'], find: null, replace: '(none)', match: 'exact' })))
    expect(blanks.rows[2][1]).toBe('(none)')
    expect(compileWith(db, people(step({ type: 'replace', columns: ['amount'], find: '2', replace: '3', match: 'contains' }))).steps[0].error).toMatch(/not text/)
  })

  it('trims, cleans and changes case', () => {
    const t = (op: string, column = 'name') => run(db, people(step({ type: 'transform', columns: [column], op: op as never }))).rows.map((r) => r[1])
    expect(t('trim')).toEqual(['Ann', 'bob', null, 'Cara', 'bob'])
    expect(t('upper')).toEqual([' ANN ', 'BOB', null, 'CARA', 'BOB'])
    expect(t('lower')[3]).toBe('cara')
    expect(run(db, people(step({ type: 'replace', columns: ['name'], find: 'bob', replace: 'bob mc\u0001DONALD', match: 'exact' }), step({ type: 'transform', columns: ['name'], op: 'proper' }))).rows[1][1]).toBe('Bob Mc\u0001donald')
    expect(run(db, people(step({ type: 'replace', columns: ['name'], find: 'bob', replace: 'b\u0001o\tb', match: 'exact' }), step({ type: 'transform', columns: ['name'], op: 'clean' }))).rows[1][1]).toBe('bob')
    expect(compileWith(db, people(step({ type: 'transform', columns: ['amount'], op: 'upper' }))).steps[0].error).toMatch(/not a text column/)
  })
})

describe('rows', () => {
  it('sorts by several keys, stable for ties', () => {
    const out = run(db, people(step({ type: 'sort', keys: [{ column: 'amount', descending: true }, { column: 'id' }] })))
    expect(ids(out.rows)).toEqual([2, 5, 1, 4, 3])
  })

  it('keeps the top and bottom rows', () => {
    expect(ids(run(db, people(step({ type: 'keepRows', mode: 'top', count: 2 }))).rows)).toEqual([1, 2])
    expect(ids(run(db, people(step({ type: 'keepRows', mode: 'bottom', count: 2 }))).rows)).toEqual([4, 5])
    expect(ids(run(db, people(step({ type: 'sort', keys: [{ column: 'id', descending: true }] }), step({ type: 'keepRows', mode: 'top', count: 2 }))).rows)).toEqual([5, 4])
  })
})

describe('custom columns', () => {
  it('adds a typed column from an expression', () => {
    const out = run(db, people(step({ type: 'addColumn', name: 'Big', expression: 'if [amount] >= 20 then "big" else "small"' }), step({ type: 'addColumn', name: 'Year', expression: 'YEAR([joined]) + 0' }), step({ type: 'keepColumns', columns: ['id', 'Big', 'Year'] })))
    expect(out.rows).toEqual([[1, 'small', 2024], [2, 'big', 2024], [3, 'small', null], [4, 'small', 2023], [5, 'big', 2024]])
    expect(out.types).toEqual(['INTEGER', 'VARCHAR', 'DOUBLE'])
  })

  it('reports expression errors on the step', () => {
    const compiled = compileWith(db, people(step({ type: 'addColumn', name: 'X', expression: '[nope] + 1' })))
    expect(compiled.steps[0].error).toBe('Column "nope" not found.')
    expect(compileWith(db, people(step({ type: 'addColumn', name: 'city', expression: '1' }))).steps[0].error).toMatch(/two columns named "city"/)
  })
})

describe('merge and append queries', () => {
  const cities: Query = tableQuery('cities', [], 'q_cities', 'Cities')

  it('joins on keys of any kind and expands chosen columns', () => {
    const left = (join: string) => people(
      step({ type: 'keepColumns', columns: ['id', 'city'] }),
      step({ type: 'transform', columns: ['city'], op: 'proper' }),
      step({ type: 'merge', queryId: 'q_cities', join: join as never, keys: [{ left: 'city', right: 'city' }], expand: ['country', 'city'] }),
    )
    const out = run(db, left('left'), [cities])
    expect(out.columns).toEqual(['id', 'city', 'country', 'Cities.city'])
    expect(out.rows).toEqual([
      [1, 'Paris', 'FR', 'Paris'], [1, 'Paris', 'FR-dup', 'Paris'], [2, 'London', 'UK', 'London'], [3, 'Paris', 'FR', 'Paris'], [3, 'Paris', 'FR-dup', 'Paris'],
      [4, 'Berlin', null, null], [5, 'London', 'UK', 'London'],
    ])
    expect(run(db, left('inner'), [cities]).rows).toHaveLength(6)
    const right = run(db, left('right'), [cities])
    expect(right.rows.at(-1)).toEqual([null, null, 'IT', 'Rome'])
    expect(right.rows).toHaveLength(7)
    expect(run(db, left('full'), [cities]).rows).toHaveLength(8)
    const anti = run(db, left('anti'), [cities])
    expect(anti.columns).toEqual(['id', 'city'])
    expect(anti.rows).toEqual([[4, 'Berlin']])
  })

  it('appends queries by column name, filling missing columns with blanks', () => {
    const more: Query = tableQuery('more_people', [], 'q_more', 'More')
    const out = run(db, people(step({ type: 'keepColumns', columns: ['id', 'name'] }), step({ type: 'keepRows', mode: 'top', count: 2 }), step({ type: 'append', queryIds: ['q_more'] })), [more])
    expect(out.columns).toEqual(['id', 'name', 'extra'])
    expect(out.rows).toEqual([[1, ' Ann ', null], [2, 'bob', null], [10, 'Zed', true], [11, 'Yan', null]])
  })

  it('uses another query as the source, and finds circles of references', () => {
    const base = tableQuery('people', [step({ type: 'filter', group: { join: 'and', items: [{ column: 'city', op: 'equals', value: 'paris' }] } })], 'base', 'Base')
    const derived: Query = { id: 'derived', name: 'Derived', source: { kind: 'query', queryId: 'base' }, steps: [step({ type: 'keepColumns', columns: ['id'] })], destination: { kind: 'none' } }
    expect(run(db, derived, [base]).rows).toEqual([[1], [3]])
    const a: Query = { id: 'a', name: 'A', source: { kind: 'query', queryId: 'b' }, steps: [], destination: { kind: 'none' } }
    const b: Query = { id: 'b', name: 'B', source: { kind: 'data-table', tableId: 'people' }, steps: [step({ type: 'append', queryIds: ['a'] })], destination: { kind: 'none' } }
    const compiled = compileWith(db, a, [b])
    expect(compiled.sourceError).toMatch(/circle: "A" → "B" → "A"|has an error.*circle/)
    const self: Query = { id: 's', name: 'Self', source: { kind: 'data-table', tableId: 'people' }, steps: [step({ type: 'merge', queryId: 's', join: 'left', keys: [{ left: 'id', right: 'id' }], expand: [] })], destination: { kind: 'none' } }
    expect(compileWith(db, self).steps[0].error).toMatch(/circle/)
  })

  it('reports an error inside a referenced query', () => {
    const broken = tableQuery('people', [step({ type: 'keepColumns', columns: ['nope'] })], 'broken', 'Broken')
    const user = people(step({ type: 'append', queryIds: ['broken'] }))
    expect(compileWith(db, user, [broken]).steps[0].error).toMatch(/Query "Broken" has an error: .*Column "nope" not found/)
  })
})

describe('statements', () => {
  it('limits the preview and counts rows separately', () => {
    const compiled = compileWith(db, people(step({ type: 'sort', keys: [{ column: 'id', descending: true }] })))
    expect(db.run(compiled.select(0, { limit: 2 })!).rows.map((r) => r[0])).toEqual([5, 4])
    expect(db.run(compiled.count(0)!).rows[0][0]).toBe(5)
    expect(db.run(compiled.count(-1)!).rows[0][0]).toBe(5)
    expect(compiled.select(0, { limit: 1000 })!.text).toMatch(/ORDER BY "__sa_ord" LIMIT 1000$/)
  })

  it('tracks the columns after every step', () => {
    const compiled = compileWith(db, people(step({ type: 'keepColumns', columns: ['id', 'amount'] }), step({ type: 'addColumn', name: 'Double', expression: '[amount] * 2' }), step({ type: 'changeType', changes: [{ column: 'id', to: 'text' }] })))
    expect(compiled.steps.map((s) => s.columns!.map((c) => `${c.name}:${c.kind}`))).toEqual([
      ['id:number', 'amount:number'],
      ['id:number', 'amount:number', 'Double:number'],
      ['id:text', 'amount:number', 'Double:number'],
    ])
    expect(compiled.columns!.map((c) => c.name)).toEqual(['id', 'amount', 'Double'])
  })
})
