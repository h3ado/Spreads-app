import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import { ident, join, sql, type Sql } from '../../src/data/db/sql'
import type { CellScalar, ColumnKind } from '../../src/data/model'
import { type ByExampleResult, simulate, synthesize } from '../../src/query/by-example'
import { readQuery, type Step, type StepBody } from '../../src/query/model'
import { openTestDb, type TestDb } from '../data/helpers'
import { run, tableQuery } from './helpers'

let db: TestDb
let tableSeq = 0

beforeAll(async () => {
  db = await openTestDb()
})

afterAll(() => db.close())

interface Table {
  columns: Array<{ name: string; kind: ColumnKind }>
  rows: CellScalar[][]
}

const SQL_TYPE: Partial<Record<ColumnKind, Sql>> = { number: sql`DOUBLE`, date: sql`DATE`, boolean: sql`BOOLEAN` }

/** The table in DuckDB, with the columns' types. */
function load(table: Table): string {
  const name = `t${++tableSeq}`
  const cols = table.columns.map((c) => sql`${ident(c.name)} ${SQL_TYPE[c.kind] ?? sql`VARCHAR`}`)
  db.run(sql`CREATE TABLE ${ident(name)} (${join(cols)})`)
  for (const row of table.rows) {
    db.run(sql`INSERT INTO ${ident(name)} VALUES (${join(row.map((v, i) => {
      const kind = table.columns[i].kind
      if (v === null) return sql`NULL`
      if (kind === 'date') return sql`CAST(${String(v)} AS DATE)`
      return sql`${v}`
    }))})`)
  }
  return name
}

/** The steps through JSON (as a workbook saves them), run by the real query engine; the target column's values. */
function engine(table: Table, steps: StepBody[], target: string): Array<string | null> {
  const name = load(table)
  const query = tableQuery(name, steps.map((s, i) => ({ ...s, id: `s${i}` }) as Step))
  const reloaded = readQuery(JSON.parse(JSON.stringify(query)))!
  expect(reloaded.steps).toEqual(query.steps)
  const out = run(db, reloaded)
  const at = out.columns.findIndex((c) => c.toLowerCase() === target.toLowerCase())
  expect(at).toBeGreaterThanOrEqual(0)
  return out.rows.map((r) => (r[at] === null ? null : String(r[at])))
}

function text(values: Array<string | null>, name = 'Name'): Table {
  return { columns: [{ name, kind: 'text' }], rows: values.map((v) => [v]) }
}

function clean(table: Table, examples: Record<number, string>, options: { sources?: number[]; mode?: 'replace' | 'add'; target?: string } = {}): ByExampleResult {
  const mode = options.mode ?? 'replace'
  const sources = options.sources ?? [0]
  return synthesize({
    columns: table.columns,
    rows: table.rows,
    sources,
    examples: Object.entries(examples).map(([row, output]) => ({ row: Number(row), output })),
    mode,
    target: options.target ?? (mode === 'replace' ? table.columns[sources[0]].name : 'Result'),
    budgetMs: 2000,
  })
}

/** The best suggestion's results, after checking the real engine gives the same on every row. */
function expectOutputs(table: Table, result: ByExampleResult, target: string, expected: Array<string | null>): void {
  expect(result.reason).toBeNull()
  expect(result.best).not.toBeNull()
  const best = result.best!
  expect(best.outputs).toEqual(expected)
  expect(engine(table, best.steps, target)).toEqual(expected)
}

describe('clean by example: synthesis', () => {
  it('"smith, john" → "John Smith" with Split + Merge + Capitalize', () => {
    const table = text(['smith, john', 'doe, jane', 'van dyke, dick', 'lee, ann', 'o\'neil, pat'])
    const result = clean(table, { 0: 'John Smith', 1: 'Jane Doe' })
    expectOutputs(table, result, 'Name', ['John Smith', 'Jane Doe', 'Dick Van Dyke', 'Ann Lee', 'Pat O\'neil'])
    expect(result.best!.steps.map((s) => s.type)).toEqual(['split', 'mergeColumns', 'transform'])
    expect(result.best!.stepWords[0]).toBe('Split [Name] at each ", " into 2 columns')
  })

  it('emails → domain', () => {
    const table = text(['ann@example.com', 'bob@corp.io', 'c.d@x.org', null])
    expectOutputs(table, clean(table, { 0: 'example.com' }), 'Name', ['example.com', 'corp.io', 'x.org', null])
  })

  it('emails → user name', () => {
    const table = text(['ann.lee@example.com', 'bob@corp.io', 'c_d@x.org'])
    const result = clean(table, { 0: 'ann.lee' })
    expectOutputs(table, result, 'Name', ['ann.lee', 'bob', 'c_d'])
    expect(result.best!.description).toMatch(/'@'/)
  })

  it('phone numbers → normalised', () => {
    const table = text(['(555) 123-4567', '555.987.6543', '555 222 3333', '+1 555 444 5555', '12345'])
    const result = clean(table, { 0: '555-123-4567' })
    expectOutputs(table, result, 'Name', ['555-123-4567', '555-987-6543', '555-222-3333', '555-444-5555', null])
    expect(result.best!.steps).toEqual([{ type: 'mask', column: 'Name', pattern: '###-###-####' }])
  })

  it('"2024-03-05" → "05/03/2024"', () => {
    const table = text(['2024-03-05', '2023-12-31', '2024-01-15', 'not a date'])
    const result = clean(table, { 0: '05/03/2024' })
    expectOutputs(table, result, 'Name', ['05/03/2024', '31/12/2023', '15/01/2024', null])
    expect(result.best!.steps).toEqual([{ type: 'formatDate', column: 'Name', from: 'yyyy-mm-dd', to: 'dd/mm/yyyy' }])
  })

  it('day-first text dates → ISO, the second example settling the day order', () => {
    const table = text(['05/03/2024', '25/12/2023', '1/2/2024', '31/1/2022'])
    const result = clean(table, { 0: '2024-03-05', 1: '2023-12-25' })
    expectOutputs(table, result, 'Name', ['2024-03-05', '2023-12-25', '2024-02-01', '2022-01-31'])
  })

  it('ISO dates → month names', () => {
    const table = text(['2024-03-05', '2023-12-31', '2024-07-04'])
    expectOutputs(table, clean(table, { 0: '5 March 2024' }), 'Name', ['5 March 2024', '31 December 2023', '4 July 2024'])
  })

  it('a date column → "Mar 2024"', () => {
    const table: Table = { columns: [{ name: 'Day', kind: 'date' }], rows: [['2024-03-05'], ['2023-12-31'], [null]] }
    expectOutputs(table, clean(table, { 0: 'Mar 2024' }), 'Day', ['Mar 2024', 'Dec 2023', null])
  })

  it('product codes "AB-123-x" → "123"', () => {
    const table = text(['AB-123-x', 'CD-4567-y', 'EF-89-z', 'GH-1-w'])
    const result = clean(table, { 0: '123' })
    expectOutputs(table, result, 'Name', ['123', '4567', '89', '1'])
    expect(result.best!.stepWords).toEqual(['[Name]: Part 2 split by \'-\''])
  })

  it('trim + proper', () => {
    const table = text(['  ann lee ', 'BOB SMITH', ' cara jones'])
    const result = clean(table, { 0: 'Ann Lee' })
    expectOutputs(table, result, 'Name', ['Ann Lee', 'Bob Smith', 'Cara Jones'])
    expect(result.best!.steps.map((s) => (s.type === 'transform' ? s.op : s.type))).toEqual(['trim', 'proper'])
  })

  it('spaces collapsed once a second example shows it', () => {
    const table = text(['  ann   lee ', 'BOB  SMITH', 'cara jones'])
    const first = clean(table, { 0: 'Ann Lee' })
    expect(first.best!.outputs[0]).toBe('Ann Lee')
    const second = clean(table, { 0: 'Ann Lee', 1: 'Bob Smith' })
    expectOutputs(table, second, 'Name', ['Ann Lee', 'Bob Smith', 'Cara Jones'])
    expect(second.best!.steps.some((s) => s.type === 'transform' && s.op === 'collapse')).toBe(true)
  })

  it('combines first and last name into a new column (keeping both)', () => {
    const table: Table = { columns: [{ name: 'First', kind: 'text' }, { name: 'Last', kind: 'text' }], rows: [['Ann', 'Lee'], ['Bob', 'Smith'], ['Cara', null]] }
    const result = clean(table, { 0: 'Ann Lee' }, { sources: [0, 1], mode: 'add', target: 'Full name' })
    expectOutputs(table, result, 'Full name', ['Ann Lee', 'Bob Smith', 'Cara'])
    expect(result.best!.steps).toEqual([{ type: 'mergeColumns', columns: ['First', 'Last'], separator: ' ', name: 'Full name', keep: true }])
    const name = load(table)
    expect(run(db, tableQuery(name, result.best!.steps.map((s, i) => ({ ...s, id: `x${i}` }) as Step))).columns).toEqual(['First', 'Last', 'Full name'])
  })

  it('"Smith, J." from two columns', () => {
    const table: Table = { columns: [{ name: 'First', kind: 'text' }, { name: 'Last', kind: 'text' }], rows: [['John', 'Smith'], ['ada', 'lovelace'], ['Grace', 'Hopper']] }
    const result = clean(table, { 0: 'Smith, J.', 1: 'Lovelace, A.' }, { sources: [0, 1], mode: 'add', target: 'Short' })
    expectOutputs(table, result, 'Short', ['Smith, J.', 'Lovelace, A.', 'Hopper, G.'])
  })

  it('maps Y/N to Yes/No when the examples cover every value', () => {
    const table = text(['Y', 'N', 'y', ' N', 'Y', null])
    const result = clean(table, { 0: 'Yes', 1: 'No' })
    expectOutputs(table, result, 'Name', ['Yes', 'No', 'Yes', 'No', 'Yes', null])
    expect(result.best!.steps).toEqual([{ type: 'mapValues', column: 'Name', pairs: [{ from: 'Y', to: 'Yes' }, { from: 'N', to: 'No' }], otherwise: 'keep' }])
  })

  it('does not map values the examples do not cover', () => {
    const table = text(['Y', 'N', 'M'])
    const result = clean(table, { 0: 'Yes', 1: 'No' })
    expect(result.best?.program.kind ?? 'none').not.toBe('map')
  })

  it('numbers → 2 decimals', () => {
    const table = text(['1234.5', '7', '0.25', '-3.456', 'n/a'])
    const result = clean(table, { 0: '1234.50' })
    expectOutputs(table, result, 'Name', ['1234.50', '7.00', '0.25', '-3.46', null])
  })

  it('a number column → thousands separators', () => {
    const table: Table = { columns: [{ name: 'Amount', kind: 'number' }], rows: [[1234567], [1000.5], [12], [null], [-0.001]] }
    expectOutputs(table, clean(table, { 0: '1,234,567.00' }), 'Amount', ['1,234,567.00', '1,000.50', '12.00', null, '0.00'])
  })

  it('currency: a prefix on a formatted number', () => {
    const table = text(['1234.5', '99', '1000000'])
    const result = clean(table, { 0: '$1,234.50', 1: '$99.00' })
    expectOutputs(table, result, 'Name', ['$1,234.50', '$99.00', '$1,000,000.00'])
  })

  it('pads with zeros', () => {
    const table = text(['7', '42', '123', '5'])
    const result = clean(table, { 0: '007', 1: '042' })
    expectOutputs(table, result, 'Name', ['007', '042', '123', '005'])
  })

  it('adds a prefix', () => {
    const table = text(['17', '204', '3'])
    expectOutputs(table, clean(table, { 0: 'ID-17', 1: 'ID-204' }), 'Name', ['ID-17', 'ID-204', 'ID-3'])
  })

  it('text after a delimiter in upper case', () => {
    const table = text(['us-east', 'eu-west', 'ap-south'])
    const result = clean(table, { 0: 'EAST' })
    expectOutputs(table, result, 'Name', ['EAST', 'WEST', 'SOUTH'])
    expect(result.best!.description).toBe('Name → Part 2 split by \'-\' → Upper case')
  })

  it('first three letters in upper case', () => {
    const table = text(['london', 'paris', 'berlin'])
    expectOutputs(table, clean(table, { 0: 'LON', 1: 'PAR' }), 'Name', ['LON', 'PAR', 'BER'])
  })

  it('initials of every word', () => {
    const table = text(['John Ronald Tolkien', 'Ada Lovelace', 'mary ann evans'])
    expectOutputs(table, clean(table, { 0: 'J.R.T', 1: 'A.L' }), 'Name', ['J.R.T', 'A.L', 'm.a.e'])
  })

  it('text between parentheses', () => {
    const table = text(['Acme (UK) Ltd', 'Bolt (DE) GmbH', 'Core (FR)'])
    expectOutputs(table, clean(table, { 0: 'UK' }), 'Name', ['UK', 'DE', 'FR'])
  })

  it('the last part of a path', () => {
    const table = text(['a/b/c.txt', 'x/y.csv', 'one/two/three/four.md'])
    expectOutputs(table, clean(table, { 0: 'c.txt', 1: 'y.csv' }), 'Name', ['c.txt', 'y.csv', 'four.md'])
  })

  it('replaces a character', () => {
    const table = text(['a.b.c', 'x.y', 'p.q.r.s'])
    expectOutputs(table, clean(table, { 0: 'a-b-c' }), 'Name', ['a-b-c', 'x-y', 'p-q-r-s'])
  })

  it('digits only', () => {
    const table = text(['Order #12-34', 'Order #5-678', 'Order #9'])
    expectOutputs(table, clean(table, { 0: '1234', 1: '5678' }), 'Name', ['1234', '5678', '9'])
  })

  it('adds a column from one source, leaving it unchanged', () => {
    const table: Table = { columns: [{ name: 'Email', kind: 'text' }, { name: 'Qty', kind: 'number' }], rows: [['ann@x.com', 1], ['bob@y.org', 2]] }
    const result = clean(table, { 0: 'x.com' }, { sources: [0], mode: 'add', target: 'Domain' })
    expectOutputs(table, result, 'Domain', ['x.com', 'y.org'])
    expect(engine(table, result.best!.steps, 'Email')).toEqual(['ann@x.com', 'bob@y.org'])
  })

  it('a number column as text pieces (a non-text source is converted first)', () => {
    const table: Table = { columns: [{ name: 'Code', kind: 'number' }], rows: [[123456], [987654], [111222]] }
    expectOutputs(table, clean(table, { 0: '123' }), 'Code', ['123', '987', '111'])
  })

  it('ambiguous examples ask for another one, which settles it', () => {
    const table = text(['10-20-30', '40-50-60-70', '1-2-3'])
    const first = clean(table, { 0: '30' })
    expect(first.ambiguous).not.toBeNull()
    expect(first.ambiguous!.row).toBe(1)
    expect(new Set(first.ambiguous!.values)).toEqual(new Set(['60', '70']))
    const second = clean(table, { 0: '30', 1: '70' })
    expect(second.ambiguous).toBeNull()
    expectOutputs(table, second, 'Name', ['30', '70', '3'])
  })

  it('impossible examples give no program and say why', () => {
    const table = text(['abc', 'def', 'ghi'])
    const result = clean(table, { 0: '42', 1: '17' })
    expect(result.best).toBeNull()
    expect(result.reason).toMatch(/No combination/)
    expect(clean(table, {}).reason).toMatch(/Type the result/)
  })

  it('contradicting examples give no program', () => {
    const table = text(['a-1', 'a-1', 'b-2'])
    const result = clean(table, { 0: '1', 1: 'one' })
    expect(result.best).toBeNull()
  })

  it('10,000 rows within the time budget', () => {
    const first = ['ann', 'bob', 'cara', 'dan', 'eve', 'fay', 'gus']
    const last = ['lee', 'smith', 'jones', 'van dyke', 'o\'neil', 'ng']
    const values = Array.from({ length: 10_000 }, (_, i) => `${last[i % last.length]}, ${first[(i * 7) % first.length]}`)
    const table = text(values)
    synthesize({ columns: table.columns, rows: table.rows.slice(0, 100), sources: [0], examples: [{ row: 0, output: 'Ann Lee' }], mode: 'replace', target: 'Name' })
    const started = performance.now()
    const result = synthesize({ columns: table.columns, rows: table.rows, sources: [0], examples: [{ row: 0, output: 'Ann Lee' }, { row: 1, output: 'Ann Smith' }], mode: 'replace', target: 'Name' })
    const ms = performance.now() - started
    expect(result.best!.outputs[9999]).toBe(values[9999].split(', ').reverse().map((w) => w.split(' ').map((p) => p[0].toUpperCase() + p.slice(1)).join(' ')).join(' '))
    expect(ms).toBeLessThan(300)
  })
})

describe('clean by example: the new steps run the same in JavaScript and DuckDB', () => {
  const values = ['  Hello  World ', 'a-b-c', 'no delimiter', '', null, '(555) 123-4567', 'x@y@z', '2024-02-29', '29/02/2023', '1,234.5', '12%', '$-0.004', 'MiXeD case-text', '-', 'ab']
  const table = text(values, 'V')
  const cases: Array<[string, StepBody[]]> = [
    ['first', [{ type: 'extract', column: 'V', mode: 'first', count: 3 }]],
    ['last', [{ type: 'extract', column: 'V', mode: 'last', count: 2 }]],
    ['range', [{ type: 'extract', column: 'V', mode: 'range', start: 2, count: 3 }]],
    ['before', [{ type: 'extract', column: 'V', mode: 'before', delimiter: '-' }]],
    ['before last', [{ type: 'extract', column: 'V', mode: 'before', delimiter: '@', fromEnd: true }]],
    ['after', [{ type: 'extract', column: 'V', mode: 'after', delimiter: '-' }]],
    ['after last', [{ type: 'extract', column: 'V', mode: 'after', delimiter: '-', fromEnd: true }]],
    ['between', [{ type: 'extract', column: 'V', mode: 'between', delimiter: '(', endDelimiter: ')' }]],
    ['token', [{ type: 'extract', column: 'V', mode: 'token', delimiter: '-', index: 2 }]],
    ['token from end', [{ type: 'extract', column: 'V', mode: 'token', delimiter: ' ', index: -1 }]],
    ['digits', [{ type: 'extract', column: 'V', mode: 'digits' }]],
    ['initials', [{ type: 'extract', column: 'V', mode: 'initials', delimiter: '.' }]],
    ['affix', [{ type: 'affix', column: 'V', prefix: '<', suffix: '>', padLength: 6, padChar: '*' }]],
    ['number', [{ type: 'formatNumber', column: 'V', decimals: 1, thousands: true }]],
    ['date', [{ type: 'formatDate', column: 'V', from: 'yyyy-mm-dd', to: 'dddd d mmm yy' }]],
    ['date dmy', [{ type: 'formatDate', column: 'V', from: 'dd/mm/yyyy', to: 'yyyy-mm-dd' }]],
    ['map', [{ type: 'mapValues', column: 'V', pairs: [{ from: 'AB', to: 'x' }, { from: '-', to: 'dash' }], otherwise: 'blank' }]],
    ['mask', [{ type: 'mask', column: 'V', pattern: '###-####' }]],
    ['collapse + proper', [{ type: 'transform', columns: ['V'], op: 'collapse' }, { type: 'transform', columns: ['V'], op: 'proper' }]],
  ]
  for (const [name, steps] of cases) {
    it(name, () => {
      const js = table.rows.map((row) => simulate(steps, table.columns, row, 'V'))
      expect(engine(table, steps, 'V')).toEqual(js)
    })
  }

  it('describes the new steps', async () => {
    const { describeStep } = await import('../../src/query/describe')
    expect(describeStep({ id: 'a', type: 'extract', column: 'Code', mode: 'after', delimiter: '-' })).toBe('[Code]: Text after \'-\'')
    expect(describeStep({ id: 'a', type: 'affix', column: 'N', prefix: 'ID-', padLength: 4 })).toBe('[N]: Pad to 4 with \'0\', Prefix \'ID-\'')
    expect(describeStep({ id: 'a', type: 'mapValues', column: 'F', pairs: [{ from: 'Y', to: 'Yes' }], otherwise: 'keep' })).toBe('[F]: "Y" → "Yes"')
  })

  it('reports bad settings on the step', () => {
    const name = load(table)
    const bad = (body: StepBody) => {
      const query = tableQuery(name, [{ ...body, id: 'b' } as Step])
      expect(() => run(db, query)).toThrow()
    }
    bad({ type: 'extract', column: 'V', mode: 'after' })
    bad({ type: 'formatDate', column: 'V', from: 'dd/dd', to: 'yyyy' })
    bad({ type: 'mask', column: 'V', pattern: 'abc' })
    bad({ type: 'mapValues', column: 'V', pairs: [], otherwise: 'keep' })
    bad({ type: 'extract', column: 'Nope', mode: 'digits' })
  })
})
