import { describe, expect, it } from 'vitest'
import { advancedFilter, compileCriteria, compileCriterion, formulaConditions, outputColumns, wildcardPattern } from '../../src/tools/advanced-filter/logic'
import { dateSerial, type Grid, type Raw } from '../../src/tools/shared/cells'

const LIST: Grid = [
  ['Region', 'Rep', 'Sales', 'Date'],
  ['East', 'Ann', 100, dateSerial(2024, 1, 5)],
  ['East', 'Bob', 250, dateSerial(2024, 2, 10)],
  ['West', 'Cy', 300, dateSerial(2024, 3, 1)],
  ['West', 'Dave', 50, dateSerial(2024, 3, 20)],
  ['North', 'Davina', 175, null],
  ['Eastern', null, '300', dateSerial(2023, 12, 31)],
]
const HEADERS = LIST[0]

function filter(criteria: Grid, options = {}) {
  const compiled = compileCriteria(criteria, HEADERS)
  expect(compiled.errors).toEqual([])
  return advancedFilter(LIST, compiled, options)
}

const test = (criterion: Raw, value: Raw) => compileCriterion(criterion)!(value)

describe('criteria cells', () => {
  it('compares numbers with operators and never matches text numerically', () => {
    expect(test('>100', 250)).toBe(true)
    expect(test('>100', 100)).toBe(false)
    expect(test('>=100', 100)).toBe(true)
    expect(test('<100', 50)).toBe(true)
    expect(test('<=100', 100.5)).toBe(false)
    expect(test('>100', '300')).toBe(false)
    expect(test('>100', null)).toBe(false)
    expect(test('<>100', 100)).toBe(false)
    expect(test('<>100', 'text')).toBe(true)
    expect(test('<>100', null)).toBe(true)
  })

  it('matches a bare number or "=number" exactly, including the same digits stored as text', () => {
    expect(test(300, 300)).toBe(true)
    expect(test(300, '300')).toBe(false)
    expect(test('300', 300)).toBe(true)
    expect(test('=300', '300')).toBe(true)
    expect(test('=300', 301)).toBe(false)
  })

  it('compares dates by serial', () => {
    expect(test('>=3/1/2024', dateSerial(2024, 3, 1))).toBe(true)
    expect(test('<2024-01-06', dateSerial(2024, 1, 5))).toBe(true)
    expect(test('>3/1/2024', dateSerial(2024, 2, 28))).toBe(false)
  })

  it('treats bare text as "begins with" and =text as exact, ignoring case', () => {
    expect(test('East', 'East')).toBe(true)
    expect(test('east', 'Eastern')).toBe(true)
    expect(test('=East', 'Eastern')).toBe(false)
    expect(test('=EAST', 'east')).toBe(true)
    expect(test('East', 'North East')).toBe(false)
    expect(test('<>East', 'West')).toBe(true)
    expect(test('<>East', 'east')).toBe(false)
    expect(test('<>East', null)).toBe(true)
    expect(test('East', null)).toBe(false)
  })

  it('supports wildcards and the tilde escape', () => {
    expect(test('D*a', 'Davina')).toBe(true)
    expect(test('=D*e', 'Dave')).toBe(true)
    expect(test('=D?ve', 'Dave')).toBe(true)
    expect(test('=D?ve', 'Drove')).toBe(false)
    expect(test('*st', 'West')).toBe(true)
    expect(test('=*', 'anything')).toBe(true)
    expect(test('=a~*b', 'a*b')).toBe(true)
    expect(test('=a~*b', 'axb')).toBe(false)
    expect(test('=a~?', 'a?')).toBe(true)
    expect(test('=~~', '~')).toBe(true)
    expect(test('=a.b', 'axb')).toBe(false)
    expect(test('=[a-z]+', '[a-z]+')).toBe(true)
    expect(wildcardPattern('a-b/c', 'exact').test('a-b/c')).toBe(true)
  })

  it('compares text alphabetically with > and <', () => {
    expect(test('>M', 'North')).toBe(true)
    expect(test('>M', 'East')).toBe(false)
    expect(test('<m', 'East')).toBe(true)
    expect(test('>M', 500)).toBe(false)
  })

  it('matches blanks with "=" and non-blanks with "<>"', () => {
    expect(test('=', null)).toBe(true)
    expect(test('=', '')).toBe(true)
    expect(test('=', 0)).toBe(false)
    expect(test('<>', 'x')).toBe(true)
    expect(test('<>', null)).toBe(false)
    expect(compileCriterion(null)).toBeNull()
    expect(compileCriterion('')).toBeNull()
  })

  it('handles booleans, errors and Unicode', () => {
    expect(test(true, true)).toBe(true)
    expect(test(true, 'TRUE')).toBe(false)
    expect(test('East', '#N/A')).toBe(false)
    expect(test('<>East', '#N/A')).toBe(true)
    expect(test('=écOLE', 'ÉCOLE')).toBe(true)
    expect(test('日*', '日本語')).toBe(true)
  })
})

describe('advancedFilter', () => {
  it('ANDs the cells of a row', () => {
    expect(filter([['Region', 'Sales'], ['=East', '>100']])).toEqual([2])
  })

  it('ORs separate rows', () => {
    expect(filter([['Region', 'Sales'], ['=East', '>100'], ['=West', '<100']])).toEqual([2, 4])
    expect(filter([['Region'], ['=North'], ['=West']])).toEqual([3, 4, 5])
  })

  it('allows the same heading twice for a between condition', () => {
    expect(filter([['Sales', 'Sales'], ['>=100', '<=250']])).toEqual([1, 2, 5])
  })

  it('matches headings without regard to case or surrounding spaces', () => {
    expect(filter([[' region ', 'SALES'], ['west', 300]])).toEqual([3])
  })

  it('an empty criteria row matches every record', () => {
    expect(filter([['Region'], [null]])).toEqual([1, 2, 3, 4, 5, 6])
    expect(filter([['Region'], ['=East'], [null]])).toEqual([1, 2, 3, 4, 5, 6])
    expect(advancedFilter(LIST, null)).toEqual([1, 2, 3, 4, 5, 6])
  })

  it('filters by date ranges and blanks', () => {
    expect(filter([['Date', 'Date'], ['>=2/1/2024', '<3/15/2024']])).toEqual([2, 3])
    expect(filter([['Date'], ['=']])).toEqual([5])
    expect(filter([['Rep'], ['<>']])).toEqual([1, 2, 3, 4, 5])
  })

  it('keeps unique records only', () => {
    const list: Grid = [['A', 'B'], ['x', 1], ['X', 1], ['x', 2], ['x', 1], [null, null], [null, null]]
    expect(advancedFilter(list, null, { unique: true })).toEqual([1, 3, 5])
    expect(advancedFilter(list, null, { unique: true, uniqueColumns: [0] })).toEqual([1, 5])
    expect(advancedFilter(list, compileCriteria([['B'], [1]], list[0]), { unique: true })).toEqual([1])
  })

  it('reports headings that match no column and non-formula cells under them', () => {
    const compiled = compileCriteria([['Zone', 'Sales'], ['East', '>1']], HEADERS)
    expect(compiled.errors).toEqual(['The criteria heading "Zone" does not match a column of the list.'])
    expect(compileCriteria([[null], ['x']], HEADERS).errors[0]).toMatch(/no heading/)
    expect(compileCriteria([['Region']], HEADERS).errors[0]).toMatch(/at least one row/)
    expect(compileCriteria([], HEADERS).errors[0]).toMatch(/empty/)
    // A blank cell under an unknown heading is harmless.
    expect(compileCriteria([['Zone', 'Sales'], [null, '>1']], HEADERS).errors).toEqual([])
  })

  it('evaluates computed criteria through the caller', () => {
    const criteria: Grid = [['Region', 'Above average'], ['=West', true]]
    const formulas = [[null, null], [null, '=C2>AVERAGE($C$2:$C$7)']]
    const compiled = compileCriteria(criteria, HEADERS, formulas)
    expect(compiled.errors).toEqual([])
    expect(formulaConditions(compiled)).toEqual([{ row: 1, column: 1 }])
    const sales = LIST.map((row) => row[2])
    const average = 175
    const result = advancedFilter(LIST, compiled, { formulaResult: (dataRow) => typeof sales[dataRow] === 'number' && (sales[dataRow] as number) > average })
    expect(result).toEqual([3])
    // Without results a computed criterion fails closed.
    expect(advancedFilter(LIST, compiled)).toEqual([])
  })

  it('uses the calculated value of a formula under a matching heading as an ordinary criterion', () => {
    const compiled = compileCriteria([['Sales'], [300]], HEADERS, [[null], ['=100*3']])
    expect(advancedFilter(LIST, compiled)).toEqual([3])
  })

  it('handles a header-only list and a single-column list', () => {
    expect(advancedFilter([['A']], compileCriteria([['A'], ['x']], ['A']))).toEqual([])
    expect(advancedFilter([['A'], ['x'], ['y']], compileCriteria([['A'], ['x']], ['A']))).toEqual([1])
  })

  it('filters 100,000 rows in well under a second', () => {
    const list: Grid = [['Region', 'Sales', 'Rep']]
    const regions = ['East', 'West', 'North', 'South']
    for (let i = 0; i < 100000; i++) list.push([regions[i % 4], i % 1000, `Rep ${i % 317}`])
    const started = performance.now()
    const compiled = compileCriteria([['Region', 'Sales', 'Rep'], ['=East', '>=990', null], ['W*', '<5', 'Rep 1*']], list[0])
    const result = advancedFilter(list, compiled)
    const unique = advancedFilter(list, compiled, { unique: true })
    const elapsed = performance.now() - started
    // i % 4 === 0 with i % 1000 in 990..999: only the even values 992, 996 (multiples of 4 mod 1000 pattern) qualify.
    expect(result.length).toBeGreaterThan(0)
    expect(result.every((r) => (list[r][0] === 'East' && (list[r][1] as number) >= 990) || (list[r][0] === 'West' && (list[r][1] as number) < 5 && String(list[r][2]).startsWith('Rep 1')))).toBe(true)
    const expected = list.filter((row, r) => r > 0 && ((row[0] === 'East' && (row[1] as number) >= 990) || (row[0] === 'West' && (row[1] as number) < 5 && String(row[2]).startsWith('Rep 1')))).length
    expect(result.length).toBe(expected)
    expect(unique.length).toBeLessThanOrEqual(result.length)
    expect(elapsed).toBeLessThan(500)
  })
})

describe('outputColumns', () => {
  it('copies every column unless the destination names some', () => {
    expect(outputColumns(HEADERS, [])).toEqual([0, 1, 2, 3])
    expect(outputColumns(HEADERS, [null, ''])).toEqual([0, 1, 2, 3])
    expect(outputColumns(HEADERS, ['sales', 'Region'])).toEqual([2, 0])
    expect(outputColumns(HEADERS, ['Sales', 'Bogus'])).toEqual({ error: 'The destination heading "Bogus" does not match a column of the list.' })
  })
})
