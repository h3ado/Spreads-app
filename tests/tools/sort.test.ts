import { describe, expect, it } from 'vitest'
import type { Raw } from '../../src/tools/shared/cells'
import { BUILT_IN_LISTS, compareValues, isIdentity, normalizeColor, parseList, sortOrder } from '../../src/tools/sort/logic'

const column = (values: Raw[]) => values.map((value) => [value])
const sorted = (values: Raw[], order: number[]) => order.map((i) => values[i])

describe('sortOrder by value', () => {
  it('orders numbers, then text, then booleans, then errors, with blanks last', () => {
    const values: Raw[] = ['pear', 3, null, true, '#N/A', 'Apple', -1, false, '', 10]
    const order = sortOrder({ values: column(values) }, [{ on: 'value', index: 0, order: 'asc' }])
    expect(sorted(values, order)).toEqual([-1, 3, 10, 'Apple', 'pear', false, true, '#N/A', null, ''])
  })

  it('keeps blanks last when descending', () => {
    const values: Raw[] = [null, 2, 'b', 1, null, 'a']
    const order = sortOrder({ values: column(values) }, [{ on: 'value', index: 0, order: 'desc' }])
    expect(sorted(values, order)).toEqual(['b', 'a', 2, 1, null, null])
  })

  it('is stable and case-insensitive by default', () => {
    const values: Raw[] = ['b', 'A', 'a', 'B', 'a']
    expect(sortOrder({ values: column(values) }, [{ on: 'value', index: 0, order: 'asc' }])).toEqual([1, 2, 4, 0, 3])
  })

  it('puts lowercase before uppercase when case-sensitive', () => {
    const values: Raw[] = ['B', 'a', 'A', 'b']
    const order = sortOrder({ values: column(values) }, [{ on: 'value', index: 0, order: 'asc' }], { caseSensitive: true })
    expect(sorted(values, order)).toEqual(['a', 'A', 'b', 'B'])
  })

  it('sorts numbers stored as text as text, and accented letters next to their base letter', () => {
    const values: Raw[] = ['10', 9, '9', 'é', 'f', 'e', 100]
    const order = sortOrder({ values: column(values) }, [{ on: 'value', index: 0, order: 'asc' }])
    expect(sorted(values, order)).toEqual([9, 100, '10', '9', 'e', 'é', 'f'])
  })

  it('sorts by several levels', () => {
    const values: Raw[][] = [['East', 2], ['West', 1], ['East', 1], ['West', 3]]
    expect(sortOrder({ values }, [{ on: 'value', index: 0, order: 'asc' }, { on: 'value', index: 1, order: 'desc' }])).toEqual([0, 2, 3, 1])
  })

  it('handles empty input, one record and no levels', () => {
    expect(sortOrder({ values: [] }, [{ on: 'value', index: 0, order: 'asc' }])).toEqual([])
    expect(sortOrder({ values: [['x']] }, [{ on: 'value', index: 0, order: 'asc' }])).toEqual([0])
    expect(isIdentity(sortOrder({ values: column([3, 1, 2]) }, []))).toBe(true)
  })

  it('compares values of one type', () => {
    expect(compareValues(1, 2)).toBeLessThan(0)
    expect(compareValues('b', 'A')).toBeGreaterThan(0)
    expect(compareValues('#REF!', '#N/A')).toBe(0)
    expect(compareValues(false, true)).toBeLessThan(0)
  })
})

describe('sortOrder by custom list', () => {
  it('follows the list order, ignoring case, with unlisted values after it', () => {
    const values: Raw[] = ['Wed', 'zebra', 'mon', 'Sun', 'apple', null, 'Fri']
    const order = sortOrder({ values: column(values) }, [{ on: 'list', index: 0, list: BUILT_IN_LISTS[0], order: 'asc' }])
    expect(sorted(values, order)).toEqual(['Sun', 'mon', 'Wed', 'Fri', 'apple', 'zebra', null])
  })

  it('reverses the list when descending', () => {
    const values: Raw[] = ['March', 'January', 'December', 'other']
    const order = sortOrder({ values: column(values) }, [{ on: 'list', index: 0, list: BUILT_IN_LISTS[3], order: 'desc' }])
    expect(sorted(values, order)).toEqual(['December', 'March', 'January', 'other'])
  })

  it('works with a user-defined list', () => {
    const values: Raw[] = ['Low', 'High', 'Medium', 'High']
    const order = sortOrder({ values: column(values) }, [{ on: 'list', index: 0, list: parseList('High, Medium\nLow, high'), order: 'asc' }])
    expect(sorted(values, order)).toEqual(['High', 'High', 'Medium', 'Low'])
    expect(parseList(' a ,, b\n\nA ')).toEqual(['a', 'b'])
  })
})

describe('sortOrder by colour', () => {
  const values = column(['a', 'b', 'c', 'd', 'e'])
  const fills = column(['#FF0000', null, 'rgb(255, 0, 0)', '#00ff00', '#f00']) as (string | null)[][]

  it('moves the chosen fill colour to the top or bottom, keeping the rest in order', () => {
    expect(sortOrder({ values, fills }, [{ on: 'fill', index: 0, color: '#ff0000', position: 'top' }])).toEqual([0, 2, 4, 1, 3])
    expect(sortOrder({ values, fills }, [{ on: 'fill', index: 0, color: '#ff0000', position: 'bottom' }])).toEqual([1, 3, 0, 2, 4])
  })

  it('can target cells with no colour, and font colours', () => {
    expect(sortOrder({ values, fills }, [{ on: 'fill', index: 0, color: null, position: 'top' }])).toEqual([1, 0, 2, 3, 4])
    const fonts = column([null, '#0000FF', null, '#00f', null]) as (string | null)[][]
    expect(sortOrder({ values, fonts }, [{ on: 'font', index: 0, color: '#0000ff', position: 'top' }])).toEqual([1, 3, 0, 2, 4])
  })

  it('combines colour levels with value levels', () => {
    const order = sortOrder({ values, fills }, [
      { on: 'fill', index: 0, color: '#f00', position: 'top' },
      { on: 'fill', index: 0, color: '#0f0', position: 'top' },
      { on: 'value', index: 0, order: 'desc' },
    ])
    expect(order).toEqual([4, 2, 0, 3, 1])
  })

  it('normalises colour spellings', () => {
    expect(normalizeColor('#FFF')).toBe('#ffffff')
    expect(normalizeColor('rgba(1, 2, 3, 0.5)')).toBe('#010203')
    expect(normalizeColor(' #AbCdEf ')).toBe('#abcdef')
    expect(normalizeColor(null)).toBeNull()
    expect(normalizeColor('')).toBeNull()
  })
})

describe('left to right', () => {
  it('sorts columns by the values of a row: the keys are simply the columns', () => {
    // Row 0 holds the months; each "record" is one column, with one key value per sort row.
    const header: Raw[] = ['Mar', 'Jan', 'Feb']
    const order = sortOrder({ values: header.map((value) => [value]) }, [{ on: 'list', index: 0, list: BUILT_IN_LISTS[2], order: 'asc' }])
    expect(order).toEqual([1, 2, 0])
  })
})

describe('performance', () => {
  it('sorts 100,000 records by two levels', () => {
    const values: Raw[][] = Array.from({ length: 100000 }, (_, i) => [`name ${(i * 7919) % 1000}`, (i * 31) % 977])
    const started = performance.now()
    const order = sortOrder({ values }, [{ on: 'value', index: 0, order: 'asc' }, { on: 'value', index: 1, order: 'desc' }])
    expect(performance.now() - started).toBeLessThan(3000)
    expect(order.length).toBe(100000)
    expect(values[order[0]][0]).toBe('name 0')
  })
})
