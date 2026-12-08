import { describe, expect, it } from 'vitest'
import { dedupeMessage, removeDuplicates } from '../../src/tools/dedupe/logic'
import type { Grid } from '../../src/tools/shared/cells'

const PEOPLE: Grid = [
  ['Name', 'City', 'Amount'],
  ['Ann', 'Paris', 10],
  ['Bob', 'Lima', 20],
  ['ann', 'Paris', 10],
  ['Ann', 'Oslo', 10],
  ['Bob', 'Lima', 20],
]

describe('removeDuplicates', () => {
  it('keeps the first occurrence and compares text without regard to case', () => {
    const result = removeDuplicates(PEOPLE, { columns: [0, 1, 2], hasHeaders: true })
    expect(result.keep).toEqual([0, 1, 2, 4])
    expect(result.removed).toEqual([3, 5])
    expect(result.unique).toBe(3)
    expect(dedupeMessage(result)).toBe('2 duplicate values removed; 3 unique values remain.')
  })

  it('can compare case-sensitively', () => {
    const result = removeDuplicates(PEOPLE, { columns: [0, 1, 2], hasHeaders: true, caseSensitive: true })
    expect(result.removed).toEqual([5])
  })

  it('uses only the chosen columns', () => {
    expect(removeDuplicates(PEOPLE, { columns: [0], hasHeaders: true }).keep).toEqual([0, 1, 2])
    expect(removeDuplicates(PEOPLE, { columns: [2], hasHeaders: true }).keep).toEqual([0, 1, 2])
    expect(removeDuplicates(PEOPLE, { columns: [1], hasHeaders: true }).keep).toEqual([0, 1, 2, 4])
  })

  it('treats the first row as data when there are no headers', () => {
    const grid: Grid = [['a'], ['A'], ['b'], ['a']]
    expect(removeDuplicates(grid, { columns: [0], hasHeaders: false }).keep).toEqual([0, 2])
    // With headers the first "a" is the heading, so the second one survives.
    expect(removeDuplicates(grid, { columns: [0], hasHeaders: true }).keep).toEqual([0, 1, 2])
  })

  it('compares numbers by value and never equates a number with text', () => {
    const grid: Grid = [[1], [1.0], ['1'], [1.0000000000000002], [0], [-0], [45292], [45292]]
    const result = removeDuplicates(grid, { columns: [0], hasHeaders: false })
    // 1 and 1.0 are the same value; the text "1" and the next float up are not; 0 equals -0; equal date serials match.
    expect(result.keep).toEqual([0, 2, 3, 4, 6])
  })

  it('trims nothing unless asked', () => {
    const grid: Grid = [['a'], [' a'], ['a '], ['a']]
    expect(removeDuplicates(grid, { columns: [0], hasHeaders: false }).keep).toEqual([0, 1, 2])
    expect(removeDuplicates(grid, { columns: [0], hasHeaders: false, trim: true }).keep).toEqual([0])
  })

  it('treats empty cells, booleans and errors as values', () => {
    const grid: Grid = [[null, 'x'], ['', 'x'], [true, 'x'], ['TRUE', 'x'], [true, 'x'], ['#N/A', 'x'], ['#N/A', 'x'], [null, 'y']]
    expect(removeDuplicates(grid, { columns: [0, 1], hasHeaders: false }).keep).toEqual([0, 2, 3, 5, 7])
  })

  it('does not confuse values that concatenate to the same text', () => {
    const grid: Grid = [['ab', 'c'], ['a', 'bc'], ['', 'abc'], ['abc', null]]
    expect(removeDuplicates(grid, { columns: [0, 1], hasHeaders: false }).removed).toEqual([])
  })

  it('folds Unicode case and composed forms', () => {
    const grid: Grid = [['ÉCOLE'], ['école'], ['école'], ['Straße'], ['STRASSE'], ['ΣΟΦΙΑ'], ['σοφια']]
    // ß does not fold to SS (as in Excel), and the decomposed é matches the composed one.
    expect(removeDuplicates(grid, { columns: [0], hasHeaders: false }).keep).toEqual([0, 3, 4, 5])
  })

  it('handles single-row, single-column, header-only and empty ranges', () => {
    expect(removeDuplicates([['only']], { columns: [0], hasHeaders: false }).keep).toEqual([0])
    expect(removeDuplicates([['Header']], { columns: [0], hasHeaders: true })).toEqual({ keep: [0], removed: [], unique: 0 })
    expect(removeDuplicates([], { columns: [0], hasHeaders: true })).toEqual({ keep: [], removed: [], unique: 0 })
    expect(dedupeMessage(removeDuplicates([['a'], ['b']], { columns: [0], hasHeaders: false }))).toBe('No duplicate values found; 2 unique values remain.')
    expect(dedupeMessage(removeDuplicates([['a'], ['a']], { columns: [0], hasHeaders: false }))).toBe('1 duplicate value removed; 1 unique value remains.')
  })

  it('handles very wide rows', () => {
    const wide = (seed: number) => Array.from({ length: 2000 }, (_, c) => (c === 1999 ? seed : c))
    const grid: Grid = [wide(1), wide(2), wide(1)]
    const columns = Array.from({ length: 2000 }, (_, c) => c)
    expect(removeDuplicates(grid, { columns, hasHeaders: false }).removed).toEqual([2])
  })

  it('deduplicates 100,000 rows in well under a second', () => {
    const grid: Grid = Array.from({ length: 100000 }, (_, i) => [`Customer ${i % 25000}`, i % 7, i % 25000])
    const started = performance.now()
    const result = removeDuplicates(grid, { columns: [0, 2], hasHeaders: false })
    const elapsed = performance.now() - started
    expect(result.unique).toBe(25000)
    expect(result.removed.length).toBe(75000)
    expect(elapsed).toBeLessThan(500)
  })
})
