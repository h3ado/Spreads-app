import type { HeadlessEngine } from '../../parity/engine'
import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import { fastStats, fastTuning } from '../../../src/functions/fast'
import { stockMatchWorks } from '../../../src/functions/fast/stock-match'
import { createHeadlessEngine } from '../../parity/engine'

/**
 * Named cases for the fast *IFS and lookup functions: Excel's rules, checked on the fast
 * path (asserted taken) and against the stock functions on the same cells.
 *
 * A1:A12 holds: 5, "5", "north", "NORTH", blank, "", TRUE, #N/A, "a*b", "abc", 7, 5
 * B1:B12 holds: 1, 2, 3, 4, 5, 6, 7, 8, 9, 10, #DIV/0!, 12
 */

const A = [5, '="5"', 'north', 'NORTH', null, '=""', true, '=NA()', 'a*b', 'abc', 7, 5]
const B = [1, 2, 3, 4, 5, 6, 7, 8, 9, 10, '=1/0', 12]

let fast: HeadlessEngine
let stock: HeadlessEngine
const saved = { ...fastTuning }

beforeAll(async () => {
  Object.assign(fastTuning, { minCells: 1, minSightings: 1 })
  fast = createHeadlessEngine({ fast: true })
  stock = createHeadlessEngine({ fast: false })
  const cells: Record<string, string | number | boolean | null> = {}
  A.forEach((v, i) => v !== null && (cells[`A${i + 1}`] = v))
  B.forEach((v, i) => (cells[`B${i + 1}`] = v))
  Object.assign(cells, { D1: 'North', D2: '', D3: 5, D5: 'x' })
  await fast.set(cells)
  await stock.set(cells)
}, 60_000)

afterAll(() => {
  fast.dispose()
  stock.dispose()
  Object.assign(fastTuning, saved)
})

/** Evaluates on both engines; asserts the fast path answered and both agree; returns the value. */
async function both(formula: string, fastPath = true): Promise<unknown> {
  const before = fastStats.fast
  const [mine] = await fast.evaluateAll([formula])
  const [theirs] = await stock.evaluateAll([formula])
  expect(mine, formula).toEqual(theirs)
  if (fastPath) expect(fastStats.fast, `${formula} took the fast path`).toBeGreaterThan(before)
  return mine
}

describe('fast *IFS: Excel criteria rules', () => {
  it('a number criterion matches numbers and numbers stored as text', async () => {
    expect(await both('=COUNTIF(A1:A12,5)')).toBe(3)
    expect(await both('=COUNTIF(A1:A12,"5")')).toBe(3)
    expect(await both('=SUMIFS(B1:B12,A1:A12,"=5")')).toBe(15)
  })

  it('text is compared ignoring case; wildcards and ~ escapes', async () => {
    expect(await both('=COUNTIFS(A1:A12,"north")')).toBe(2)
    expect(await both('=COUNTIFS(A1:A12,"NoRtH")')).toBe(2)
    expect(await both('=COUNTIFS(A1:A12,"a*")')).toBe(2)
    expect(await both('=COUNTIFS(A1:A12,"a~*b")')).toBe(1)
    expect(await both('=COUNTIFS(A1:A12,"?orth")')).toBe(2)
  })

  it('blank criteria and not-equal', async () => {
    // "" matches empty cells and cells holding ""; "<>" matches the others.
    expect(await both('=COUNTIFS(A1:A12,"")')).toBe(2)
    // Univer counts the cell holding "" for "=" too (Excel counts only the empty cell): stock behaviour, kept.
    expect(await both('=COUNTIFS(A1:A12,"=")')).toBe(2)
    expect(await both('=COUNTIFS(A1:A12,"<>")')).toBe(11)
    // "<>5" also counts blanks (and, in Univer, the text "5").
    expect(await both('=COUNTIFS(A1:A12,"<>5")')).toBe(10)
  })

  it('comparisons; logical and error criteria', async () => {
    // A11 (7) matches and B11 is #DIV/0!: an error on a matched row is the result.
    expect(await both('=SUMIFS(B1:B12,A1:A12,">5")')).toBe('#DIV/0!')
    expect(await both('=SUMIFS(B1:B10,A1:A10,">5")')).toBe(0)
    expect(await both('=COUNTIFS(A1:A12,TRUE)')).toBe(1)
    expect(await both('=COUNTIFS(A1:A12,"#N/A")')).toBe(1)
  })

  it('criteria from cells, several criteria intersected', async () => {
    expect(await both('=COUNTIFS(A1:A12,D1)')).toBe(2)
    expect(await both('=SUMIFS(B1:B12,A1:A12,D3,B1:B12,">1")')).toBe(14)
    // COUNTIF reads a blank criterion cell as 0.
    expect(await both('=COUNTIF(A1:A12,D4)')).toBe(0)
  })

  it('errors in the sum range count only on matched rows', async () => {
    expect(await both('=SUMIFS(B1:B12,A1:A12,5)')).toBe(15)
    expect(await both('=SUMIFS(B1:B12,A1:A12,7)')).toBe('#DIV/0!')
    expect(await both('=AVERAGEIFS(B1:B12,A1:A12,5)')).toBe(5)
    expect(await both('=MAXIFS(B1:B12,A1:A12,"north")')).toBe(4)
    expect(await both('=MINIFS(B1:B12,A1:A12,"zzz")')).toBe(0)
    expect(await both('=AVERAGEIF(A1:A12,"zzz",B1:B12)')).toBe('#DIV/0!')
  })

  it('leaves unusual forms to the stock code', async () => {
    // Ranges of different sizes, criteria as an array (spills), non-reference ranges.
    expect(await both('=SUMIFS(B1:B12,A1:A11,5)', false)).toBe('#VALUE!')
    expect(await both('=COUNTIFS(A1:A12,{5,"north"})', false)).toBe(3)
    // SUMIF stretches a smaller sum range to the size of the range (as Excel does).
    expect(await both('=SUMIF(A1:A12,5,B1:B3)', false)).toBe(15)
    expect(await both('=SUMIFS({1,2},{1,2},1)', false)).toBe('#VALUE!')
  })
})

describe('fast exact lookups', () => {
  it('XLOOKUP finds the first, or the last, exact match; text ignores case', async () => {
    expect(await both('=XLOOKUP(5,A1:A12,B1:B12)')).toBe(1)
    expect(await both('=XLOOKUP(5,A1:A12,B1:B12,,0,-1)')).toBe(12)
    expect(await both('=XLOOKUP("NORTH",A1:A12,B1:B12)')).toBe(3)
    // Exact mode: ? and * are plain characters; a number does not match a number stored as text.
    expect(await both('=XLOOKUP("a*b",A1:A12,B1:B12)')).toBe(9)
    expect(await both('=XLOOKUP("5",A1:A12,B1:B12)')).toBe(2)
    expect(await both('=XLOOKUP("zzz",A1:A12,B1:B12,"none")')).toBe('none')
  })

  it('MATCH, XMATCH, INDEX/MATCH, VLOOKUP, HLOOKUP', async () => {
    expect(await both('=MATCH("north",A1:A12,0)')).toBe(3)
    expect(await both('=XMATCH(7,A1:A12)')).toBe(11)
    expect(await both('=XMATCH(5,A1:A12,0,-1)')).toBe(12)
    expect(await both('=INDEX(B1:B12,MATCH(TRUE,A1:A12,0))')).toBe(7)
    expect(await both('=VLOOKUP("abc",A1:B12,2,FALSE)')).toBe(10)
    expect(await both('=HLOOKUP(7,A11:B11,2,FALSE)', true)).toBe('#REF!')
    expect(await both('=VLOOKUP("nope",A1:B12,2,FALSE)')).toBe('#N/A')
  })

  it('leaves wildcard, approximate and blank-matching lookups to the stock code', async () => {
    expect(await both('=MATCH("a*",A1:A12,0)', false)).toBe(9)
    // Univer matches 0 with the blank A5 here (Excel would not): stock behaviour, left to the stock code.
    expect(await both('=VLOOKUP(0,A1:B12,2,FALSE)', false)).toBe(5)
    expect(await both('=XLOOKUP(6,B1:B12,A1:A12,,-1)', false)).toBe(null)
    expect(await both('=XMATCH("",A1:A12)', false)).toBe(5)
  })
})

describe('switch and fail-safe', () => {
  it('the stock engine (fast: false) never takes the fast path', async () => {
    const before = fastStats.fast
    await stock.evaluateAll(['=SUMIFS(B1:B12,A1:A12,5)', '=XLOOKUP(5,A1:A12,B1:B12)'])
    expect(fastStats.fast).toBe(before)
  })

  it('reaches Univer\'s own criteria test (otherwise the fast *IFS stay off)', () => {
    expect(stockMatchWorks()).toBe(true)
  })
})
