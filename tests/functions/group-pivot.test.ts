import type { BaseValueObject } from '@univerjs/engine-formula'
import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import { GroupBy, PivotBy } from '../../src/functions/group-pivot'
import { createHeadlessEngine, type HeadlessEngine } from '../parity/engine'
import { array, column, empty, err, ErrorType, num, plain, type Plain } from './support'

/**
 * GROUPBY and PIVOTBY read their arguments as syntax nodes (a bare `SUM` is a name, not a
 * value), so calling the classes directly needs stand-in nodes: a value node carries its
 * value, a name node carries a function token and no value.
 */
type Node = Parameters<GroupBy['calculateAst']>[0][number]
const stubs = new Map<object, BaseValueObject | null>()
function valueNode(value: BaseValueObject | null): Node {
  const stub = { getToken: () => '', getChildren: () => [] }
  stubs.set(stub, value)
  return stub as unknown as Node
}
function nameNode(token: string, children: Node[] = []): Node {
  const stub = { getToken: () => token, getChildren: () => children }
  stubs.set(stub, null)
  return stub as unknown as Node
}
const getVariant = (node: Node) => stubs.get(node) ?? null
const skip = () => valueNode(empty())

const groupBy = new GroupBy('GROUPBY')
const pivotBy = new PivotBy('PIVOTBY')
const group = (...args: Node[]) => plain(groupBy.calculateAst(args, getVariant))
const pivot = (...args: Node[]) => plain(pivotBy.calculateAst(args, getVariant))

const REGION = column(['East', 'West', 'East', 'North', 'West', 'East'])
const PRODUCT = column(['Pen', 'Pen', 'Ink', 'Pen', 'Ink', 'Pen'])
const AMOUNT = column([10, 20, 30, 40, 50, 60])
const region = () => valueNode(REGION)
const product = () => valueNode(PRODUCT)
const amount = () => valueNode(AMOUNT)

describe('GROUPBY', () => {
  it('sums by key, sorted ascending, with a total row', () => {
    expect(group(region(), amount(), nameNode('SUM'))).toEqual([['East', 100], ['North', 40], ['West', 70], ['Total', 210]])
  })

  it('knows the aggregate names Excel accepts', () => {
    const one = (name: string) => (group(region(), amount(), nameNode(name), skip(), valueNode(num(0))) as Plain[][])[0][1]
    expect(one('AVERAGE')).toBeCloseTo(100 / 3, 12)
    expect(one('COUNT')).toBe(3)
    expect(one('COUNTA')).toBe(3)
    expect(one('MAX')).toBe(60)
    expect(one('MIN')).toBe(10)
    expect(one('MEDIAN')).toBe(30)
    expect(one('PRODUCT')).toBe(18000)
    expect(one('STDEV.S')).toBeCloseTo(25.166114784235834, 12)
    expect(one('STDEV.P')).toBeCloseTo(20.548046676563256, 12)
    expect(one('VAR.S')).toBeCloseTo(633.3333333333334, 10)
    expect(one('VAR.P')).toBeCloseTo(422.22222222222223, 10)
    expect(one('ARRAYTOTEXT')).toBe('10, 30, 60')
    expect(one('CONCAT')).toBe('103060')
    expect(one('PERCENTOF')).toBeCloseTo(100 / 210, 12)
    expect(one('_xlfn.SUM')).toBe(100)
    expect(one('MODE.SNGL')).toBe(ErrorType.NA)
  })

  it('puts several functions side by side under a header row', () => {
    expect(group(region(), amount(), nameNode('HSTACK', [nameNode('SUM'), nameNode('MAX')]))).toEqual([
      [null, 'SUM', 'MAX'].map((v) => v ?? ''),
      ['East', 100, 60],
      ['North', 40, 40],
      ['West', 70, 50],
      ['Total', 210, 60],
    ])
  })

  it('aggregates every value column', () => {
    const two = valueNode(array([[1, 10], [2, 20], [3, 30], [4, 40], [5, 50], [6, 60]]))
    expect(group(region(), two, nameNode('SUM'), skip(), valueNode(num(0)))).toEqual([['East', 10, 100], ['North', 4, 40], ['West', 7, 70]])
  })

  it('handles headers: detected, hidden, shown, generated', () => {
    const keys = valueNode(column(['Region', 'East', 'West', 'East']))
    const vals = valueNode(column(['Sales', 1, 2, 3]))
    const body = [['East', 4], ['West', 2], ['Total', 6]]
    expect(group(keys, vals, nameNode('SUM'))).toEqual(body) // detected: text above a number
    expect(group(keys, vals, nameNode('SUM'), valueNode(num(1)))).toEqual(body)
    expect(group(keys, vals, nameNode('SUM'), valueNode(num(3)))).toEqual([['Region', 'Sales'], ...body])
    expect(group(region(), amount(), nameNode('COUNT'), valueNode(num(2)), valueNode(num(0)))).toEqual([['Row Field 1', 'Value 1'], ['East', 3], ['North', 1], ['West', 2]])
    // Told there are no headers, the header row is data like any other.
    expect((group(keys, vals, nameNode('COUNTA'), valueNode(num(0))) as Plain[][]).map((row) => row[0])).toEqual(['East', 'Region', 'West', 'Total'])
    expect(group(keys, vals, nameNode('SUM'), valueNode(num(4)))).toBe(ErrorType.VALUE)
  })

  it('places totals as asked', () => {
    expect(group(region(), amount(), nameNode('SUM'), skip(), valueNode(num(0)))).toEqual([['East', 100], ['North', 40], ['West', 70]])
    expect((group(region(), amount(), nameNode('SUM'), skip(), valueNode(num(-1))) as Plain[][])[0]).toEqual(['Total', 210])
    expect(group(region(), amount(), nameNode('SUM'), skip(), valueNode(num(3)))).toBe(ErrorType.VALUE)
  })

  it('adds subtotals for two row fields', () => {
    const keys = valueNode(array([['East', 'Pen'], ['West', 'Pen'], ['East', 'Ink'], ['West', 'Ink'], ['East', 'Pen']]))
    const vals = valueNode(column([1, 2, 3, 4, 5]))
    expect(group(keys, vals, nameNode('SUM'), skip(), valueNode(num(2)))).toEqual([
      ['East', 'Ink', 3],
      ['East', 'Pen', 6],
      ['East', '', 9],
      ['West', 'Ink', 4],
      ['West', 'Pen', 2],
      ['West', '', 6],
      ['Grand Total', '', 15],
    ])
  })

  it('sorts by a key or a value column, either direction', () => {
    const keysOf = (order: BaseValueObject) => (group(region(), amount(), nameNode('SUM'), skip(), valueNode(num(0)), valueNode(order)) as Plain[][]).map((row) => row[0])
    expect(keysOf(num(-1))).toEqual(['West', 'North', 'East'])
    expect(keysOf(num(2))).toEqual(['North', 'West', 'East'])
    expect(keysOf(num(-2))).toEqual(['East', 'West', 'North'])
    expect(group(region(), amount(), nameNode('SUM'), skip(), skip(), valueNode(num(3)))).toBe(ErrorType.VALUE)
  })

  it('filters rows', () => {
    const keep = valueNode(column([true, true, false, true, false, true]))
    expect(group(region(), amount(), nameNode('SUM'), skip(), skip(), skip(), keep)).toEqual([['East', 70], ['North', 40], ['West', 20], ['Total', 130]])
    expect(group(region(), amount(), nameNode('SUM'), skip(), skip(), skip(), valueNode(column([true, false])))).toBe(ErrorType.VALUE)
  })

  it('groups text without regard to case and keeps numbers apart from text', () => {
    const keys = valueNode(column(['a', 'A', 1, '1']))
    const vals = valueNode(column([1, 2, 3, 4]))
    expect(group(keys, vals, nameNode('SUM'), skip(), valueNode(num(0)))).toEqual([[1, 3], ['1', 4], ['a', 3]])
  })

  it('reports bad input', () => {
    expect(group(region(), valueNode(column([1, 2])), nameNode('SUM'))).toBe(ErrorType.VALUE) // sizes differ
    expect(group(region(), amount(), nameNode('NOSUCH'))).toBe(ErrorType.VALUE)
    expect(group(region(), amount(), valueNode(num(1)))).toBe(ErrorType.VALUE)
    expect(group(valueNode(err(ErrorType.REF)), amount(), nameNode('SUM'))).toBe(ErrorType.REF)
    const withError = valueNode(column([1, err(ErrorType.DIV_BY_ZERO), 3, 4, 5, 6]))
    expect((group(region(), withError, nameNode('SUM')) as Plain[][])[2]).toEqual(['West', ErrorType.DIV_BY_ZERO])
  })
})

describe('PIVOTBY', () => {
  it('cross-tabulates with totals on both axes', () => {
    expect(pivot(region(), product(), amount(), nameNode('SUM'))).toEqual([
      ['', 'Ink', 'Pen', 'Total'],
      ['East', 30, 70, 100],
      ['North', '', 40, 40],
      ['West', 50, 20, 70],
      ['Total', 80, 130, 210],
    ])
  })

  it('omits or moves totals', () => {
    expect(pivot(region(), product(), amount(), nameNode('SUM'), skip(), valueNode(num(0)), skip(), valueNode(num(0)))).toEqual([
      ['', 'Ink', 'Pen'],
      ['East', 30, 70],
      ['North', '', 40],
      ['West', 50, 20],
    ])
    const flipped = pivot(region(), product(), amount(), nameNode('SUM'), skip(), valueNode(num(-1)), skip(), valueNode(num(-1))) as Plain[][]
    expect(flipped[0]).toEqual(['', 'Total', 'Ink', 'Pen'])
    expect(flipped[1]).toEqual(['Total', 210, 80, 130])
  })

  it('sorts rows and columns by key or by total', () => {
    const sorted = pivot(region(), product(), amount(), nameNode('SUM'), skip(), skip(), valueNode(num(-2)), skip(), valueNode(num(-1))) as Plain[][]
    expect(sorted[0]).toEqual(['', 'Pen', 'Ink', 'Total'])
    expect(sorted.map((row) => row[0])).toEqual(['', 'East', 'West', 'North', 'Total'])
  })

  it('measures PERCENTOF against the total relative_to names', () => {
    const run = (relativeTo: number) => pivot(region(), product(), amount(), nameNode('PERCENTOF'), skip(), skip(), skip(), skip(), skip(), skip(), valueNode(num(relativeTo))) as number[][]
    expect(run(0)[1][1]).toBeCloseTo(30 / 80, 12) // East/Ink of the Ink column
    expect(run(1)[1][1]).toBeCloseTo(30 / 100, 12) // ... of the East row
    expect(run(2)[1][1]).toBeCloseTo(30 / 210, 12) // ... of everything
    expect(run(0)[4][3]).toBe(1)
    expect(run(2)[4][1]).toBeCloseTo(80 / 210, 12)
    expect(pivot(region(), product(), amount(), nameNode('SUM'), skip(), skip(), skip(), skip(), skip(), skip(), valueNode(num(5)))).toBe(ErrorType.VALUE)
  })

  it('shows headers and several value columns', () => {
    const keys = valueNode(column(['Region', 'East', 'West', 'East']))
    const cols = valueNode(column(['Product', 'Pen', 'Pen', 'Ink']))
    const vals = valueNode(array([['Qty', 'Sales'], [1, 10], [2, 20], [3, 30]]))
    expect(pivot(keys, cols, vals, nameNode('SUM'), valueNode(num(3)))).toEqual([
      ['', 'Ink', 'Ink', 'Pen', 'Pen', 'Total', 'Total'],
      ['Region', 'Qty', 'Sales', 'Qty', 'Sales', 'Qty', 'Sales'],
      ['East', 3, 30, 1, 10, 4, 40],
      ['West', '', '', 2, 20, 2, 20],
      ['Total', 3, 30, 3, 30, 6, 60],
    ])
  })

  it('handles two column fields with one header row each', () => {
    const cols = valueNode(array([['Pen', 'S'], ['Pen', 'L'], ['Ink', 'S'], ['Pen', 'S'], ['Ink', 'S'], ['Pen', 'L']]))
    const result = pivot(region(), cols, amount(), nameNode('SUM'), skip(), valueNode(num(0)), skip(), valueNode(num(0))) as Plain[][]
    expect(result[0]).toEqual(['', 'Ink', 'Pen', 'Pen'])
    expect(result[1]).toEqual(['', 'S', 'L', 'S'])
    expect(result[2]).toEqual(['East', 30, 60, 10])
  })

  it('filters, and reports bad input', () => {
    const keep = valueNode(column([true, false, true, false, true, false]))
    expect(pivot(region(), product(), amount(), nameNode('SUM'), skip(), skip(), skip(), skip(), skip(), keep)).toEqual([
      ['', 'Ink', 'Pen', 'Total'],
      ['East', 30, 10, 40],
      ['West', 50, '', 50],
      ['Total', 80, 10, 90],
    ])
    expect(pivot(region(), valueNode(column(['a'])), amount(), nameNode('SUM'))).toBe(ErrorType.VALUE)
    expect(pivot(region(), product(), amount(), nameNode('HSTACK', [nameNode('SUM'), nameNode('MAX')]))).toBe(ErrorType.VALUE)
    expect(pivot(region(), product(), valueNode(err(ErrorType.NA)), nameNode('SUM'))).toBe(ErrorType.NA)
  })
})

describe('GROUPBY and PIVOTBY in the engine', () => {
  let engine: HeadlessEngine
  beforeAll(async () => {
    engine = createHeadlessEngine()
    await engine.set({
      A1: 'Region', B1: 'Product', C1: 'Sales',
      A2: 'East', B2: 'Pen', C2: 10,
      A3: 'West', B3: 'Pen', C3: 20,
      A4: 'East', B4: 'Ink', C4: 30,
      A5: 'West', B5: 'Ink', C5: 50,
    })
  })
  afterAll(() => engine.dispose())

  it('accepts a bare function name, a LAMBDA, and ranges', async () => {
    expect(await engine.evaluateArray('=GROUPBY(A2:A5,C2:C5,SUM)')).toEqual([['East', 40], ['West', 70], ['Total', 110]])
    expect(await engine.evaluateArray('=GROUPBY(A2:A5,C2:C5,AVERAGE,,0)')).toEqual([['East', 20], ['West', 35]])
    expect(await engine.evaluateArray('=GROUPBY(A2:A5,C2:C5,LAMBDA(v,MAX(v)-MIN(v)),,0)')).toEqual([['East', 20], ['West', 30]])
    expect(await engine.evaluateArray('=GROUPBY(A2:A5,C2:C5,LAMBDA(part,whole,SUM(part)/SUM(whole)),,0)')).toEqual([['East', 40 / 110], ['West', 70 / 110]].map(([k, v]) => [k, expect.closeTo(v as number, 10)]))
    expect(await engine.evaluateArray('=GROUPBY(A1:A5,C1:C5,SUM,3,0)')).toEqual([['Region', 'Sales'], ['East', 40], ['West', 70]])
    expect(await engine.evaluateArray('=GROUPBY(A2:A5,C2:C5,SUM,,0,,C2:C5>15)')).toEqual([['East', 30], ['West', 70]])
  })

  it('pivots a range', async () => {
    expect(await engine.evaluateArray('=PIVOTBY(A2:A5,B2:B5,C2:C5,SUM)')).toEqual([
      [null, 'Ink', 'Pen', 'Total'],
      ['East', 30, 10, 40],
      ['West', 50, 20, 70],
      ['Total', 80, 30, 110],
    ])
    expect(await engine.evaluate('=INDEX(PIVOTBY(A2:A5,B2:B5,C2:C5,PERCENTOF,,,,,,,2),2,2)')).toBeCloseTo(30 / 110, 10)
  })
})
