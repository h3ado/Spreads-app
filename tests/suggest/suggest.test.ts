import { describe, expect, it } from 'vitest'
import { analyseBlock, totalsRow } from '../../src/suggest/logic'
import { dismissFor, isDismissed } from '../../src/suggest/settings'
import { parquetWorkbook } from '../../src/io/parquet'
import { columnName } from '../../src/tools/shared/cells'

const SALES = [
  ['Region', 'Product', 'Units', 'Revenue'],
  ['East', 'Pens', 10, 25.5],
  ['West', 'Ink', 4, 12],
  ['East', 'Paper', 7, null],
  ['North', 'Pens', 3, 7.5],
]

describe('smart suggestions: data blocks', () => {
  it('recognises a header row over three or more rows of data', () => {
    expect(analyseBlock(SALES)).toEqual({ rows: 5, columns: 4, numericColumns: [2, 3], labelColumn: true })
  })

  it('needs a header row of distinct labels', () => {
    expect(analyseBlock([[1, 2], [3, 4], [5, 6], [7, 8]])).toBeNull()
    expect(analyseBlock([['A', 'A'], ['x', 1], ['y', 2], ['z', 3]])).toBeNull()
    expect(analyseBlock([['A', null], ['x', 1], ['y', 2], ['z', 3]])).toBeNull()
  })

  it('needs at least three data rows, mostly filled', () => {
    expect(analyseBlock(SALES.slice(0, 3))).toBeNull()
    expect(analyseBlock([['A', 'B', 'C'], ['x', null, null], [null, null, 1], [null, 'y', null]])).toBeNull()
  })

  it('a single column of text is not a table, a single column of numbers is', () => {
    expect(analyseBlock([['Name'], ['a'], ['b'], ['c']])).toBeNull()
    expect(analyseBlock([['Amount'], [1], [2], [3]])).toMatchObject({ numericColumns: [0], labelColumn: false })
  })

  it('builds a totals row of SUBTOTALs under the block', () => {
    const analysis = analyseBlock(SALES)!
    expect(totalsRow(analysis, { startRow: 2, endRow: 6, startColumn: 1 }, columnName)).toEqual([
      { column: 1, value: 'Total' },
      { column: 3, formula: '=SUBTOTAL(109,D4:D7)' },
      { column: 4, formula: '=SUBTOTAL(109,E4:E7)' },
    ])
  })

  it('remembers dismissal per workbook', () => {
    expect(isDismissed('Budget 2027')).toBe(false)
    dismissFor('Budget 2027')
    expect(isDismissed('Budget 2027')).toBe(true)
    expect(isDismissed('Other')).toBe(false)
  })
})

describe('Parquet: rows into a sheet', () => {
  it('writes a bold header, numbers, booleans, text and dates', () => {
    const day = Date.UTC(2024, 2, 5)
    const data = parquetWorkbook('sales', [
      { name: 'id', type: 'BIGINT', kind: 'number' },
      { name: 'ok', type: 'BOOLEAN', kind: 'boolean' },
      { name: 'name', type: 'VARCHAR', kind: 'text' },
      { name: 'day', type: 'DATE', kind: 'date' },
    ], [[1, true, 'a', day], [2, false, null, null]])
    const sheet = data.sheets!['parquet-1']!
    const cells = sheet.cellData as Record<number, Record<number, { v: unknown; t?: number; s?: { bl?: number; n?: { pattern: string } } }>>
    expect(cells[0][0]).toMatchObject({ v: 'id', s: { bl: 1 } })
    expect(cells[1][0]).toMatchObject({ v: 1, t: 2 })
    expect(cells[1][1]).toMatchObject({ v: 1, t: 3 })
    expect(cells[1][2]).toMatchObject({ v: 'a', t: 1 })
    expect(cells[1][3]).toMatchObject({ v: 45356, s: { n: { pattern: 'yyyy-mm-dd' } } })
    expect(cells[2][2]).toBeUndefined()
    expect(sheet.freeze).toMatchObject({ ySplit: 1 })
  })
})
