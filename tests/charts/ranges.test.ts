import { describe, expect, it } from 'vitest'
import {
  formatSourceRef, insertColumns, insertRows, moveColumns, moveRows, parseSourceRef, rangesIntersect, removeColumns,
  removeRows, sameRange,
} from '../../src/charts/ranges'

const range = { startRow: 5, endRow: 10, startColumn: 1, endColumn: 3 }

describe('following inserted and deleted rows and columns', () => {
  it('shifts when rows are inserted above and stretches when inserted inside', () => {
    expect(insertRows(range, 2, 3)).toMatchObject({ startRow: 8, endRow: 13 })
    expect(insertRows(range, 5, 1)).toMatchObject({ startRow: 6, endRow: 11 })
    expect(insertRows(range, 7, 2)).toMatchObject({ startRow: 5, endRow: 12 })
    expect(insertRows(range, 11, 4)).toEqual(range)
  })

  it('does the same for columns', () => {
    expect(insertColumns(range, 0, 2)).toMatchObject({ startColumn: 3, endColumn: 5 })
    expect(insertColumns(range, 2, 1)).toMatchObject({ startColumn: 1, endColumn: 4 })
    expect(insertColumns(range, 4, 1)).toEqual(range)
  })

  it('shrinks or shifts when rows are removed', () => {
    expect(removeRows(range, 0, 2)).toMatchObject({ startRow: 3, endRow: 8 })
    expect(removeRows(range, 7, 2)).toMatchObject({ startRow: 5, endRow: 8 })
    // Deleting across the end keeps the rows before it; across the start keeps the rows after it.
    expect(removeRows(range, 8, 5)).toMatchObject({ startRow: 5, endRow: 7 })
    expect(removeRows(range, 3, 4)).toMatchObject({ startRow: 3, endRow: 6 })
    expect(removeRows(range, 12, 3)).toEqual(range)
  })

  it('reports a fully deleted range', () => {
    expect(removeRows(range, 5, 6)).toBeNull()
    expect(removeRows(range, 0, 50)).toBeNull()
    expect(removeColumns(range, 1, 3)).toBeNull()
    expect(removeColumns(range, 3, 1)).toMatchObject({ startColumn: 1, endColumn: 2 })
  })

  it('undoes an insert with the matching removal', () => {
    for (const at of [0, 5, 7, 10, 11, 20]) {
      expect(removeRows(insertRows(range, at, 3), at, 3)).toEqual(range)
      expect(removeColumns(insertColumns(range, at, 2), at, 2)).toEqual(range)
    }
  })

  it('follows moved rows and columns', () => {
    // The whole range is inside the moved block: it travels with it.
    expect(moveRows(range, 5, 6, 20)).toMatchObject({ startRow: 14, endRow: 19 })
    expect(moveRows(range, 5, 6, 0)).toMatchObject({ startRow: 0, endRow: 5 })
    // Rows moved from above to below the range pull it up; the other way pushes it down.
    expect(moveRows(range, 0, 2, 20)).toMatchObject({ startRow: 3, endRow: 8 })
    expect(moveRows(range, 20, 2, 0)).toMatchObject({ startRow: 7, endRow: 12 })
    // A move entirely below the range leaves it alone.
    expect(moveRows(range, 20, 2, 30)).toEqual(range)
    expect(moveColumns(range, 1, 3, 10)).toMatchObject({ startColumn: 7, endColumn: 9 })
  })

  it('tests intersection and equality', () => {
    expect(rangesIntersect(range, { startRow: 10, endRow: 12, startColumn: 3, endColumn: 8 })).toBe(true)
    expect(rangesIntersect(range, { startRow: 11, endRow: 12, startColumn: 1, endColumn: 3 })).toBe(false)
    expect(rangesIntersect(range, { startRow: 5, endRow: 10, startColumn: 4, endColumn: 4 })).toBe(false)
    expect(sameRange(range, { ...range })).toBe(true)
    expect(sameRange(range, { ...range, endRow: 11 })).toBe(false)
  })
})

describe('source references', () => {
  it('parses plain, absolute and sheet-qualified ranges', () => {
    expect(parseSourceRef('A1:C5')).toEqual({ sheet: null, range: { startRow: 0, endRow: 4, startColumn: 0, endColumn: 2 } })
    expect(parseSourceRef(' $b$2:$d$9 ')).toEqual({ sheet: null, range: { startRow: 1, endRow: 8, startColumn: 1, endColumn: 3 } })
    expect(parseSourceRef('Sheet2!A1:B2')?.sheet).toBe('Sheet2')
    expect(parseSourceRef("'Q1 data'!A1:B2")?.sheet).toBe('Q1 data')
    expect(parseSourceRef("'It''s'!A1")).toEqual({ sheet: "It's", range: { startRow: 0, endRow: 0, startColumn: 0, endColumn: 0 } })
    expect(parseSourceRef('=Sheet2!C3:A1')?.range).toEqual({ startRow: 0, endRow: 2, startColumn: 0, endColumn: 2 })
  })

  it('rejects text that is not a range', () => {
    for (const text of ['', 'hello', 'A1:', 'A:B', '1:5', 'A1:B2:C3', '!A1', 'A0']) {
      expect(parseSourceRef(text), text).toBeNull()
    }
  })

  it('writes references back, quoting sheet names that need it', () => {
    const cells = { startRow: 0, endRow: 4, startColumn: 0, endColumn: 2 }
    expect(formatSourceRef(null, cells)).toBe('A1:C5')
    expect(formatSourceRef('Sheet2', cells)).toBe('Sheet2!A1:C5')
    expect(formatSourceRef('Q1 data', cells)).toBe("'Q1 data'!A1:C5")
    expect(formatSourceRef("It's", cells)).toBe("'It''s'!A1:C5")
    expect(parseSourceRef(formatSourceRef("It's", cells))).toEqual({ sheet: "It's", range: cells })
  })
})
