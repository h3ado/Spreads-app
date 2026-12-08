import { describe, expect, it } from 'vitest'
import { dateSerial, detectHeaders, expandRegion, type Grid, parseDate, parseNumber, parseRect, quoteSheet, rectName, remapReferences, serialParts } from '../../src/tools/shared/cells'

describe('parseNumber', () => {
  it('reads plain, grouped, signed, percent, currency and accounting numbers', () => {
    expect(parseNumber('42')).toBe(42)
    expect(parseNumber(' -3.5 ')).toBe(-3.5)
    expect(parseNumber('1,234,567.89')).toBe(1234567.89)
    expect(parseNumber('12%')).toBe(0.12)
    expect(parseNumber('$1,200')).toBe(1200)
    expect(parseNumber('(250)')).toBe(-250)
    expect(parseNumber('1e3')).toBe(1000)
    expect(parseNumber('.5')).toBe(0.5)
    expect(parseNumber('007')).toBe(7)
  })

  it('rejects text that only resembles a number', () => {
    for (const text of ['', ' ', 'abc', '1,23', '12 apples', '1.2.3', '--1', '-', '.', '(1', '1-2', '$', '%']) expect(parseNumber(text), text).toBeNull()
  })
})

describe('parseDate', () => {
  const day = (y: number, m: number, d: number) => dateSerial(y, m, d)

  it('knows the serial of a date', () => {
    expect(day(2024, 1, 1)).toBe(45292)
    expect(day(1900, 3, 1)).toBe(61)
    expect(serialParts(45292)).toEqual({ year: 2024, month: 1, day: 1, weekday: 1 })
  })

  it('reads ISO, numeric and month-name dates', () => {
    expect(parseDate('2024-01-31')).toBe(day(2024, 1, 31))
    expect(parseDate('2024/1/5')).toBe(day(2024, 1, 5))
    expect(parseDate('1/31/2024')).toBe(day(2024, 1, 31))
    expect(parseDate('31/1/2024', 'DMY')).toBe(day(2024, 1, 31))
    expect(parseDate('24-01-31', 'YMD')).toBe(day(2024, 1, 31))
    expect(parseDate('Jan 5, 2024')).toBe(day(2024, 1, 5))
    expect(parseDate('5 January 2024')).toBe(day(2024, 1, 5))
    expect(parseDate('5-Sep-99')).toBe(day(1999, 9, 5))
    expect(parseDate('Friday, March 1st 2024')).toBe(day(2024, 3, 1))
    expect(parseDate('2024-01-31 12:00')).toBe(day(2024, 1, 31)! + 0.5)
  })

  it('applies the two-digit year rule and the chosen order', () => {
    expect(parseDate('1/2/29')).toBe(day(2029, 1, 2))
    expect(parseDate('1/2/30')).toBe(day(1930, 1, 2))
    expect(parseDate('3/4/2024', 'MDY')).toBe(day(2024, 3, 4))
    expect(parseDate('3/4/2024', 'DMY')).toBe(day(2024, 4, 3))
  })

  it('rejects impossible dates and non-dates', () => {
    for (const text of ['2024-02-30', '13/13/2024', '31/1/2024', 'Jan 32, 2024', 'Foo 5, 2024', '12345', 'hello', '1/2', '2024-1']) expect(parseDate(text), text).toBeNull()
  })
})

describe('detectHeaders', () => {
  it('sees a text row above numbers as headers', () => {
    expect(detectHeaders([['Region', 'Sales'], ['East', 10], ['West', 20]])).toBe(true)
  })

  it('does not take a row with a number for headers', () => {
    expect(detectHeaders([['East', 10], ['West', 20]])).toBe(false)
    expect(detectHeaders([['2023', 'Sales'], ['East', 'x']])).toBe(false)
  })

  it('handles all-text tables', () => {
    expect(detectHeaders([['First', 'Last'], ['Jane', 'Doe'], ['John', 'Smith']])).toBe(true)
    // A label repeated in its column is data, not a heading.
    expect(detectHeaders([['Jane', 'Doe'], ['Jane', 'Smith']])).toBe(false)
    // One all-text column gives nothing to go on.
    expect(detectHeaders([['Name'], ['Jane'], ['John']])).toBe(false)
    expect(detectHeaders([['Name'], ['Jane'], ['John']], { firstRowBold: true })).toBe(true)
  })

  it('needs at least two rows and some label', () => {
    expect(detectHeaders([['Region', 'Sales']])).toBe(false)
    expect(detectHeaders([[null, null], [1, 2]])).toBe(false)
    expect(detectHeaders([])).toBe(false)
  })
})

describe('expandRegion', () => {
  const grid: Grid = [
    [null, null, null, null, null],
    [null, 'a', 'b', null, 'x'],
    [null, 1, null, null, null],
    [null, null, 3, null, null],
    [null, null, null, null, null],
    ['z', null, null, null, null],
  ]
  const has = (r: number, c: number) => grid[r]?.[c] !== null && grid[r]?.[c] !== undefined

  it('grows a single cell to its block, including diagonal neighbours', () => {
    expect(expandRegion(has, { startRow: 2, endRow: 2, startColumn: 1, endColumn: 1 }, 6, 5)).toEqual({ startRow: 1, endRow: 3, startColumn: 1, endColumn: 2 })
  })

  it('leaves a multi-cell selection and an isolated empty cell alone', () => {
    const selection = { startRow: 1, endRow: 2, startColumn: 1, endColumn: 1 }
    expect(expandRegion(has, selection, 6, 5)).toEqual(selection)
    const lonely = { startRow: 3, endRow: 3, startColumn: 4, endColumn: 4 }
    expect(expandRegion(has, lonely, 6, 5)).toEqual(lonely)
  })

  it('stops at the sheet edges', () => {
    expect(expandRegion(() => true, { startRow: 1, endRow: 1, startColumn: 1, endColumn: 1 }, 3, 4)).toEqual({ startRow: 0, endRow: 2, startColumn: 0, endColumn: 3 })
  })
})

describe('references', () => {
  it('parses and prints ranges', () => {
    expect(parseRect('B2:D10')).toEqual({ startRow: 1, endRow: 9, startColumn: 1, endColumn: 3 })
    expect(parseRect('$d$10:$B$2')).toEqual({ startRow: 1, endRow: 9, startColumn: 1, endColumn: 3 })
    expect(parseRect('AA1')).toEqual({ startRow: 0, endRow: 0, startColumn: 26, endColumn: 26 })
    expect(parseRect("'My sheet'!A1:B2")).toEqual({ sheet: 'My sheet', startRow: 0, endRow: 1, startColumn: 0, endColumn: 1 })
    expect(parseRect("'It''s'!A1")?.sheet).toBe("It's")
    expect(rectName({ startRow: 1, endRow: 9, startColumn: 1, endColumn: 27 })).toBe('B2:AB10')
    expect(rectName({ startRow: 0, endRow: 0, startColumn: 0, endColumn: 0 })).toBe('A1')
  })

  it('rejects malformed references', () => {
    for (const text of ['', 'A', '1', 'A0', 'A1:B', 'A1:B2:C3', '!A1', 'hello world']) expect(parseRect(text), text).toBeNull()
  })

  it('quotes sheet names that need it', () => {
    expect(quoteSheet('Sheet1')).toBe('Sheet1')
    expect(quoteSheet('Q1 data')).toBe("'Q1 data'")
    expect(quoteSheet("It's")).toBe("'It''s'")
  })
})

describe('remapReferences', () => {
  // Rows 3 and 5 (zero-based 2 and 4) were removed from A1:C7; the rows below moved up.
  const rows = new Map([[0, 0], [1, 1], [3, 2], [5, 3], [6, 4]])
  const remap = (row: number, column: number) => {
    if (column > 2 || row > 6) return undefined
    const to = rows.get(row)
    return to === undefined ? null : { row: to, column }
  }

  it('follows moved cells, keeps anchors and marks removed cells', () => {
    expect(remapReferences('=B7*2', remap)).toBe('=B5*2')
    expect(remapReferences('=$C$2*3+c4', remap)).toBe('=$C$2*3+C3')
    expect(remapReferences('=SUM(A2:A7)', remap)).toBe('=SUM(A2:A5)')
    expect(remapReferences('=A3+1', remap)).toBe('=#REF!+1')
  })

  it('leaves other sheets, cells outside the block, strings and function names alone', () => {
    expect(remapReferences('=Sheet2!A7+E7+A9', remap)).toBe('=Sheet2!A7+E7+A9')
    expect(remapReferences('="A7"&A7', remap)).toBe('="A7"&A5')
    expect(remapReferences('=LOG10(A7)+ATAN2(1,A6)', remap)).toBe('=LOG10(A5)+ATAN2(1,A4)')
  })
})
