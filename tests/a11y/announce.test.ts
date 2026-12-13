import { describe, expect, it } from 'vitest'
import { describeCell } from '../../src/a11y/announce'
import { statusText } from '../../src/a11y/model'

describe('live region text', () => {
  it('says the address, the shown value and the formula', () => {
    expect(describeCell({ row: 2, column: 1, display: '42', formula: '=SUM(B1:B2)' })).toBe('B3, 42, formula =SUM(B1:B2)')
  })

  it('says "blank" for an empty cell and leaves out a missing formula', () => {
    expect(describeCell({ row: 0, column: 0, display: '' })).toBe('A1, blank')
    expect(describeCell({ row: 0, column: 27, display: 'Total' })).toBe('AB1, Total')
  })

  it('adds the selection size, the sheet after a sheet change, and merged areas', () => {
    const selection = { startRow: 0, endRow: 9, startColumn: 0, endColumn: 2 }
    expect(describeCell({ row: 0, column: 0, display: 'Name', selection })).toBe('A1, Name, A1:C10 selected, 30 cells')
    // A one-cell selection is not repeated.
    expect(describeCell({ row: 4, column: 4, display: 'x', selection: { startRow: 4, endRow: 4, startColumn: 4, endColumn: 4 } })).toBe('E5, x')
    expect(describeCell({ row: 0, column: 0, display: '1', sheetName: 'Sales' })).toBe('Sheet Sales, A1, 1')
    expect(describeCell({ row: 0, column: 0, display: 'Title', merged: { startRow: 0, endRow: 0, startColumn: 0, endColumn: 3 } })).toBe('A1, merged A1:D1, Title')
  })

  it('flattens line breaks and clips very long text', () => {
    expect(describeCell({ row: 0, column: 0, display: 'two\nlines' })).toBe('A1, two lines')
    const long = describeCell({ row: 0, column: 0, display: 'x'.repeat(500) })
    expect(long.length).toBeLessThan(220)
    expect(long.endsWith('…')).toBe(true)
  })

  it('words the status bar as Excel does', () => {
    expect(statusText(null)).toBe('Accessibility: Checking…')
    expect(statusText({ errors: 0, warnings: 0 })).toBe('Accessibility: Good to go')
    expect(statusText({ errors: 1, warnings: 0 })).toBe('Accessibility: Investigate')
    expect(statusText({ errors: 0, warnings: 2 })).toBe('Accessibility: Investigate')
  })
})
