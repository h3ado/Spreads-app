import { describe, expect, it } from 'vitest'
import { currentRegion, mergeCells, type Rect, selectSpecial, type SpecialCell, type SpecialSheet } from '../../src/audit/gotospecial/logic'
import { parseCell, parseRange, rangeName } from '../../src/io/a1'

type Cells = Record<string, string | number | boolean>

/** Text starting with `=` is a formula; its value follows `|` (a number by default). */
function sheetOf(cells: Cells, hidden: { rows?: number[]; columns?: number[] } = {}): SpecialSheet {
  const grid = new Map<string, SpecialCell>()
  let endRow = -1
  let endColumn = -1
  for (const [address, raw] of Object.entries(cells)) {
    const { row, column } = parseCell(address)!
    endRow = Math.max(endRow, row)
    endColumn = Math.max(endColumn, column)
    if (typeof raw === 'string' && raw.startsWith('=')) {
      const [formula, shown] = raw.split('|')
      const value = shown === undefined ? 1 : shown === 'TRUE' ? true : shown === '' ? null : Number.isNaN(Number(shown)) ? shown : Number(shown)
      grid.set(`${row},${column}`, { formula, value })
    } else grid.set(`${row},${column}`, { formula: null, value: raw })
  }
  return {
    rowCount: 100,
    columnCount: 26,
    cell: (row, column) => grid.get(`${row},${column}`) ?? null,
    rowVisible: (row) => !hidden.rows?.includes(row),
    columnVisible: (column) => !hidden.columns?.includes(column),
    used: () => (endRow < 0 ? null : { endRow, endColumn }),
  }
}

const names = (rects: Rect[]) => rects.map(rangeName)
const active = { row: 0, column: 0 }
const one = [parseRange('A1')!]

const model = sheetOf({
  A1: 'Item', B1: 'Qty', C1: 'Price', D1: 'Total',
  A2: 'Apple', B2: 3, C2: 1.5, D2: '=B2*C2|4.5',
  A3: 'Pear', B3: 2, C3: 2, D3: '=B3*C3|4',
  A4: 'Fig', B4: true, D4: '=B4/C4|#DIV/0!',
  A5: 'Total', B5: '=SUM(B2:B4)|5', D5: '=A5&"!"|Total!',
  A6: '#N/A', D6: '=B5>3|TRUE',
})

describe('Go To Special', () => {
  it('selects formulas, by result type', () => {
    expect(names(selectSpecial(model, { kind: 'formulas', selection: one, active }))).toEqual(['D2:D6', 'B5'])
    const only = (types: Partial<Record<'numbers' | 'text' | 'logicals' | 'errors', boolean>>) =>
      names(selectSpecial(model, { kind: 'formulas', selection: one, active, types: { numbers: false, text: false, logicals: false, errors: false, ...types } }))
    expect(only({ numbers: true })).toEqual(['D2:D3', 'B5'])
    expect(only({ errors: true })).toEqual(['D4'])
    expect(only({ text: true })).toEqual(['D5'])
    expect(only({ logicals: true })).toEqual(['D6'])
  })

  it('selects constants, by type', () => {
    expect(names(selectSpecial(model, { kind: 'constants', selection: one, active }))).toEqual(['A1:D1', 'A2:C3', 'A4:B4', 'A5:A6'])
    const types = { numbers: true, text: false, logicals: false, errors: false }
    expect(names(selectSpecial(model, { kind: 'constants', selection: one, active, types }))).toEqual(['B2:C3'])
    expect(names(selectSpecial(model, { kind: 'constants', selection: one, active, types: { ...types, numbers: false, logicals: true } }))).toEqual(['B4'])
    expect(names(selectSpecial(model, { kind: 'constants', selection: one, active, types: { ...types, numbers: false, errors: true } }))).toEqual(['A6'])
  })

  it('selects blanks inside the used range, or inside the selection', () => {
    expect(names(selectSpecial(model, { kind: 'blanks', selection: one, active }))).toEqual(['C4:C5', 'B6:C6'])
    expect(names(selectSpecial(model, { kind: 'blanks', selection: [parseRange('B4:C5')!], active }))).toEqual(['C4:C5'])
    // Nothing is searched beyond the last used cell.
    expect(names(selectSpecial(model, { kind: 'blanks', selection: [parseRange('C5:F20')!], active }))).toEqual(['C5:C6'])
  })

  it('restricts the search to a multi-cell selection, including several ranges', () => {
    expect(names(selectSpecial(model, { kind: 'formulas', selection: [parseRange('A1:D3')!], active }))).toEqual(['D2:D3'])
    expect(names(selectSpecial(model, { kind: 'formulas', selection: [parseRange('B5:B6')!, parseRange('D2')!, parseRange('B5')!], active }))).toEqual(['D2', 'B5'])
  })

  it('finds row differences against the active cell\'s column', () => {
    const sheet = sheetOf({
      A1: '=X1*2', B1: '=Y1*2', C1: '=Z1*3', D1: '=AA1*2',
      A2: 5, B2: 5, C2: 6, D2: 'five',
      A3: 'a', B3: 'A', C3: 'b',
    })
    expect(names(selectSpecial(sheet, { kind: 'rowDifferences', selection: [parseRange('A1:D3')!], active: { row: 0, column: 0 } }))).toEqual(['C1', 'C2:D3'])
    // The comparison column follows the active cell.
    expect(names(selectSpecial(sheet, { kind: 'rowDifferences', selection: [parseRange('A1:D2')!], active: { row: 0, column: 2 } }))).toEqual(['A1:B2', 'D1:D2'])
  })

  it('finds column differences against the active cell\'s row', () => {
    const sheet = sheetOf({ A1: '=B1+1', A2: '=B2+1', A3: '=B3+2', A4: '=B4+1', B1: 1, B2: 1, B3: 2, B4: 1 })
    expect(names(selectSpecial(sheet, { kind: 'columnDifferences', selection: [parseRange('A1:B4')!], active: { row: 0, column: 0 } }))).toEqual(['A3:B3'])
  })

  it('finds the last cell and the current region', () => {
    expect(names(selectSpecial(model, { kind: 'lastCell', selection: one, active }))).toEqual(['D6'])
    const islands = sheetOf({ B2: 1, C2: 2, B3: 3, C4: 4, F2: 9, F3: 9, B7: 5 })
    expect(rangeName(currentRegion(islands, { row: 2, column: 1 }))).toBe('B2:C4')
    expect(rangeName(currentRegion(islands, { row: 1, column: 5 }))).toBe('F2:F3')
    expect(rangeName(currentRegion(islands, { row: 9, column: 9 }))).toBe('J10')
    expect(names(selectSpecial(islands, { kind: 'currentRegion', selection: one, active: { row: 6, column: 1 } }))).toEqual(['B7'])
  })

  it('selects visible cells only, skipping hidden rows and columns', () => {
    const sheet = sheetOf({ A1: 1, E9: 1 }, { rows: [2, 3], columns: [1] })
    expect(names(selectSpecial(sheet, { kind: 'visibleCells', selection: [parseRange('A1:C6')!], active }))).toEqual(['A1:A2', 'C1:C2', 'A5:A6', 'C5:C6'])
    expect(names(selectSpecial(sheetOf({ A1: 1 }), { kind: 'visibleCells', selection: [parseRange('A1:C6')!], active }))).toEqual(['A1:C6'])
  })

  it('returns nothing when nothing matches or the sheet is empty', () => {
    expect(selectSpecial(sheetOf({ A1: 1 }), { kind: 'formulas', selection: one, active })).toEqual([])
    expect(selectSpecial(sheetOf({}), { kind: 'constants', selection: one, active })).toEqual([])
    expect(selectSpecial(sheetOf({}), { kind: 'lastCell', selection: one, active })).toEqual([])
  })

  it('merges cells into as few rectangles as it can', () => {
    expect(names(mergeCells([[0, 0], [0, 1], [1, 0], [1, 1], [2, 0], [4, 4]]))).toEqual(['A1:B2', 'A3', 'E5'])
    expect(mergeCells([])).toEqual([])
  })
})
