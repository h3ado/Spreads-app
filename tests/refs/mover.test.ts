import { describe, expect, it } from 'vitest'
import { hasRefError, moveArea, moveCell, moveFormula, moveFormulaAll, type MoverContext, quoteSheet, type RefChange, renameSheetsInFormula } from '../../src/refs/mover'

const ctx: MoverContext = {
  homeSheetId: 's1',
  sheets: [
    { id: 's1', name: 'Sheet1' },
    { id: 's2', name: 'Data' },
    { id: 's3', name: 'Q1 Plan' },
    { id: 's4', name: "Bob's" },
  ],
}
const rows = (kind: 'insert' | 'remove', at: number, count = 1, sheetId = 's1'): RefChange => ({ kind, axis: 'row', sheetId, at, count })
const cols = (kind: 'insert' | 'remove', at: number, count = 1, sheetId = 's1'): RefChange => ({ kind, axis: 'column', sheetId, at, count })
const move = (text: string, change: RefChange, context = ctx) => moveFormula(text, change, context)

describe('reference mover: rows and columns inserted', () => {
  it('pushes references below or right of the insert', () => {
    // Insert one row above row 1 (index 0).
    expect(move('Sheet1!A1:B3', rows('insert', 0))).toBe('Sheet1!A2:B4')
    expect(move('=Sheet1!B2', rows('insert', 0))).toBe('=Sheet1!B3')
    expect(move('=B2*2', rows('insert', 1))).toBe('=B3*2')
    expect(move('=B2*2', rows('insert', 2))).toBe('=B2*2')
    expect(move('=SUM(C1:C9)', cols('insert', 0, 2))).toBe('=SUM(E1:E9)')
  })

  it('grows a range when rows are inserted inside it, not at its end', () => {
    expect(move('=SUM(A2:A5)', rows('insert', 3, 2))).toBe('=SUM(A2:A7)')
    expect(move('=SUM(A2:A5)', rows('insert', 5))).toBe('=SUM(A2:A5)')
    expect(move('=SUM(A2:A5)', rows('insert', 1))).toBe('=SUM(A3:A6)')
  })

  it('keeps $ marks and a reversed range', () => {
    expect(move('=$B$2+B$2+$B2', rows('insert', 0))).toBe('=$B$3+B$3+$B3')
    expect(move('=SUM(B5:B2)', rows('insert', 0))).toBe('=SUM(B6:B3)')
  })

  it('leaves other sheets, strings, names and function names alone', () => {
    expect(move('=Data!A1+A1', rows('insert', 0))).toBe('=Data!A1+A2')
    expect(move('=Data!A1+A1', rows('insert', 0, 1, 's2'))).toBe('=Data!A2+A1')
    expect(move('="A1"&A1', rows('insert', 0))).toBe('="A1"&A2')
    expect(move('=LOG10(A1)+Revenue+Tax_2', rows('insert', 0))).toBe('=LOG10(A2)+Revenue+Tax_2')
    expect(move('=[Book2.xlsx]Sheet1!A1+A1', rows('insert', 0))).toBe('=[Book2.xlsx]Sheet1!A1+A2')
  })

  it('reads quoted sheet names and escaped quotes', () => {
    expect(move("='Q1 Plan'!C3:D4", rows('insert', 0, 1, 's3'))).toBe("='Q1 Plan'!C4:D5")
    expect(move("='Bob''s'!A1", rows('insert', 0, 1, 's4'))).toBe("='Bob''s'!A2")
    expect(move("=sheet1!a1", rows('insert', 0))).toBe('=sheet1!a2'.replace('a2', 'A2'))
  })

  it('moves whole-row references along rows only and whole-column references along columns only', () => {
    expect(move('=SUM(A:C)', rows('insert', 0))).toBe('=SUM(A:C)')
    expect(move('=SUM(A:C)', cols('insert', 0))).toBe('=SUM(B:D)')
    expect(move('=SUM(B:C)', cols('insert', 2))).toBe('=SUM(B:D)')
    expect(move('=SUM(3:5)', rows('insert', 0, 2))).toBe('=SUM(5:7)')
    expect(move('=SUM($3:$5)', cols('insert', 0))).toBe('=SUM($3:$5)')
  })

  it('moves the cell of linked-data dot syntax and keeps the field', () => {
    expect(move('=A2.Price', rows('insert', 0))).toBe('=A3.Price')
    expect(move('=Sheet1!A2.[52 week high]', rows('insert', 0))).toBe('=Sheet1!A3.[52 week high]')
    expect(move('=A2:A5.Price', rows('insert', 0))).toBe('=A3:A6.Price')
    expect(move("='Q1 Plan'!B2.Population", rows('insert', 0, 1, 's3'))).toBe("='Q1 Plan'!B3.Population")
  })
})

describe('reference mover: rows and columns deleted', () => {
  it('pulls references up and shrinks ranges', () => {
    expect(move('=B5', rows('remove', 1, 2))).toBe('=B3')
    expect(move('=SUM(A2:A6)', rows('remove', 3, 2))).toBe('=SUM(A2:A4)')
    expect(move('=SUM(A2:A6)', rows('remove', 0, 3))).toBe('=SUM(A1:A3)')
    expect(move('=SUM(C1:E1)', cols('remove', 3))).toBe('=SUM(C1:D1)')
  })

  it('turns deleted references into #REF!, keeping the sheet', () => {
    expect(move('=B2+1', rows('remove', 1))).toBe('=#REF!+1')
    expect(move('=Data!B2+1', rows('remove', 1, 1, 's2'))).toBe('=Data!#REF!+1')
    expect(move('=SUM(A2:A3)', rows('remove', 0, 5))).toBe('=SUM(#REF!)')
    expect(move('=SUM(B:B)', cols('remove', 1))).toBe('=SUM(#REF!)')
    expect(move('Sheet1!A1:B3', rows('remove', 0, 3))).toBe('Sheet1!#REF!')
    expect(hasRefError(move('Sheet1!A1:B3', rows('remove', 0, 3)))).toBe(true)
    expect(move('=A2.Price', rows('remove', 1))).toBe('=#REF!.Price')
  })
})

describe('reference mover: moved rows, columns and cells', () => {
  it('follows rows moved elsewhere', () => {
    // Rows 2..3 (index 1..2) moved to sit before row 6 (index 5).
    const change: RefChange = { kind: 'move', axis: 'row', sheetId: 's1', at: 1, count: 2, to: 5 }
    expect(move('=A2', change)).toBe('=A4')
    expect(move('=A3', change)).toBe('=A5')
    expect(move('=A4', change)).toBe('=A2')
    expect(move('=A7', change)).toBe('=A7')
  })

  it('follows cells cut and pasted, and loses the ones pasted over', () => {
    const change: RefChange = {
      kind: 'move-range', sheetId: 's1',
      from: { startRow: 0, endRow: 2, startColumn: 0, endColumn: 1 },
      to: { startRow: 10, endRow: 12, startColumn: 3, endColumn: 4 },
    }
    expect(move('=SUM(A1:B3)', change)).toBe('=SUM(D11:E13)')
    expect(move('=B2', change)).toBe('=E12')
    expect(move('=D12', change)).toBe('=#REF!')
    // Partly inside the moved block: left as it was (Excel does the same).
    expect(move('=SUM(A1:A9)', change)).toBe('=SUM(A1:A9)')
  })

  it('uses a cell-shift map for inserted and deleted cells', () => {
    // Cells inserted at B2:B3 shifting down: everything in column B from row 2 moves down 2.
    const change: RefChange = {
      kind: 'cells', sheetId: 's1',
      map: (area) => (area.startColumn === 1 && area.endColumn === 1 && area.startRow >= 1 ? { ...area, startRow: area.startRow + 2, endRow: area.endRow + 2 } : area),
    }
    expect(move('=B2+C2', change)).toBe('=B4+C2')
    expect(move('=SUM(A:A)', change)).toBe('=SUM(A:A)')
  })

  it('moves areas and single cells for features that keep positions', () => {
    expect(moveCell({ row: 4, column: 2 }, 's1', rows('insert', 0, 3))).toEqual({ row: 7, column: 2 })
    expect(moveCell({ row: 4, column: 2 }, 's1', rows('remove', 4))).toBeNull()
    expect(moveCell({ row: 4, column: 2 }, 's2', rows('remove', 4))).toBeUndefined()
    expect(moveArea({ startRow: 0, endRow: 3, startColumn: 0, endColumn: 1 }, 's1', cols('insert', 1))).toEqual({ startRow: 0, endRow: 3, startColumn: 0, endColumn: 2 })
  })
})

describe('reference mover: sheets, tables and columns renamed', () => {
  it('renames the sheet part, quoting when needed', () => {
    const change: RefChange = { kind: 'rename-sheet', sheetId: 's1', oldName: 'Sheet1', newName: 'Sales 2025' }
    expect(move('=SUM(Sheet1!A1:A3)+A1', change)).toBe("=SUM('Sales 2025'!A1:A3)+A1")
    expect(move('Sheet1!A1:B3', { ...change, newName: 'Sales' })).toBe('Sales!A1:B3')
    expect(move('=Data!A1', change)).toBe('=Data!A1')
    expect(move("='Q1 Plan'!A1", { kind: 'rename-sheet', sheetId: 's3', oldName: 'Q1 Plan', newName: 'Plan' })).toBe('=Plan!A1')
    expect(move("='Bob''s'!A1", { kind: 'rename-sheet', sheetId: 's4', oldName: "Bob's", newName: 'Bob' })).toBe('=Bob!A1')
    expect(move('=Sheet1!A2.Price', change)).toBe("='Sales 2025'!A2.Price")
  })

  it('turns references to a deleted sheet into #REF!', () => {
    const change: RefChange = { kind: 'remove-sheet', sheetId: 's2', name: 'Data' }
    expect(move('=SUM(Data!A1:B2)+A1', change)).toBe('=SUM(#REF!)+A1')
    expect(move('Data!A1:B3', change)).toBe('#REF!')
  })

  it('renames tables and columns in structured references', () => {
    expect(move('=SUM(Orders[Qty])', { kind: 'rename-table', oldName: 'Orders', newName: 'Sales' })).toBe('=SUM(Sales[Qty])')
    expect(move('Orders', { kind: 'rename-table', oldName: 'orders', newName: 'Sales' })).toBe('Sales')
    expect(move('Orders[Qty]', { kind: 'rename-column', table: 'Orders', oldName: 'Qty', newName: 'Units' })).toBe('Orders[Units]')
    expect(move('Orders[Qty]', { kind: 'rename-column', table: 'Other', oldName: 'Qty', newName: 'Units' })).toBe('Orders[Qty]')
    // A1 changes never touch structured references.
    expect(move('=SUM(Orders[Q1])', rows('insert', 0))).toBe('=SUM(Orders[Q1])')
  })

  it('renames by a name map (branch merges)', () => {
    expect(renameSheetsInFormula("=Sheet1!A1+'Q1 Plan'!B2", (name) => (name === 'Q1 Plan' ? 'Plan' : null))).toBe('=Sheet1!A1+Plan!B2')
  })
})

describe('reference mover: misc', () => {
  it('applies several changes in turn and leaves unchanged text identical', () => {
    const text = '=Sheet1!B2'
    expect(moveFormulaAll(text, [rows('insert', 0), { kind: 'rename-sheet', sheetId: 's1', oldName: 'Sheet1', newName: 'Main' }], ctx)).toBe('=Main!B3')
    expect(move(text, rows('insert', 5))).toBe(text)
  })

  it('never moves unqualified references without a home sheet', () => {
    expect(move('=A1', rows('insert', 0), { ...ctx, homeSheetId: null })).toBe('=A1')
  })

  it('quotes sheet names that need it', () => {
    expect(quoteSheet('Sheet1')).toBe('Sheet1')
    expect(quoteSheet('AB12')).toBe("'AB12'")
    expect(quoteSheet('My sheet')).toBe("'My sheet'")
    expect(quoteSheet("Bob's")).toBe("'Bob''s'")
  })
})
