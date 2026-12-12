import { describe, expect, it } from 'vitest'
import {
  dropSheetInRefText, hasRefError, renameSheetInRefText, shiftArea, shiftIndex, shiftPoint, shiftRefText, shiftSpan, type InsertRemove,
} from '../../src/util/ref-shift'

const sheets = [{ id: 's1', name: 'Model' }, { id: 's2', name: 'My Inputs' }]
const ctx = { homeSheetId: 's1', sheets }
const rows = (kind: 'insert' | 'remove', at: number, count = 1, sheetId = 's1'): InsertRemove => ({ kind, axis: 'row', sheetId, at, count })
const cols = (kind: 'insert' | 'remove', at: number, count = 1, sheetId = 's1'): InsertRemove => ({ kind, axis: 'column', sheetId, at, count })

describe('index and span shifting', () => {
  it('moves indexes and reports removed ones', () => {
    expect(shiftIndex(5, rows('insert', 2, 3))).toBe(8)
    expect(shiftIndex(5, rows('insert', 5))).toBe(6)
    expect(shiftIndex(5, rows('insert', 6))).toBe(5)
    expect(shiftIndex(5, rows('remove', 5))).toBeNull()
    expect(shiftIndex(5, rows('remove', 1, 2))).toBe(3)
    expect(shiftIndex(2, { kind: 'move', axis: 'row', sheetId: 's1', at: 2, count: 1, to: 5 })).toBe(4)
  })

  it('grows, shrinks and loses spans like Excel ranges', () => {
    expect(shiftSpan(3, 6, rows('insert', 3))).toEqual([4, 7])
    expect(shiftSpan(3, 6, rows('insert', 5, 2))).toEqual([3, 8])
    expect(shiftSpan(3, 6, rows('insert', 7))).toEqual([3, 6])
    expect(shiftSpan(3, 6, rows('remove', 4, 2))).toEqual([3, 4])
    expect(shiftSpan(3, 6, rows('remove', 0, 4))).toEqual([0, 2])
    expect(shiftSpan(3, 6, rows('remove', 2, 6))).toBeNull()
  })

  it('leaves other sheets alone', () => {
    const cell = { row: 4, column: 2 }
    expect(shiftPoint(cell, 's2', rows('insert', 0))).toBe(cell)
    expect(shiftPoint(cell, 's1', rows('remove', 4))).toBeNull()
    const range = { startRow: 1, endRow: 3, startColumn: 0, endColumn: 0 }
    expect(shiftArea(range, 's2', rows('remove', 0, 10))).toBe(range)
    expect(shiftArea(range, 's1', rows('remove', 0, 10))).toBeNull()
  })
})

describe('reference text', () => {
  it('keeps $ markers and moves cells and ranges', () => {
    expect(shiftRefText('$B$5', rows('insert', 0), ctx)).toBe('$B$6')
    expect(shiftRefText('B5:C9', rows('insert', 6, 2), ctx)).toBe('B5:C11')
    expect(shiftRefText('$B$5,$D$2:$D$4', cols('insert', 2), ctx)).toBe('$B$5,$E$2:$E$4')
    expect(shiftRefText('$B$5', rows('insert', 9), ctx)).toBe('$B$5')
  })

  it('turns removed references into #REF! and keeps numbers', () => {
    expect(shiftRefText('$B$5', rows('remove', 4), ctx)).toBe('#REF!')
    expect(shiftRefText('$B$4:$C$4,$D$9', rows('remove', 8), ctx)).toBe('$B$4:$C$4,#REF!')
    expect(shiftRefText('100', rows('remove', 0, 5), ctx)).toBe('100')
    expect(hasRefError('$B$4,#REF!')).toBe(true)
  })

  it('follows the sheet a reference names', () => {
    expect(shiftRefText("'My Inputs'!A1", rows('insert', 0, 1, 's2'), ctx)).toBe("'My Inputs'!A2")
    expect(shiftRefText("'My Inputs'!A1", rows('insert', 0), ctx)).toBe("'My Inputs'!A1")
    expect(shiftRefText('A1', rows('insert', 0, 1, 's2'), ctx)).toBe('A1')
    expect(shiftRefText('Model!A1', rows('remove', 0), ctx)).toBe('Model!#REF!')
  })

  it('renames and drops sheets', () => {
    expect(renameSheetInRefText("'My Inputs'!A1,B2", 'My Inputs', 'Data')).toBe('Data!A1,B2')
    expect(renameSheetInRefText('Model!$A$1', 'Model', 'Plan 2')).toBe("'Plan 2'!$A$1")
    expect(dropSheetInRefText("A1,'My Inputs'!B2", 'My Inputs')).toBe('A1,#REF!')
  })
})
