import { describe, expect, it } from 'vitest'
import { compareWorkbooks } from '../../src/compare/compare'
import { reportCsv, reportWorkbook } from '../../src/compare/report'
import type { Snapshot, SnapshotCell, SnapshotSheet } from '../../src/workbook/diff'
import { exportWorkbook, importBytes } from '../io/helpers'

function sheet(id: string, name: string, rows: Array<Array<string | number | null>>, extra: Partial<SnapshotSheet> = {}): SnapshotSheet {
  const cellData: Record<number, Record<number, SnapshotCell>> = {}
  rows.forEach((row, r) => row.forEach((value, c) => {
    if (value !== null) (cellData[r] ??= {})[c] = typeof value === 'string' && value.startsWith('=') ? { f: value, v: 0 } : { v: value }
  }))
  return { id, name, cellData, ...extra }
}

const rows = (n: number) => Array.from({ length: n }, (_, r) => [`item ${r}`, r * 10, r * 100])
const res = (name: string, value: unknown) => ({ name, data: JSON.stringify(value) })

describe('workbook compare', () => {
  it('lists every kind of difference with per-sheet counts', () => {
    const before: Snapshot = {
      sheetOrder: ['a', 'b', 'c'],
      sheets: {
        a: sheet('a', 'Data', rows(10), { mergeData: [{ startRow: 8, endRow: 8, startColumn: 0, endColumn: 1 }] }),
        b: sheet('b', 'Notes', [['x']]),
        c: sheet('c', 'Old', [['gone']]),
      },
      resources: [
        res('SHEET_DEFINED_NAME_PLUGIN', { n1: { id: 'n1', name: 'Rate', formulaOrRefString: 'Data!$B$2', localSheetId: 'AllDefaultWorkbook' } }),
        res('SHEET_DATA_VALIDATION_PLUGIN', { a: [{ uid: 'v', type: 'whole', operator: 'between', formula1: '1', formula2: '9', ranges: [{ startRow: 5, endRow: 9, startColumn: 1, endColumn: 1 }] }] }),
        res('SHEET_NOTE_PLUGIN', { a: { 2: { 0: { note: 'check this' } } } }),
      ],
    }
    const afterRows = rows(10)
    afterRows.splice(3, 0, ['inserted', 1, 2])
    afterRows[7][1] = 999
    const after: Snapshot = {
      sheetOrder: ['b', 'a', 'n'],
      sheets: {
        a: sheet('a', 'Data', afterRows, { mergeData: [{ startRow: 9, endRow: 9, startColumn: 0, endColumn: 1 }], rowData: { 1: { hd: 1 } } }),
        b: sheet('b', 'Notes', [['x']]),
        n: sheet('n', 'New', [['hello']]),
      },
      resources: [
        res('SHEET_DEFINED_NAME_PLUGIN', { n1: { id: 'n1', name: 'Rate', formulaOrRefString: 'Data!$B$3', localSheetId: 'AllDefaultWorkbook' } }),
        // Moved down one row with the inserted row: not a difference. The rule changed: a difference.
        res('SHEET_DATA_VALIDATION_PLUGIN', { a: [{ uid: 'v', type: 'whole', operator: 'between', formula1: '1', formula2: '50', ranges: [{ startRow: 6, endRow: 10, startColumn: 1, endColumn: 1 }] }] }),
        res('SHEET_NOTE_PLUGIN', { a: { 2: { 0: { note: 'check this' } } } }),
      ],
    }
    const result = compareWorkbooks(before, after)
    const data = result.sheets.find((s) => s.name === 'Data')!
    expect(data.insertedRows).toEqual([3])
    expect(data.counts).toMatchObject({ 'row-inserted': 1, value: 1, 'row-hidden': 1, validation: 1 })
    // The merge moved with its row; the note stayed on row 3 (above the insert).
    expect(data.counts.merge).toBeUndefined()
    expect(data.counts.comment).toBeUndefined()
    const value = result.differences.find((d) => d.kind === 'value')!
    expect(value).toMatchObject({ address: 'B8', beforeAddress: 'B7', before: '60', after: '999' })
    expect(result.differences.find((d) => d.kind === 'validation')).toMatchObject({ address: 'B7:B11', before: 'whole between 1 9', after: 'whole between 1 50' })
    expect(result.counts['sheet-added']).toBe(1)
    expect(result.counts['sheet-removed']).toBe(1)
    expect(result.counts['sheet-moved']).toBe(1)
    expect(result.differences.find((d) => d.kind === 'name')).toMatchObject({ address: 'Rate', before: 'Data!$B$2', after: 'Data!$B$3' })
  })

  it('finds a note moved off its cell, a new merge and conditional formats', () => {
    const before: Snapshot = { sheetOrder: ['s'], sheets: { s: sheet('s', 'S', rows(5)) }, resources: [res('SHEET_NOTE_PLUGIN', { s: { 1: { 1: { note: 'a' } } } })] }
    const after: Snapshot = {
      sheetOrder: ['s'],
      sheets: { s: sheet('s', 'S', rows(5), { mergeData: [{ startRow: 0, endRow: 0, startColumn: 0, endColumn: 2 }] }) },
      resources: [
        res('SHEET_NOTE_PLUGIN', { s: { 1: { 2: { note: 'a' } } } }),
        res('SHEET_CONDITIONAL_FORMATTING_PLUGIN', { s: [{ cfId: '1', ranges: [{ startRow: 0, endRow: 4, startColumn: 1, endColumn: 1 }], stopIfTrue: false, rule: { type: 'highlightCell', subType: 'number', operator: 'greaterThan', value: 20, style: { bl: 1 } } }] }),
      ],
    }
    const result = compareWorkbooks(before, after)
    expect(result.counts).toMatchObject({ comment: 2, merge: 1, 'conditional-format': 1 })
    expect(result.differences.find((d) => d.kind === 'merge')).toMatchObject({ address: 'A1:C1' })
  })

  it('reports nothing for identical workbooks', () => {
    const book: Snapshot = { sheetOrder: ['s'], sheets: { s: sheet('s', 'S', rows(20)) } }
    expect(compareWorkbooks(book, JSON.parse(JSON.stringify(book))).identical).toBe(true)
  })

  it('exports the report as CSV and as an .xlsx workbook', async () => {
    const before: Snapshot = { sheetOrder: ['s'], sheets: { s: sheet('s', 'S', [['a, b', 1]]) } }
    const after: Snapshot = { sheetOrder: ['s'], sheets: { s: sheet('s', 'S', [['a, b', 2], ['say "hi"']]) } }
    const result = compareWorkbooks(before, after)
    const csv = reportCsv(result)
    expect(csv.split('\r\n')[0]).toBe('Sheet,Cell,Was at,Kind,Before,After,Detail')
    expect(csv).toContain('S,B1,,Value,1,2,')
    expect(csv).toContain('"say ""hi"""')
    const bytes = await exportWorkbook(reportWorkbook(result, { before: 'old.xlsx', after: 'new.xlsx' }))
    const back = await importBytes('report.xlsx', bytes)
    const differences = Object.values(back.workbook.sheets!).find((s) => s?.name === 'Differences')!
    expect(differences.cellData?.[0]?.[0]?.v).toBe('Sheet')
    expect([1, 2].map((r) => differences.cellData?.[r]?.[1]?.v)).toContain('B1')
    expect(Object.values(back.workbook.sheets!).map((s) => s?.name)).toEqual(['Summary', 'Differences'])
  })
})
