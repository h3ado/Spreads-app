import type { IWorkbookData } from '@univerjs/presets'
import { describe, expect, it } from 'vitest'
import { columnIndex, columnName, parseRange, rangeName } from '../src/io/a1'
import { csvToWorkbook, formatCsv, parseCsv, sheetToCsv } from '../src/io/csv'
import { decodeFile, encodeFile, formatOf } from '../src/io/index'
import { addFormulaPrefixes, stripFormulaPrefixes } from '../src/io/xlsx'

function sampleWorkbook(): IWorkbookData {
  return {
    id: 'wb',
    name: 'Sample',
    appVersion: '1',
    locale: 'enUS',
    sheetOrder: ['s1', 's2'],
    styles: {
      head: { bl: 1, it: 1, fs: 14, ff: 'Arial', cl: { rgb: '#C00000' }, bg: { rgb: '#FFE699' }, ht: 2, vt: 2, tb: 3 },
      money: { n: { pattern: '#,##0.00' }, bd: { b: { s: 8, cl: { rgb: '#000000' } }, t: { s: 1, cl: { rgb: '#FF0000' } } } },
    },
    sheets: {
      s1: {
        id: 's1',
        name: 'Model',
        cellData: {
          0: { 0: { v: 'Revenue', t: 1, s: 'head' }, 1: { v: 1234.5, t: 2, s: 'money' }, 2: { v: 1, t: 3 } },
          1: { 0: { v: 'Growth', t: 1 }, 1: { v: 0.1, t: 2 } },
          2: { 1: { f: '=B1*(1+B2)', v: 1357.95, t: 2 }, 2: { f: '=XLOOKUP("Growth",A1:A2,B1:B2)', v: 0.1, t: 2 } },
          3: { 1: { f: '=SUM(Other!A1:A3)', v: 6, t: 2 } },
        },
        mergeData: [{ startRow: 5, endRow: 6, startColumn: 0, endColumn: 2 }],
        columnData: { 0: { w: 140 }, 3: { hd: 1 } },
        rowData: { 0: { h: 40 }, 8: { hd: 1 } },
        freeze: { xSplit: 1, ySplit: 1, startRow: 1, startColumn: 1 },
        tabColor: '#00B050',
        showGridlines: 0,
      },
      s2: {
        id: 's2',
        name: 'Other',
        hidden: 1,
        cellData: { 0: { 0: { v: 1, t: 2 } }, 1: { 0: { v: 2, t: 2 } }, 2: { 0: { v: 3, t: 2 } } },
      },
    },
  } as unknown as IWorkbookData
}

describe('A1 addresses', () => {
  it('converts column names both ways', () => {
    expect(columnName(0)).toBe('A')
    expect(columnName(25)).toBe('Z')
    expect(columnName(26)).toBe('AA')
    expect(columnName(16383)).toBe('XFD')
    for (const i of [0, 25, 26, 51, 52, 701, 702, 16383]) expect(columnIndex(columnName(i))).toBe(i)
  })

  it('parses and prints ranges', () => {
    expect(parseRange('B2:D10')).toEqual({ startRow: 1, endRow: 9, startColumn: 1, endColumn: 3 })
    expect(parseRange('$C$3')).toEqual({ startRow: 2, endRow: 2, startColumn: 2, endColumn: 2 })
    expect(parseRange('nope')).toBeNull()
    expect(rangeName({ startRow: 1, endRow: 9, startColumn: 1, endColumn: 3 })).toBe('B2:D10')
    expect(rangeName({ startRow: 0, endRow: 0, startColumn: 0, endColumn: 0 })).toBe('A1')
  })
})

describe('CSV', () => {
  it('handles quotes, embedded delimiters and newlines', () => {
    const rows = [['name', 'note'], ['Acme, Inc.', 'said "hi"'], ['multi', 'line 1\nline 2'], ['', 'last']]
    expect(parseCsv(formatCsv(rows))).toEqual(rows)
  })

  it('accepts Windows and Unix line endings and a byte-order mark', () => {
    expect(parseCsv('﻿a,b\r\n1,2\n3,4')).toEqual([['a', 'b'], ['1', '2'], ['3', '4']])
  })

  it('types values on import and keeps leading zeros as text', () => {
    const wb = csvToWorkbook(new TextEncoder().encode('id,amount,ok\n007,12.5,TRUE\n8,-3e2,no'), 'data.csv')
    const cells = wb.sheets!['sheet-1']!.cellData!
    expect(cells[1][0]).toEqual({ v: '007', t: 1 })
    expect(cells[1][1]).toEqual({ v: 12.5, t: 2 })
    expect(cells[1][2]).toEqual({ v: 1, t: 3 })
    expect(cells[2][1]).toEqual({ v: -300, t: 2 })
    expect(cells[2][2]).toEqual({ v: 'no', t: 1 })
  })

  it('detects tab and semicolon delimiters', () => {
    expect(csvToWorkbook(new TextEncoder().encode('a\tb\n1\t2'), 'x.tsv').sheets!['sheet-1']!.cellData![1][1]).toEqual({ v: 2, t: 2 })
    expect(csvToWorkbook(new TextEncoder().encode('a;b\n1;2'), 'x.csv').sheets!['sheet-1']!.cellData![1][1]).toEqual({ v: 2, t: 2 })
  })

  it('exports sheet values', () => {
    const text = new TextDecoder().decode(sheetToCsv(sampleWorkbook().sheets.s1))
    expect(text.split('\r\n').slice(0, 3)).toEqual(['Revenue,1234.5,TRUE', 'Growth,0.1', ',1357.95,0.1'])
  })
})

describe('formula prefixes', () => {
  it('adds storage prefixes to newer functions only', () => {
    expect(addFormulaPrefixes('SUM(A1:A3)')).toBe('SUM(A1:A3)')
    expect(addFormulaPrefixes('XLOOKUP(1,A:A,B:B)+IFS(A1>0,1)')).toBe('_xlfn.XLOOKUP(1,A:A,B:B)+_xlfn.IFS(A1>0,1)')
    expect(addFormulaPrefixes('SORT(FILTER(A1:A9,A1:A9>2))')).toBe('_xlfn._xlws.SORT(_xlfn._xlws.FILTER(A1:A9,A1:A9>2))')
    expect(addFormulaPrefixes('STDEV.S(A1:A9)/NORM.S.INV(0.9)')).toBe('_xlfn.STDEV.S(A1:A9)/_xlfn.NORM.S.INV(0.9)')
  })

  it('leaves quoted text alone', () => {
    expect(addFormulaPrefixes('IF(A1="XLOOKUP(",1,CONCAT("IFS(",B1))')).toBe('IF(A1="XLOOKUP(",1,_xlfn.CONCAT("IFS(",B1))')
  })

  it('round-trips', () => {
    const formula = 'LET(x,UNIQUE(A1:A9),TEXTJOIN(",",TRUE,SORT(x)))'
    expect(stripFormulaPrefixes(addFormulaPrefixes(formula))).toBe(formula)
  })
})

describe('file formats', () => {
  it('recognises file types by extension', () => {
    expect(formatOf('Budget.XLSX')).toBe('xlsx')
    expect(formatOf('macro.xlsm')).toBe('xlsx')
    expect(formatOf('data.csv')).toBe('csv')
    expect(formatOf('model.sheet')).toBe('sheet')
    expect(formatOf('notes.pdf')).toBeNull()
  })

  it('round-trips the native format exactly', async () => {
    const wb = sampleWorkbook()
    expect(await decodeFile('x.sheet', await encodeFile('sheet', wb))).toEqual(wb)
  })

  it('rejects files that are not ours', async () => {
    await expect(decodeFile('x.sheet', new TextEncoder().encode('{"hello":1}'))).rejects.toThrow(/not a valid/)
    await expect(decodeFile('x.pdf', new Uint8Array())).rejects.toThrow(/Unsupported/)
  })

  it('round-trips an Excel workbook', async () => {
    const back = await decodeFile('x.xlsx', await encodeFile('xlsx', sampleWorkbook()))
    expect(back.sheetOrder).toHaveLength(2)
    const [modelId, otherId] = back.sheetOrder!
    const model = back.sheets![modelId]!
    const other = back.sheets![otherId]!
    const style = (r: number, c: number) => back.styles![model.cellData![r][c].s as string]

    expect(model.name).toBe('Model')
    expect(other.name).toBe('Other')
    expect(other.hidden).toBe(1)
    expect(model.hidden).toBe(0)

    // values and types
    expect(model.cellData![0][0]).toMatchObject({ v: 'Revenue', t: 1 })
    expect(model.cellData![0][1]).toMatchObject({ v: 1234.5, t: 2 })
    expect(model.cellData![0][2]).toMatchObject({ v: 1, t: 3 })

    // formulas keep their text and Excel's cached result
    expect(model.cellData![2][1]).toMatchObject({ f: '=B1*(1+B2)', v: 1357.95, t: 2 })
    expect(model.cellData![2][2]).toMatchObject({ f: '=XLOOKUP("Growth",A1:A2,B1:B2)', v: 0.1 })
    expect(model.cellData![3][1]).toMatchObject({ f: '=SUM(Other!A1:A3)', v: 6 })

    // formatting
    expect(style(0, 0)).toMatchObject({ bl: 1, it: 1, fs: 14, ff: 'Arial', cl: { rgb: '#C00000' }, bg: { rgb: '#FFE699' }, ht: 2, vt: 2, tb: 3 })
    expect(style(0, 1)).toMatchObject({
      n: { pattern: '#,##0.00' },
      bd: { b: { s: 8, cl: { rgb: '#000000' } }, t: { s: 1, cl: { rgb: '#FF0000' } } },
    })

    // layout
    expect(model.mergeData).toEqual([{ startRow: 5, endRow: 6, startColumn: 0, endColumn: 2 }])
    expect(model.columnData![0]).toMatchObject({ w: 140 })
    expect(model.columnData![3]).toMatchObject({ hd: 1 })
    expect(model.rowData![0]).toMatchObject({ h: 40 })
    expect(model.rowData![8]).toMatchObject({ hd: 1 })
    expect(model.freeze).toEqual({ xSplit: 1, ySplit: 1, startRow: 1, startColumn: 1 })
    expect(model.tabColor).toBe('#00B050')
    expect(model.showGridlines).toBe(0)
  })

  it('writes shared formulas through the resolver', async () => {
    const wb = sampleWorkbook()
    wb.sheets.s1.cellData![4] = { 1: { si: 'abc', v: 5, t: 2 } }
    const bytes = await encodeFile('xlsx', wb, { resolveFormula: (_sheet, row, column) => (row === 4 && column === 1 ? '=B4-1' : null) })
    const back = await decodeFile('x.xlsx', bytes)
    expect(back.sheets![back.sheetOrder![0]]!.cellData![4][1]).toMatchObject({ f: '=B4-1', v: 5 })
  })
})
