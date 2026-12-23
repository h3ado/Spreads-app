import type { IWorkbookData } from '@univerjs/presets'
import { execFileSync, spawnSync } from 'node:child_process'
import { mkdtempSync, rmSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import ExcelJS from 'exceljs'
import JSZip from 'jszip'
import { describe, expect, it } from 'vitest'
import { readSpills } from '../src/functions/spills'
import { columnIndex, columnName, parseRange, rangeName } from '../src/io/a1'
import { csvToWorkbook, formatCsv, parseCsv, sheetToCsv } from '../src/io/csv'
import { decodeFile, encodeFile, formatOf } from '../src/io/index'
import { addFormulaPrefixes, needsArrayEvaluation, stripFormulaPrefixes } from '../src/io/xlsx'
import { createHeadlessEngine } from './parity/engine'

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

describe('CSV values', () => {
  const cellsOf = (text: string) => csvToWorkbook(new TextEncoder().encode(text), 'x.csv').sheets!['sheet-1']!.cellData!
  const values = (text: string) => Object.values(cellsOf(text)).map((row) => [row[0].v, row[0].t, (row[0].s as { n?: { pattern: string } } | undefined)?.n?.pattern])

  it('reads numbers written with separators, currency, brackets and percent as numbers', () => {
    expect(values('"1,976.55"\n"2,500"\n"$1,234.50"\n-$5\n(9.99)\n12.5%\n"-1,000"')).toEqual([
      [1976.55, 2, '#,##0.00'], [2500, 2, '#,##0'], [1234.5, 2, '$#,##0.00;-$#,##0.00'], [-5, 2, '$#,##0;-$#,##0'], [-9.99, 2, '0.00_);(0.00)'], [0.125, 2, '0.0%'], [-1000, 2, '#,##0'],
    ])
  })
  it('reads ISO dates as dates and leaves other text alone', () => {
    expect(values('2026-01-31\n2026-01-31 14:30')).toEqual([[46053, 2, 'yyyy-mm-dd'], [46053 + 14.5 / 24, 2, 'yyyy-mm-dd hh:mm']])
    for (const text of ['01/02/2026', '2026-02-30', '"12,34"', '"1,23,456"', '(5', '5)', '1-2', '+44 20 7946 0000', '3 for $5', '007%', '12345678901234567890']) expect(values(text)[0]).toEqual([text.replace(/"/g, ''), 1, undefined])
  })
  it('writes dates as shown, spilled values and text with line breaks', () => {
    const text = (sheet: object, context = {}) => new TextDecoder().decode(sheetToCsv(sheet, context))
    const cellData = { 0: { 0: { v: 46024, t: 2, s: 'd' }, 1: { f: '=SEQUENCE(2)', v: 1 }, 2: { p: { body: { dataStream: 'one\rtwo\r\n' } } }, 3: { v: 0.05, s: { n: { pattern: '0%' } } } }, 1: { 0: { v: 0.5, t: 2, s: { n: { pattern: 'h:mm AM/PM' } } } } }
    expect(text({ cellData }, { styles: { d: { n: { pattern: 'm/d/yyyy' } } }, spilled: { 0: { 1: { v: 1 } }, 1: { 1: { v: 2 } }, 2: { 1: { v: 3 } } } })).toBe('1/2/2026,1,"one\ntwo",0.05\r\n12:00 PM,2\r\n,3')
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

describe('LET and LAMBDA parameter names', () => {
  it('prefixes parameter names wherever they are in scope', () => {
    expect(addFormulaPrefixes('LET(x,2,x*3)')).toBe('_xlfn.LET(_xlpm.x,2,_xlpm.x*3)')
    expect(addFormulaPrefixes('LET(rate,0.1,years,2,100*(1+rate)^years)')).toBe('_xlfn.LET(_xlpm.rate,0.1,_xlpm.years,2,100*(1+_xlpm.rate)^_xlpm.years)')
    expect(addFormulaPrefixes('LAMBDA(a,b,a*b)(3,4)')).toBe('_xlfn.LAMBDA(_xlpm.a,_xlpm.b,_xlpm.a*_xlpm.b)(3,4)')
    expect(addFormulaPrefixes('MAP(A1:A3,LAMBDA(v,v*2))')).toBe('_xlfn.MAP(A1:A3,_xlfn.LAMBDA(_xlpm.v,_xlpm.v*2))')
  })

  it('handles nesting: inner scopes, outer names used inside, and a named LAMBDA being called', () => {
    expect(addFormulaPrefixes('LAMBDA(a,LAMBDA(b,a+b))(1)(2)')).toBe('_xlfn.LAMBDA(_xlpm.a,_xlfn.LAMBDA(_xlpm.b,_xlpm.a+_xlpm.b))(1)(2)')
    expect(addFormulaPrefixes('LET(k,3,BYROW(A1:B2,LAMBDA(r,SUM(r)*k)))')).toBe('_xlfn.LET(_xlpm.k,3,_xlfn.BYROW(A1:B2,_xlfn.LAMBDA(_xlpm.r,SUM(_xlpm.r)*_xlpm.k)))')
    expect(addFormulaPrefixes('LET(f,LAMBDA(a,a*2),f(5))')).toBe('_xlfn.LET(_xlpm.f,_xlfn.LAMBDA(_xlpm.a,_xlpm.a*2),_xlpm.f(5))')
    expect(addFormulaPrefixes('LET(x,1,LET(y,x+1,x*y))')).toBe('_xlfn.LET(_xlpm.x,1,_xlfn.LET(_xlpm.y,_xlpm.x+1,_xlpm.x*_xlpm.y))')
  })

  it('leaves the same word alone outside the scope, in quotes, and as a sheet name', () => {
    expect(addFormulaPrefixes('LET(x,1,x+1)+x')).toBe('_xlfn.LET(_xlpm.x,1,_xlpm.x+1)+x')
    expect(addFormulaPrefixes('LET(x,"x",x&"x, x")')).toBe('_xlfn.LET(_xlpm.x,"x",_xlpm.x&"x, x")')
    expect(addFormulaPrefixes('LET(tax,0.2,tax!A1*tax)')).toBe('_xlfn.LET(_xlpm.tax,0.2,tax!A1*_xlpm.tax)')
    expect(addFormulaPrefixes("LET(x,'x y'!A1,x)")).toBe("_xlfn.LET(_xlpm.x,'x y'!A1,_xlpm.x)")
    expect(addFormulaPrefixes('SUM(x,y)')).toBe('SUM(x,y)')
  })

  it('is not confused by array constants, numbers in scientific notation or values that are not names', () => {
    expect(addFormulaPrefixes('LET(a,{1,2;3,4},SUM(a))')).toBe('_xlfn.LET(_xlpm.a,{1,2;3,4},SUM(_xlpm.a))')
    expect(addFormulaPrefixes('LET(e,1E5,e+2E3)')).toBe('_xlfn.LET(_xlpm.e,1E5,_xlpm.e+2E3)')
    expect(addFormulaPrefixes('LET(x,A1+1,x)')).toBe('_xlfn.LET(_xlpm.x,A1+1,_xlpm.x)')
    // The last argument of LAMBDA is its body, never a parameter.
    expect(addFormulaPrefixes('LAMBDA(x,y)')).toBe('_xlfn.LAMBDA(_xlpm.x,y)')
  })

  it('is case-insensitive like Excel names, and round-trips', () => {
    expect(addFormulaPrefixes('LET(Rate,0.1,rate*2)')).toBe('_xlfn.LET(_xlpm.Rate,0.1,_xlpm.rate*2)')
    for (const formula of ['LET(x,2,x*3)', 'LAMBDA(a,LAMBDA(b,a+b))(1)(2)', 'LET(f,LAMBDA(a,a*2),f(5))', 'REDUCE(0,A1:A3,LAMBDA(acc,v,acc+v))']) {
      expect(stripFormulaPrefixes(addFormulaPrefixes(formula))).toBe(formula)
    }
    // Already-stored text is left as it is.
    expect(addFormulaPrefixes('_xlfn.LET(_xlpm.x,2,_xlpm.x*3)')).toBe('_xlfn.LET(_xlpm.x,2,_xlpm.x*3)')
  })

  it('stores the spill operator and implicit intersection as the helper functions Excel uses', () => {
    expect(addFormulaPrefixes('SUM(D1#)')).toBe('SUM(_xlfn.ANCHORARRAY(D1))')
    expect(addFormulaPrefixes('SUM(Data!$D$1#)+"D1#"')).toBe('SUM(_xlfn.ANCHORARRAY(Data!$D$1))+"D1#"')
    expect(stripFormulaPrefixes('SUM(_xlfn.ANCHORARRAY(D1))')).toBe('SUM(D1#)')
    expect(stripFormulaPrefixes('_xlfn.SINGLE(A1:A5)+_xlfn.SINGLE(_xlfn.ANCHORARRAY(D1))')).toBe('@A1:A5+@D1#')
    expect(addFormulaPrefixes('IF(A1=#N/A,#REF!,1)')).toBe('IF(A1=#N/A,#REF!,1)')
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

describe('dynamic-array formulas in xlsx', () => {
  /** A1:A5 = 10..50, D1 filters the values above 25 and spills over D1:D3, F1 is an ordinary formula. */
  function spillWorkbook(): IWorkbookData {
    return {
      id: 'wb',
      name: 'Spill',
      appVersion: '1',
      locale: 'enUS',
      sheetOrder: ['s1'],
      styles: {},
      sheets: {
        s1: {
          id: 's1',
          name: 'Data',
          cellData: {
            0: { 0: { v: 10, t: 2 }, 3: { f: '=FILTER(A1:A5,A1:A5>25)', v: 30, t: 2 }, 5: { f: '=SUM(A1:A5)', v: 150, t: 2 }, 7: { f: '=LET(x,2,x*3)', v: 6, t: 2 } },
            1: { 0: { v: 20, t: 2 } },
            2: { 0: { v: 30, t: 2 } },
            3: { 0: { v: 40, t: 2 } },
            4: { 0: { v: 50, t: 2 }, 5: { f: '=UNIQUE(A5)', v: 50, t: 2 } },
          },
        },
      },
    } as unknown as IWorkbookData
  }
  const spills = {
    s1: {
      ranges: { 0: { 3: { startRow: 0, endRow: 2, startColumn: 3, endColumn: 3 } } },
      cells: { 0: { 3: { v: 30, t: 2 } }, 1: { 3: { v: 40, t: 2 } }, 2: { 3: { v: 50, t: 2 } } },
    },
  }
  const unzip = async (bytes: Uint8Array) => {
    const zip = await JSZip.loadAsync(bytes)
    return (path: string) => zip.file(path)!.async('string')
  }

  it('writes the cell metadata Excel needs to spill the formula', async () => {
    const read = await unzip(await encodeFile('xlsx', spillWorkbook(), { spills }))
    const sheet = await read('xl/worksheets/sheet1.xml')
    // The formula cell: flagged dynamic, formula stored once over its spill range, cached first value.
    expect(sheet).toMatch(/<c r="D1" cm="1"[^>]*><f t="array" ref="D1:D3">_xlfn\._xlws\.FILTER\(A1:A5,A1:A5&gt;25\)<\/f><v>30<\/v><\/c>/)
    // The cells it spills into: plain cached values, no formula.
    expect(sheet).toMatch(/<c r="D2"[^>]*><v>40<\/v><\/c>/)
    expect(sheet).toMatch(/<c r="D3"[^>]*><v>50<\/v><\/c>/)
    // An ordinary formula stays ordinary.
    expect(sheet).toMatch(/<c r="F1"[^>]*><f>SUM\(A1:A5\)<\/f>/)
    expect(sheet).not.toMatch(/<c r="F1"[^>]* cm=/)
    expect(sheet).toMatch(/<c r="H1"[^>]*><f>_xlfn\.LET\(_xlpm\.x,2,_xlpm\.x\*3\)<\/f>/)
    // A spilling function that currently fills one cell is still dynamic, so it can grow in Excel.
    expect(sheet).toMatch(/<c r="F5" cm="1"[^>]*><f t="array" ref="F5">_xlfn\.UNIQUE\(A5\)<\/f>/)

    const metadata = await read('xl/metadata.xml')
    expect(metadata).toContain('<metadataType name="XLDAPR"')
    expect(metadata).toContain('<xda:dynamicArrayProperties fDynamic="1" fCollapsed="0"/>')
    expect(metadata).toContain('<cellMetadata count="1"><bk><rc t="1" v="0"/></bk></cellMetadata>')
    expect(await read('[Content_Types].xml')).toContain('<Override PartName="/xl/metadata.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheetMetadata+xml"/>')
    const rels = await read('xl/_rels/workbook.xml.rels')
    expect(rels).toMatch(/<Relationship Id="rId\d+" Type="http:\/\/schemas\.openxmlformats\.org\/officeDocument\/2006\/relationships\/sheetMetadata" Target="metadata\.xml"\/>/)
    // Relationship ids must stay unique.
    const ids = [...rels.matchAll(/Id="(rId\d+)"/g)].map((match) => match[1])
    expect(new Set(ids).size).toBe(ids.length)
  })

  it('adds no metadata when nothing spills', async () => {
    const zip = await JSZip.loadAsync(await encodeFile('xlsx', sampleWorkbook()))
    expect(zip.file('xl/metadata.xml')).toBeNull()
  })

  it('reads the formula back without the spilled values, which would block the spill', async () => {
    const back = await decodeFile('x.xlsx', await encodeFile('xlsx', spillWorkbook(), { spills }))
    const cells = back.sheets![back.sheetOrder![0]]!.cellData!
    // No cached value on a formula that spills over several cells: the engine recalculates
    // formulas that arrive without one, which is what fills the spill range on load.
    expect(cells[0][3]).toEqual({ f: '=FILTER(A1:A5,A1:A5>25)' })
    expect(cells[1]?.[3]).toBeUndefined()
    expect(cells[2]?.[3]).toBeUndefined()
    expect(cells[0][5]).toMatchObject({ f: '=SUM(A1:A5)', v: 150 })
    expect(cells[0][7]).toMatchObject({ f: '=LET(x,2,x*3)', v: 6 })
    expect(cells[4][5]).toMatchObject({ f: '=UNIQUE(A5)', v: 50 })
    expect(cells[1][0]).toMatchObject({ v: 20 })
  })

  it('reads a legacy (Ctrl+Shift+Enter) array formula the same way, keeping styles in its range', async () => {
    const source = new ExcelJS.Workbook()
    const ws = source.addWorksheet('Legacy')
    ws.getCell('A1').value = 1
    ws.getCell('A2').value = 2
    ws.getCell('B1').value = { formula: 'A1:A2*2', result: 2, shareType: 'array', ref: 'B1:B2' } as unknown as ExcelJS.CellValue
    ws.getCell('B2').value = 4
    ws.getCell('B2').font = { bold: true }
    // A single-cell array formula covers nothing but itself.
    ws.getCell('C1').value = { formula: 'SUM(A1:A2*2)', result: 6, shareType: 'array', ref: 'C1' } as unknown as ExcelJS.CellValue
    const back = await decodeFile('legacy.xlsx', new Uint8Array((await source.xlsx.writeBuffer()) as ArrayBuffer))
    const cells = back.sheets![back.sheetOrder![0]]!.cellData!
    expect(cells[0][1]).toEqual({ f: '=A1:A2*2' })
    expect(cells[1][1].v).toBeUndefined()
    expect(back.styles![cells[1][1].s as string]).toMatchObject({ bl: 1 })
    expect(cells[0][2]).toMatchObject({ f: '=SUM(A1:A2*2)', v: 6 })
  })

  it('round-trips through the real engine: spill ranges out, formulas that spill again in', async () => {
    const first = createHeadlessEngine()
    let bytes: Uint8Array
    try {
      await first.set({
        A1: 10, A2: 20, A3: 30, A4: 40, A5: 50,
        D1: '=FILTER(A1:A5,A1:A5>25)',
        F1: '=SEQUENCE(2,2)',
        I1: '=LET(k,2,MAP(A1:A3,LAMBDA(v,v*k)))',
        K1: '=SUM(A1:A5)',
      })
      const collected = readSpills(first.univerAPI)
      expect(collected.s1.ranges[0][3]).toMatchObject({ startRow: 0, endRow: 2, startColumn: 3, endColumn: 3 })
      bytes = await encodeFile('xlsx', first.snapshot(), { spills: collected })
    } finally {
      first.dispose()
    }

    const sheet = await (await unzip(bytes))('xl/worksheets/sheet1.xml')
    expect(sheet).toMatch(/<c r="D1" cm="1"[^>]*><f t="array" ref="D1:D3">/)
    expect(sheet).toMatch(/<c r="F1" cm="1"[^>]*><f t="array" ref="F1:G2">_xlfn\.SEQUENCE\(2,2\)<\/f><v>1<\/v>/)
    expect(sheet).toMatch(/<c r="G2"[^>]*><v>4<\/v>/)
    expect(sheet).toMatch(/<c r="I1" cm="1"[^>]*><f t="array" ref="I1:I3">_xlfn\.LET\(_xlpm\.k,2,_xlfn\.MAP\(A1:A3,_xlfn\.LAMBDA\(_xlpm\.v,_xlpm\.v\*_xlpm\.k\)\)\)<\/f>/)
    expect(sheet).not.toMatch(/<c r="K1"[^>]* cm=/)

    const imported = await decodeFile('x.xlsx', bytes)
    const second = createHeadlessEngine({ workbook: { ...imported, id: 'again' } })
    try {
      // An edit to an unrelated cell: the spills must come from the load itself, not from this.
      await second.set({ P1: 1 })
      expect(second.getRange('D1:D4')).toEqual([[30], [40], [50], [null]])
      expect(second.getRange('F1:G2')).toEqual([[1, 2], [3, 4]])
      expect(second.getRange('I1:I3')).toEqual([[20], [40], [60]])
      expect(second.get('K1')).toBe(150)
    } finally {
      second.dispose()
    }
  })

  const python = spawnSync('python3', ['-I', '-c', 'import openpyxl'], { stdio: 'ignore' })
  it.skipIf(python.status !== 0)('produces a file an independent reader (openpyxl) accepts', async () => {
    const dir = mkdtempSync(join(tmpdir(), 'spreadsheet-xlsx-'))
    try {
      const path = join(dir, 'spill.xlsx')
      writeFileSync(path, await encodeFile('xlsx', spillWorkbook(), { spills }))
      const script = [
        'import json, sys, openpyxl',
        'formulas = openpyxl.load_workbook(sys.argv[1])["Data"]',
        'values = openpyxl.load_workbook(sys.argv[1], data_only=True)["Data"]',
        'd1 = formulas["D1"].value',
        'print(json.dumps({',
        '  "type": type(d1).__name__, "ref": d1.ref, "text": d1.text,',
        '  "f1": formulas["F1"].value, "h1": formulas["H1"].value,',
        '  "cached": [values["D1"].value, values["D2"].value, values["D3"].value, values["F1"].value],',
        '  "a": [values.cell(row=r, column=1).value for r in range(1, 6)],',
        '}))',
      ].join('\n')
      const result = JSON.parse(execFileSync('python3', ['-I', '-c', script, path], { encoding: 'utf8' }))
      expect(result).toEqual({
        type: 'ArrayFormula',
        ref: 'D1:D3',
        text: '=_xlfn._xlws.FILTER(A1:A5,A1:A5>25)',
        f1: '=SUM(A1:A5)',
        h1: '=_xlfn.LET(_xlpm.x,2,_xlpm.x*3)',
        cached: [30, 40, 50, 150],
        a: [10, 20, 30, 40, 50],
      })
    } finally {
      rmSync(dir, { recursive: true, force: true })
    }
  })
})

describe('formulas that need array evaluation in Excel', () => {
  // Found by opening an export in real Excel: =SUM(A1:A5*B1:B5) showed 90 instead of 550,
  // because a formula without the dynamic-array mark is evaluated one cell at a time.
  const safe = [
    '1+2',
    'A1*B1',
    'SUM(A1:A5)',
    'SUM(A1:A5)/COUNT(B1:B5)',
    'SUM($A$1:$A$5,Sheet2!B:B,\'My Sheet\'!3:4)',
    'AVERAGE(A:A)-MIN(1:1)',
    'IF(A1>0,B1,"none")',
    'IF(SUM(A1:A5)>10,MAX(B1:B5),0)',
    'VLOOKUP(A1,D1:F20,3,FALSE)',
    'INDEX(A1:C9,MATCH(E1,A1:A9,0),2)',
    'SUMIFS(C:C,A:A,"x",B:B,">"&E1)',
    'COUNTIFS(A1:A9,">5",B1:B9,E1)',
    'XLOOKUP(E1,A1:A9,B1:B9,"missing")',
    'SUMPRODUCT(A1:A5*B1:B5)',
    'SUMPRODUCT((A1:A5>2)*(B1:B5="x"),C1:C5)',
    'NPV(0.1,B2:B6)+B1',
    'IRR(A1:A6)',
    'XNPV(E1,B1:B6,A1:A6)',
    'TEXTJOIN(",",TRUE,A1:A5)',
    'SUM(OFFSET(A1,0,0,5,1))',
    'OFFSET(A1,2,1)*2',
    'ROUND(SUM(A1:A5)*1.2,2)',
    'A1&" - "&TEXT(B1,"0.0%")',
    'IFERROR(A1/B1,#N/A)',
    'LOG10(A1)+ABS(-B1)',
    'SUM(A1:A1)*2',
    '@A1:A5*2',
    'LET(x,A1,x*2)',
    'LET(t,SUM(B2:B6),t*2)',
    'LET(r,A1:A5,n,COUNT(r),SUM(r)/n)',
    // References into other workbooks: a single cell is a single value (found by opening an export in Excel).
    '[1]Rates!$A$1',
    "'[Book.xlsx]Sheet'!A1*2",
    "SUM('[Book.xlsx]Sheet'!A1:B2)",
    "'C:\\path\\[Book.xlsx]Sheet'!A1",
  ]
  const array = [
    'SUM(A1:A5*B1:B5)',
    'SUM(IF(A1:A5>3,B1:B5))',
    'SUM(-A1:A5)',
    'A1:A5*2',
    'MAX(ABS(A1:A5))',
    'SUM(LEN(A1:A5))',
    'SUM(A1:A5%)',
    'A1:A5&"x"',
    'SUM((A1:A5>2)*B1:B5)',
    'VLOOKUP(A1:A5,D1:F20,2,FALSE)',
    'SUMIF(A1:A9,B1:B3,C1:C9)',
    'SUM(ROW(A1:A5))',
    'INDEX(A1:C9,0,2)*2',
    'SUM(INDEX(A1:C9,,2)*D1:D9)',
    'OFFSET(A1,0,0,5,1)*2',
    'INDIRECT("A1:A5")*2',
    'SUM({1,2,3}*A1)',
    'TRANSPOSE(A1:A3)',
    'SUM(MMULT(A1:B2,D1:E2))',
    'FILTER(A1:A5,A1:A5>2)',
    'LET(r,A1:A5,SUM(r*2))',
    'LET(a,A1:A5,b,a,MAX(b)-b)',
    'LAMBDA(x,x+1)(41)',
    'SUM(D1#)',
    'SUM(Sales*Qty)',
    'Rate*2',
    'SUM(Table1[Amount]*Table1[Price])',
    'SUM(A1:INDEX(B:B,5)*2)',
    'SUM(A1:B5 B2:C9)',
    'SUM(A1:A5',
  ]
  it.each(safe)('leaves %s as an ordinary formula', (formula) => {
    expect(needsArrayEvaluation(formula)).toBe(false)
  })
  it.each(array)('marks %s for array evaluation', (formula) => {
    expect(needsArrayEvaluation(formula)).toBe(true)
  })

  it('writes a one-cell array calculation as a dynamic-array formula over its own cell', async () => {
    const workbook = {
      id: 'w', name: 'w', sheetOrder: ['s'], styles: {},
      sheets: { s: { id: 's', name: 'S', cellData: {
        0: { 0: { v: 10, t: 2 }, 1: { v: 1, t: 2 }, 3: { f: '=SUM(A1:A2*B1:B2)', v: 50, t: 2 }, 4: { f: '=SUM(A1:A2)', v: 30, t: 2 } },
        1: { 0: { v: 20, t: 2 }, 1: { v: 2, t: 2 } },
      } } },
    }
    const bytes = await encodeFile('xlsx', workbook as never)
    const sheet = await (await JSZip.loadAsync(bytes)).file('xl/worksheets/sheet1.xml')!.async('string')
    expect(sheet).toMatch(/<c r="D1" cm="1"[^>]*><f t="array" ref="D1">SUM\(A1:A2\*B1:B2\)<\/f><v>50<\/v>/)
    expect(sheet).toMatch(/<c r="E1"><f>SUM\(A1:A2\)<\/f><v>30<\/v>/)

    const back = await decodeFile('x.xlsx', bytes)
    const cells = back.sheets![back.sheetOrder![0]]!.cellData!
    expect(cells[0][3].f).toBe('=SUM(A1:A2*B1:B2)')
    expect(cells[0][4]).toMatchObject({ f: '=SUM(A1:A2)', v: 30 })
  })
})
