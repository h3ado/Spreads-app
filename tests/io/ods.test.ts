/**
 * OpenDocument Spreadsheet import and export (src/io/ods). The fixtures are written
 * here by hand, the way LibreOffice writes them (content.xml + styles.xml + meta.xml
 * in a zip with an uncompressed mimetype first), so no office suite is needed.
 */
import type { ICellData, IStyleData, IWorkbookData } from '@univerjs/presets'
import JSZip from 'jszip'
import { describe, expect, it } from 'vitest'
import { decodeFile, encodeFile, FileReport } from '../../src/io/index'
import { excelFormulaToOds, odsFormulaToExcel } from '../../src/io/ods/formula'
import { daysToDuration, serialToDateValue } from '../../src/io/ods/export'
import { dateValueToSerial, durationToDays } from '../../src/io/ods/import'

const NS = `xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0" xmlns:number="urn:oasis:names:tc:opendocument:xmlns:datastyle:1.0" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:meta="urn:oasis:names:tc:opendocument:xmlns:meta:1.0" xmlns:of="urn:oasis:names:tc:opendocument:xmlns:of:1.2" xmlns:tableooo="http://openoffice.org/2009/table"`

async function ods(body: string, automatic = '', styles = '', extra = ''): Promise<Uint8Array> {
  const zip = new JSZip()
  zip.file('mimetype', 'application/vnd.oasis.opendocument.spreadsheet', { compression: 'STORE' })
  zip.file('content.xml', `<?xml version="1.0" encoding="UTF-8"?><office:document-content ${NS} office:version="1.3"><office:automatic-styles>${automatic}</office:automatic-styles><office:body><office:spreadsheet>${body}${extra}</office:spreadsheet></office:body></office:document-content>`)
  zip.file('styles.xml', `<?xml version="1.0" encoding="UTF-8"?><office:document-styles ${NS} office:version="1.3"><office:styles><style:default-style style:family="table-cell"><style:text-properties style:font-name="Liberation Sans" fo:font-size="10pt"/></style:default-style>${styles}</office:styles></office:document-styles>`)
  zip.file('meta.xml', `<?xml version="1.0" encoding="UTF-8"?><office:document-meta ${NS}><office:meta><meta:generator>LibreOffice/24.2$Linux</meta:generator></office:meta></office:document-meta>`)
  return zip.generateAsync({ type: 'uint8array' })
}

interface Sheet {
  id: string
  name: string
  rowCount: number
  hidden?: number
  tabColor?: string
  cellData: Record<number, Record<number, ICellData>>
  columnData: Record<number, { w?: number; hd?: number }>
  rowData: Record<number, { h?: number; hd?: number }>
  mergeData: unknown[]
}

async function load(bytes: Uint8Array) {
  const report = new FileReport()
  const raw = await decodeFile('test.ods', bytes, { report }) as IWorkbookData
  const workbook = raw as unknown as Omit<IWorkbookData, 'sheets'> & { sheets: Record<string, Sheet> }
  const first = workbook.sheets[workbook.sheetOrder[0]]
  const style = (s: unknown): IStyleData => (typeof s === 'string' ? (workbook.styles as Record<string, IStyleData>)[s] : s as IStyleData) ?? {}
  const resource = <T>(name: string) => {
    const data = workbook.resources?.find((r) => r.name === name)?.data
    return data ? JSON.parse(data) as T : null
  }
  return { workbook, report, first, style, resource }
}

const AUTOMATIC = `
<number:number-style style:name="N2"><number:number number:decimal-places="2" number:min-decimal-places="2" number:min-integer-digits="1" number:grouping="true"/></number:number-style>
<number:percentage-style style:name="N3"><number:number number:decimal-places="1" number:min-decimal-places="1" number:min-integer-digits="1"/><number:text>%</number:text></number:percentage-style>
<number:currency-style style:name="N4"><number:currency-symbol number:language="en" number:country="US">$</number:currency-symbol><number:number number:decimal-places="2" number:min-decimal-places="2" number:min-integer-digits="1" number:grouping="true"/></number:currency-style>
<number:date-style style:name="N5"><number:day number:style="long"/><number:text>/</number:text><number:month number:style="long"/><number:text>/</number:text><number:year number:style="long"/></number:date-style>
<number:time-style style:name="N6"><number:hours number:style="long"/><number:text>:</number:text><number:minutes number:style="long"/></number:time-style>
<style:style style:name="co1" style:family="table-column"><style:table-column-properties style:column-width="2.54cm"/></style:style>
<style:style style:name="co2" style:family="table-column"><style:table-column-properties style:column-width="1in"/></style:style>
<style:style style:name="ro1" style:family="table-row"><style:table-row-properties style:row-height="0.452cm" style:use-optimal-row-height="true"/></style:style>
<style:style style:name="ro2" style:family="table-row"><style:table-row-properties style:row-height="30pt" style:use-optimal-row-height="false"/></style:style>
<style:style style:name="ta1" style:family="table"><style:table-properties table:display="true" tableooo:tab-color="#ff0000"/></style:style>
<style:style style:name="ta2" style:family="table"><style:table-properties table:display="false"/></style:style>
<style:style style:name="ce1" style:family="table-cell" style:parent-style-name="Heading"><style:table-cell-properties fo:background-color="#ffff00" fo:border="0.74pt solid #000000" fo:wrap-option="wrap" style:vertical-align="middle"/><style:paragraph-properties fo:text-align="center"/><style:text-properties fo:color="#ff0000" fo:font-size="14pt" style:text-underline-style="solid" fo:font-style="italic"/></style:style>
<style:style style:name="ce2" style:family="table-cell" style:data-style-name="N2"/>
<style:style style:name="ce3" style:family="table-cell" style:data-style-name="N3"/>
<style:style style:name="ce4" style:family="table-cell" style:data-style-name="N4"/>
<style:style style:name="ce5" style:family="table-cell" style:data-style-name="N5"/>
<style:style style:name="ce6" style:family="table-cell" style:data-style-name="N6"/>
<style:style style:name="ce7" style:family="table-cell"><style:table-cell-properties fo:border-bottom="2.49pt double #0000ff" fo:background-color="#c0c0c0"/></style:style>`

const NAMED = `<style:style style:name="Heading" style:family="table-cell"><style:text-properties fo:font-weight="bold"/></style:style>`

const SHEET1 = `
<table:table table:name="Data" table:style-name="ta1">
  <table:table-column table:style-name="co1"/>
  <table:table-column table:style-name="co2" table:number-columns-repeated="2"/>
  <table:table-column table:style-name="co1" table:visibility="collapse"/>
  <table:table-column table:style-name="co1" table:number-columns-repeated="16380"/>
  <table:table-row table:style-name="ro1">
    <table:table-cell table:style-name="ce1" office:value-type="string" office:string-value="Title"><text:p>Title</text:p></table:table-cell>
    <table:table-cell office:value-type="float" office:value="3.5"><text:p>3.5</text:p></table:table-cell>
    <table:table-cell table:style-name="ce2" office:value-type="float" office:value="1234.5"><text:p>1,234.50</text:p></table:table-cell>
    <table:table-cell table:style-name="ce3" office:value-type="percentage" office:value="0.125"><text:p>12.5%</text:p></table:table-cell>
    <table:table-cell table:number-columns-repeated="16380"/>
  </table:table-row>
  <table:table-row table:style-name="ro2">
    <table:table-cell table:style-name="ce4" office:value-type="currency" office:currency="USD" office:value="99.95"><text:p>$99.95</text:p></table:table-cell>
    <table:table-cell table:style-name="ce5" office:value-type="date" office:date-value="2024-03-05"><text:p>05/03/2024</text:p></table:table-cell>
    <table:table-cell table:style-name="ce6" office:value-type="time" office:time-value="PT12H30M00S"><text:p>12:30</text:p></table:table-cell>
    <table:table-cell office:value-type="boolean" office:boolean-value="true"><text:p>TRUE</text:p></table:table-cell>
  </table:table-row>
  <table:table-row table:style-name="ro1">
    <table:table-cell table:formula="of:=SUM([.B1:.C1])" office:value-type="float" office:value="1238"><text:p>1238</text:p></table:table-cell>
    <table:table-cell table:formula="of:=[$Other.A1]&amp;&quot;; x&quot;" office:value-type="string" office:string-value="hi; x"><text:p>hi; x</text:p></table:table-cell>
    <table:table-cell table:formula="of:=IF([.B1]&gt;1;&quot;big&quot;;&quot;small&quot;)" office:value-type="string" office:string-value="big"><text:p>big</text:p></table:table-cell>
    <table:table-cell office:value-type="string"><text:p>two<text:s text:c="2"/>spaces</text:p><text:p>second line</text:p></table:table-cell>
  </table:table-row>
  <table:table-row table:style-name="ro1" table:visibility="collapse">
    <table:table-cell table:number-columns-spanned="2" table:number-rows-spanned="2" office:value-type="string"><text:p>Merged</text:p><office:annotation office:display="true"><dc:creator>Ann</dc:creator><text:p>A note</text:p><text:p>on two lines</text:p></office:annotation></table:table-cell>
    <table:covered-table-cell/>
    <table:table-cell table:style-name="ce7" table:number-columns-repeated="2"/>
  </table:table-row>
  <table:table-row table:style-name="ro1" table:number-rows-repeated="3">
    <table:covered-table-cell table:number-columns-repeated="2"/>
    <table:table-cell office:value-type="float" office:value="7"><text:p>7</text:p></table:table-cell>
  </table:table-row>
  <table:table-row table:style-name="ro1" table:number-rows-repeated="1048567"><table:table-cell table:number-columns-repeated="16384"/></table:table-row>
</table:table>
<table:table table:name="Other" table:style-name="ta2">
  <table:table-row><table:table-cell office:value-type="string"><text:p>hi</text:p></table:table-cell></table:table-row>
</table:table>`

const NAMES = `<table:named-expressions><table:named-range table:name="Prices" table:base-cell-address="$Data.$C$1" table:cell-range-address="$Data.$C$1:.$D$1"/><table:named-expression table:name="Rate" table:base-cell-address="$Data.$A$1" table:expression="of:=0.05*2"/></table:named-expressions>`

describe('OpenFormula translation', () => {
  const toExcel: Array<[string, string]> = [
    ['of:=SUM([.A1:.B2])', '=SUM(A1:B2)'],
    ['of:=[.A1]+[.$B$2]', '=A1+$B$2'],
    ['of:=[$Sheet2.A1]', '=Sheet2!A1'],
    ['of:=SUM([$Sheet2.A1:.B5])', '=SUM(Sheet2!A1:B5)'],
    ['of:=SUM([$Sheet2.A1:$Sheet2.B5])', '=SUM(Sheet2!A1:B5)'],
    ["of:=[$'My Sheet'.C3]*2", "='My Sheet'!C3*2"],
    ["of:=[$'It''s'.A1]", "='It''s'!A1"],
    ['of:=IF([.A1]>0;"yes";"no")', '=IF(A1>0,"yes","no")'],
    ['of:="a;b"&[.A1]', '="a;b"&A1'],
    ['of:=SUM({1;2|3;4})', '=SUM({1,2;3,4})'],
    ['of:=COM.MICROSOFT.IFS([.A1]>1;1;TRUE();0)', '=IFS(A1>1,1,TRUE,0)'],
    ['of:=SUM([.A:.A])', '=SUM(A:A)'],
    ['of:=SUM([.3:.5])', '=SUM(3:5)'],
    ['of:=[.#REF!]+1', '=#REF!+1'],
    ['of:=VLOOKUP([.A2];[$Prices.A1:.B10];2;0)', '=VLOOKUP(A2,Prices!A1:B10,2,0)'],
    ['oooc:=SUM([.A1:.A3])', '=SUM(A1:A3)'],
    ['of:=SUM(([.A1:.A2]~[.C1:.C2]))', '=SUM((A1:A2,C1:C2))'],
  ]
  it.each(toExcel)('%s -> %s', (ods, excel) => {
    expect(odsFormulaToExcel(ods).formula).toBe(excel)
  })

  const toOds: Array<[string, string]> = [
    ['=SUM(A1:B2)', 'of:=SUM([.A1:.B2])'],
    ['=A1+$B$2', 'of:=[.A1]+[.$B$2]'],
    ['=Sheet2!A1', 'of:=[$Sheet2.A1]'],
    ["='My Sheet'!C3*2", "of:=[$'My Sheet'.C3]*2"],
    ['=IF(A1>0,"yes","no")', 'of:=IF([.A1]>0;"yes";"no")'],
    ['="a,b"&A1', 'of:="a,b"&[.A1]'],
    ['=SUM({1,2;3,4})', 'of:=SUM({1;2|3;4})'],
    ['=LOG10(100)', 'of:=LOG10(100)'],
    ['=IFS(A1>1,1,TRUE,0)', 'of:=COM.MICROSOFT.IFS([.A1]>1;1;TRUE;0)'],
    ['=SUM(A:A)', 'of:=SUM([.A:.A])'],
    ['=Rate*2', 'of:=Rate*2'],
    ['=1.5E3+A1', 'of:=1.5E3+[.A1]'],
  ]
  it.each(toOds)('%s -> %s', (excel, ods) => {
    expect(excelFormulaToOds(excel).formula).toBe(ods)
  })

  it('round-trips both ways', () => {
    for (const [, excel] of toExcel.filter(([ods]) => !ods.includes('#REF') && !ods.includes('~') && !ods.startsWith('oooc') && !ods.includes('TRUE()') && !ods.includes('$Sheet2.A1:$Sheet2'))) {
      expect(odsFormulaToExcel(excelFormulaToOds(excel).formula).formula).toBe(excel)
    }
  })
})

describe('dates and times', () => {
  it('converts date values and durations', () => {
    expect(dateValueToSerial('2024-03-05')).toBe(45356)
    expect(dateValueToSerial('1899-12-30')).toBe(0)
    expect(dateValueToSerial('2024-03-05T12:00:00')).toBe(45356.5)
    expect(durationToDays('PT12H30M00S')).toBeCloseTo(0.5208333, 6)
    expect(durationToDays('PT36H00M00S')).toBe(1.5)
    expect(serialToDateValue(45356)).toBe('2024-03-05')
    expect(serialToDateValue(45356.5)).toBe('2024-03-05T12:00:00')
    expect(daysToDuration(0.5208333333)).toBe('PT12H30M00S')
  })
})

describe('.ods import', () => {
  it('reads values of every type with their formats', async () => {
    const { first, style, report } = await load(await ods(SHEET1, AUTOMATIC, NAMED, NAMES))
    const cells = first.cellData
    expect(first.name).toBe('Data')
    expect(cells[0][0]).toMatchObject({ v: 'Title', t: 1 })
    expect(cells[0][1]).toMatchObject({ v: 3.5, t: 2 })
    expect(cells[0][2]).toMatchObject({ v: 1234.5 })
    expect(style(cells[0][2].s).n?.pattern).toBe('#,##0.00')
    expect(style(cells[0][3].s).n?.pattern).toBe('0.0%')
    expect(cells[1][0]).toMatchObject({ v: 99.95 })
    expect(style(cells[1][0].s).n?.pattern).toBe('$#,##0.00')
    expect(cells[1][1]).toMatchObject({ v: 45356 })
    expect(style(cells[1][1].s).n?.pattern).toBe('dd/mm/yyyy')
    expect(cells[1][2].v).toBeCloseTo(0.5208333, 6)
    expect(style(cells[1][2].s).n?.pattern).toBe('hh:mm')
    expect(cells[1][3]).toMatchObject({ v: 1, t: 3 })
    expect(cells[2][3].v).toBe('two  spaces\nsecond line')
    expect(report.items.some((item) => item.message.includes('LibreOffice'))).toBe(true)
  })

  it('reads formulas with their cached values', async () => {
    const { first } = await load(await ods(SHEET1, AUTOMATIC, NAMED, NAMES))
    expect(first.cellData[2][0]).toMatchObject({ f: '=SUM(B1:C1)', v: 1238 })
    expect(first.cellData[2][1]).toMatchObject({ f: '=Other!A1&"; x"', v: 'hi; x' })
    expect(first.cellData[2][2]).toMatchObject({ f: '=IF(B1>1,"big","small")', v: 'big' })
  })

  it('reads styles, inheriting from named styles', async () => {
    const { first, style } = await load(await ods(SHEET1, AUTOMATIC, NAMED, NAMES))
    const title = style(first.cellData[0][0].s)
    expect(title).toMatchObject({ bl: 1, it: 1, fs: 14, cl: { rgb: '#ff0000' }, bg: { rgb: '#ffff00' }, ht: 2, vt: 2, tb: 3, ul: { s: 1 } })
    expect(title.bd?.t).toMatchObject({ s: 1, cl: { rgb: '#000000' } })
    // Default style from styles.xml underneath.
    expect(title.ff).toBe('Liberation Sans')
    // Empty cells that only carry a fill/border keep it.
    const bordered = style(first.cellData[3][2].s)
    expect(bordered.bg).toEqual({ rgb: '#c0c0c0' })
    expect(bordered.bd?.b).toMatchObject({ s: 7, cl: { rgb: '#0000ff' } })
    expect(style(first.cellData[3][3].s).bg).toEqual({ rgb: '#c0c0c0' })
  })

  it('reads merges, sizes, hidden rows, columns and sheets, repeats and notes', async () => {
    const { workbook, first, resource } = await load(await ods(SHEET1, AUTOMATIC, NAMED, NAMES))
    expect(first.mergeData).toEqual([{ startRow: 3, endRow: 4, startColumn: 0, endColumn: 1 }])
    // 2.54cm and 1in are both 96 pixels.
    expect(first.columnData[0].w).toBe(96)
    expect(first.columnData[1].w).toBe(96)
    expect(first.columnData[3].hd).toBe(1)
    expect(first.rowData[1]).toMatchObject({ h: 40 })
    expect(first.rowData[0]?.h).toBeUndefined()
    expect(first.rowData[3].hd).toBe(1)
    // A row repeated 3 times with a value in it is three rows.
    expect([4, 5, 6].map((r) => first.cellData[r][2].v)).toEqual([7, 7, 7])
    // The trailing million empty rows were not expanded.
    expect(first.rowCount).toBeLessThan(2000)
    expect(Object.keys(first.cellData).length).toBeLessThan(10)
    expect(first.tabColor).toBe('#ff0000')
    const other = workbook.sheets[workbook.sheetOrder[1]]
    expect(other.hidden).toBe(1)
    const notes = resource<Record<string, Record<number, Record<number, { note: string; show: boolean }>>>>('SHEET_NOTE_PLUGIN')!
    expect(notes[first.id][3][0]).toMatchObject({ note: 'A note\non two lines', show: true })
  })

  it('reads named ranges and expressions', async () => {
    const { resource } = await load(await ods(SHEET1, AUTOMATIC, NAMED, NAMES))
    const names = Object.values(resource<Record<string, { name: string; formulaOrRefString: string }>>('SHEET_DEFINED_NAME_PLUGIN')!)
    expect(names).toEqual([
      expect.objectContaining({ name: 'Prices', formulaOrRefString: 'Data!$C$1:$D$1' }),
      expect.objectContaining({ name: 'Rate', formulaOrRefString: '=0.05*2' }),
    ])
  })

  it('refuses a file that is not a spreadsheet', async () => {
    const zip = new JSZip()
    zip.file('mimetype', 'application/vnd.oasis.opendocument.text', { compression: 'STORE' })
    zip.file('content.xml', `<office:document-content ${NS}><office:body><office:text/></office:body></office:document-content>`)
    await expect(decodeFile('letter.ods', await zip.generateAsync({ type: 'uint8array' }))).rejects.toThrow(/not a spreadsheet/)
  })
})

describe('.ods export', () => {
  it('writes a valid package: mimetype first and uncompressed, manifest, content', async () => {
    const { workbook } = await load(await ods(SHEET1, AUTOMATIC, NAMED, NAMES))
    const bytes = await encodeFile('ods', workbook as unknown as IWorkbookData)
    // "PK", then the first entry's name at offset 30.
    expect(new TextDecoder().decode(bytes.slice(30, 38))).toBe('mimetype')
    expect(new TextDecoder().decode(bytes.slice(38, 38 + 46))).toBe('application/vnd.oasis.opendocument.spreadsheet')
    const zip = await JSZip.loadAsync(bytes)
    expect(Object.keys(zip.files)).toEqual(expect.arrayContaining(['mimetype', 'content.xml', 'styles.xml', 'meta.xml', 'META-INF/manifest.xml']))
    const content = await zip.file('content.xml')!.async('string')
    expect(content).toContain('table:formula="of:=SUM([.B1:.C1])"')
    expect(content).toContain('office:value-type="date" office:date-value="2024-03-05"')
    expect(content).toContain('office:value-type="time" office:time-value="PT12H30M00S"')
    expect(content).toContain('office:value-type="percentage" office:value="0.125"')
    expect(content).toContain('office:value-type="boolean" office:boolean-value="true"')
    expect(content).toContain('table:number-columns-spanned="2" table:number-rows-spanned="2"')
    expect(content).toContain('<table:covered-table-cell/>')
    // Compressed: no row is written a thousand times.
    expect(content.length).toBeLessThan(20000)
  })

  it('round-trips through import', async () => {
    const original = await load(await ods(SHEET1, AUTOMATIC, NAMED, NAMES))
    const again = await load(await encodeFile('ods', original.workbook as unknown as IWorkbookData, { report: new FileReport() }))
    const a = original.first
    const b = again.first
    for (const [r, c] of [[0, 0], [0, 1], [0, 2], [0, 3], [1, 0], [1, 1], [1, 3], [2, 0], [2, 1], [2, 2], [2, 3], [4, 2], [6, 2]]) {
      expect({ v: b.cellData[r][c].v, f: b.cellData[r][c].f, t: b.cellData[r][c].t }, `${r},${c}`).toEqual({ v: a.cellData[r][c].v, f: a.cellData[r][c].f, t: a.cellData[r][c].t })
    }
    expect(b.cellData[1][2].v).toBeCloseTo(a.cellData[1][2].v as number, 6)
    for (const [r, c] of [[0, 0], [0, 2], [0, 3], [1, 0], [1, 1], [1, 2], [3, 2]]) {
      const sa = original.style(a.cellData[r][c].s)
      const sb = again.style(b.cellData[r][c].s)
      expect({ ...sb, ff: undefined }, `${r},${c}`).toEqual({ ...sa, ff: undefined })
    }
    expect(b.mergeData).toEqual(a.mergeData)
    expect(b.columnData[1].w).toBe(96)
    expect(b.columnData[3].hd).toBe(1)
    expect(b.rowData[1].h).toBe(40)
    expect(b.rowData[3].hd).toBe(1)
    expect(b.tabColor).toBe('#ff0000')
    expect(again.workbook.sheets[again.workbook.sheetOrder[1]].hidden).toBe(1)
    const notes = again.resource<Record<string, Record<number, Record<number, { note: string }>>>>('SHEET_NOTE_PLUGIN')!
    expect(notes[b.id][3][0].note).toBe('A note\non two lines')
    const names = Object.values(again.resource<Record<string, { name: string; formulaOrRefString: string }>>('SHEET_DEFINED_NAME_PLUGIN')!)
    expect(names.map((n) => [n.name, n.formulaOrRefString])).toEqual([['Prices', 'Data!$C$1:$D$1'], ['Rate', '=0.05*2']])
  })

  it('writes a fresh workbook and reports what it cannot carry', async () => {
    const workbook = {
      id: 'w', name: 'Book', appVersion: '', locale: 'enUS', styles: { s1: { bl: 1, n: { pattern: 'yyyy-mm-dd' } } },
      sheetOrder: ['s'],
      sheets: { s: { id: 's', name: 'Sheet 1', rowCount: 100, columnCount: 10, cellData: { 0: { 0: { v: 45356, t: 2, s: 's1' }, 1: { v: 'a|b', t: 1 } }, 2: { 4: { v: 2, t: 2 } } } } },
      resources: [{ name: 'SHEET_DRAWING_PLUGIN', data: '{"s":{"data":{"x":{}},"order":["x"]}}' }],
    } as unknown as IWorkbookData
    const report = new FileReport()
    const back = await load(await encodeFile('ods', workbook, { report }))
    expect(back.first.name).toBe('Sheet 1')
    expect(back.first.cellData[0][0].v).toBe(45356)
    expect(back.style(back.first.cellData[0][0].s)).toMatchObject({ bl: 1, n: { pattern: 'yyyy-mm-dd' } })
    expect(back.first.cellData[2][4].v).toBe(2)
    expect(report.items.some((item) => item.severity === 'dropped' && item.part === 'Objects')).toBe(true)
  })
})
