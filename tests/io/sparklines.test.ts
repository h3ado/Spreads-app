import type { IWorkbookData } from '@univerjs/presets'
import { describe, expect, it } from 'vitest'
import { createGroup, type SparklineState } from '../../src/charts/sparklines/model'
import { parseSheetRef } from '../../src/io/xlsx/sparklines'
import { exportWorkbook, hasOpenpyxl, importBytes, openpyxl, readParts } from './helpers'

const RESOURCE = 'SHEET_SPARKLINE_PLUGIN'
const r = (startRow: number, endRow: number, startColumn: number, endColumn: number) => ({ startRow, endRow, startColumn, endColumn })

function workbook(state: SparklineState): IWorkbookData {
  const cellData: Record<number, Record<number, { v: number | string; t?: number }>> = { 0: { 0: { v: 'Q', t: 1 } } }
  for (let row = 1; row <= 3; row++) {
    cellData[row] = {}
    for (let column = 1; column <= 4; column++) cellData[row][column] = { v: (row * 7 + column * 3) % 11 - 4, t: 2 }
  }
  return {
    id: 'wb', name: 'Spark', appVersion: '', locale: 'enUS' as never, styles: {},
    sheetOrder: ['s1', 's2'],
    sheets: {
      s1: { id: 's1', name: 'Data', cellData } as never,
      s2: { id: 's2', name: 'Q 1 summary', cellData: {} } as never,
    },
    resources: [{ name: RESOURCE, data: JSON.stringify(state) }],
  } as unknown as IWorkbookData
}

const lineGroup = createGroup({
  id: 'a',
  type: 'line',
  sparklines: [1, 2, 3].map((row) => ({ row, column: 6, source: { sheetId: 's1', range: r(row, row, 1, 4) } })),
  high: true, low: true, markers: true, axis: true, emptyCells: 'span', lineWeight: 1.5,
  minAxis: 'custom', manualMin: -5, maxAxis: 'group', rightToLeft: true, displayHidden: true,
})
const columnGroup = createGroup({
  id: 'b', type: 'column', negative: true, first: true, last: true,
  sparklines: [{ row: 0, column: 0, source: { sheetId: 's1', range: r(1, 3, 1, 1) } }],
})
const winGroup = createGroup({ id: 'c', type: 'winloss', sparklines: [{ row: 1, column: 0, source: { sheetId: 's1', range: r(2, 2, 1, 4) } }] })
const state: SparklineState = { version: 1, sheets: { s1: [lineGroup], s2: [columnGroup, winGroup] } }

describe('sparklines in Excel files', () => {
  it('parses sheet-qualified references', () => {
    expect(parseSheetRef('Data!B2:E2')).toEqual({ sheet: 'Data', range: r(1, 1, 1, 4) })
    expect(parseSheetRef("'Q 1 ''summary'''!$B$2:$B$9")).toEqual({ sheet: "Q 1 'summary'", range: r(1, 8, 1, 1) })
    expect(parseSheetRef('B2:B4')).toEqual({ sheet: null, range: r(1, 3, 1, 1) })
    expect(parseSheetRef('[1]Data!B2:B4')).toBeNull()
    expect(parseSheetRef('A:A')).toBeNull()
  })

  it('writes x14:sparklineGroups in the worksheet extLst', async () => {
    const bytes = await exportWorkbook(workbook(state))
    const parts = await readParts(bytes)
    const sheet1 = await parts.text('xl/worksheets/sheet1.xml')
    expect(sheet1).toContain('<ext uri="{05C60535-1F16-4fd2-B633-F4F36F0B64E0}"')
    expect(sheet1).toMatch(/<x14:sparklineGroup manualMin="-5" lineWeight="1.5" displayEmptyCellsAs="span" markers="1" high="1" low="1" displayXAxis="1" displayHidden="1" minAxisType="custom" maxAxisType="group" rightToLeft="1">/)
    expect(sheet1).toContain('<x14:colorSeries rgb="FF257DE0"/><x14:colorNegative rgb="FFEC4647"/><x14:colorAxis rgb="FF191919"/><x14:colorMarkers rgb="FF257DE0"/>')
    expect(sheet1).toContain('<x14:sparkline><xm:f>Data!B2:E2</xm:f><xm:sqref>G2</xm:sqref></x14:sparkline>')
    // The extLst is the worksheet's last child.
    expect(sheet1.trim()).toMatch(/<\/extLst><\/worksheet>$/)
    const sheet2 = await parts.text('xl/worksheets/sheet2.xml')
    expect(sheet2).toMatch(/<x14:sparklineGroup lineWeight="1.25" type="column" displayEmptyCellsAs="gap" first="1" last="1" negative="1">/)
    expect(sheet2).toMatch(/<x14:sparklineGroup lineWeight="1.25" type="stem" displayEmptyCellsAs="gap">/)
    expect(sheet2).toContain('<xm:f>Data!B2:B4</xm:f><xm:sqref>A1</xm:sqref>')
  })

  it('reads them back with every setting', async () => {
    const bytes = await exportWorkbook(workbook(state))
    const book = await importBytes('spark.xlsx', bytes)
    const read = book.resource<SparklineState>(RESOURCE)!
    const data = book.sheet('Data').id as string
    const summary = book.sheet('Q 1 summary').id as string
    const strip = (g: unknown) => ({ ...(g as object), id: undefined, sparklines: undefined })
    expect(read.sheets[data].map(strip)).toEqual([strip(lineGroup)])
    expect(read.sheets[data][0].sparklines).toEqual(lineGroup.sparklines.map((s) => ({ ...s, source: { ...s.source, sheetId: data } })))
    expect(read.sheets[summary].map((g) => [g.type, g.negative, g.first, g.last, g.axis])).toEqual([['column', true, true, true, false], ['winloss', false, false, false, false]])
    expect(book.report.items.map((i) => `${i.part}: ${i.message}`)).toContain('Sparklines: 3 sparkline(s) on Data were imported')
  })

  it('reads Excel-written groups: theme colours, defaults and a date axis', async () => {
    const ext = '<extLst><ext uri="{05C60535-1F16-4fd2-B633-F4F36F0B64E0}" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"><x14:sparklineGroups xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main">'
      + '<x14:sparklineGroup dateAxis="1" markers="1"><x14:colorSeries theme="4" tint="-0.499984740745262"/><x14:colorMarkers rgb="FFFF0000"/><xm:f>Data!B1:E1</xm:f><x14:sparklines><x14:sparkline><xm:f>Data!B2:E2</xm:f><xm:sqref>G2</xm:sqref></x14:sparkline><x14:sparkline><xm:f>[2]Other!A1:A3</xm:f><xm:sqref>G3</xm:sqref></x14:sparkline></x14:sparklines></x14:sparklineGroup>'
      + '</x14:sparklineGroups></ext></extLst>'
    const plain = await exportWorkbook(workbook({ version: 1, sheets: {} }))
    const JSZip = (await import('jszip')).default
    const zip = await JSZip.loadAsync(plain)
    const sheetXml = await zip.file('xl/worksheets/sheet1.xml')!.async('string')
    zip.file('xl/worksheets/sheet1.xml', sheetXml.replace('</worksheet>', `${ext}</worksheet>`))
    const book = await importBytes('excel.xlsx', new Uint8Array(await zip.generateAsync({ type: 'uint8array' })))
    const [group] = book.resource<SparklineState>(RESOURCE)!.sheets[book.sheet('Data').id as string]
    expect(group.sparklines).toHaveLength(1)
    expect(group.markers).toBe(true)
    expect(group.emptyCells).toBe('zero')
    expect(group.lineWeight).toBe(0.75)
    expect(group.colors.markers).toBe('#ff0000')
    expect(group.colors.series).toMatch(/^#[0-9a-f]{6}$/)
    expect(group.colors.high).toBe('#d00000')
    const lines = book.report.items.map((i) => `${i.part}: ${i.message}`)
    // The date axis is kept (it used to be spaced evenly with a report line).
    expect(group.dateAxis).toEqual({ sheetId: book.sheet('Data').id, range: r(0, 0, 1, 4) })
    expect(lines.some((l) => l.includes('date axis'))).toBe(false)
    expect(lines.some((l) => l.includes('G3 reads from [2]Other!A1:A3'))).toBe(true)
  })

  it('writes a date axis as dateAxis="1" and the group\'s own xm:f, and reads it back', async () => {
    const dated = createGroup({ ...lineGroup, id: 'd', dateAxis: { sheetId: 's2', range: r(0, 0, 1, 4) } })
    const bytes = await exportWorkbook(workbook({ version: 1, sheets: { s1: [dated] } }))
    const sheet1 = await (await readParts(bytes)).text('xl/worksheets/sheet1.xml')
    expect(sheet1).toMatch(/<x14:sparklineGroup [^>]*dateAxis="1"/)
    expect(sheet1).toContain('<x14:colorLow rgb="FFEC4647"/><xm:f>\'Q 1 summary\'!B1:E1</xm:f><x14:sparklines>')
    const book = await importBytes('dated.xlsx', bytes)
    const [group] = book.resource<SparklineState>(RESOURCE)!.sheets[book.sheet('Data').id as string]
    expect(group.dateAxis).toEqual({ sheetId: book.sheet('Q 1 summary').id, range: r(0, 0, 1, 4) })
    expect(group.sparklines).toHaveLength(3)
  })

  it.runIf(hasOpenpyxl)('produces a file openpyxl opens', async () => {
    const bytes = await exportWorkbook(workbook(state))
    expect(openpyxl<string[]>(bytes, 'wb = openpyxl.load_workbook(path)\nprint(json.dumps(wb.sheetnames))')).toEqual(['Data', 'Q 1 summary'])
  })
})
