import type { IWorkbookData } from '@univerjs/presets'
import { describe, expect, it } from 'vitest'
import { exportWorkbook, importFixture, readParts, roundTrip } from './helpers'

type WhatIf = { tables: Record<string, unknown[]>; scenarios: Record<string, Array<{ name: string; comment: string; cells: unknown[] }>> }

describe('what-if, watch window and things Excel holds differently', () => {
  it('imports a data table, scenarios and watched cells, and reports the rest', async () => {
    const book = await importFixture('what-if-excel.xlsx')
    const sheet = book.sheet('Plan')
    const state = book.resource<WhatIf>('SHEET_WHATIF_PLUGIN')!
    expect(state.tables[sheet.id as string]).toEqual([
      { id: 'dt-x1', range: { startRow: 0, endRow: 3, startColumn: 3, endColumn: 4 }, columnInput: { sheetId: sheet.id, row: 0, column: 1 } },
    ])
    expect(state.scenarios[sheet.id as string].map((s) => [s.name, s.comment, s.cells])).toEqual([
      ['High price', 'Optimistic', [{ row: 0, column: 1, value: 12 }]],
      ['Low price', '', [{ row: 0, column: 1, value: 8 }]],
    ])
    expect(book.resource<{ watches: unknown[] }>('SHEET_AUDIT_PLUGIN')!.watches).toEqual([{ sheetId: sheet.id, row: 2, column: 1 }])
    // The interior keeps Excel's cached values; the data-table formula is not a cell formula here.
    expect(sheet.cellData![1][4]).toMatchObject({ v: 800 })
    expect(sheet.cellData![1][4].f).toBeUndefined()
    // External reference: the formula (with the linked file's name) and its cached value are kept.
    expect(sheet.cellData![3][5]).toMatchObject({ f: '=[rates.xlsx]Rates!$A$1', v: 0.05 })
    const lines = book.report.items.map((item) => `${item.part}: ${item.message}`)
    expect(lines.some((line) => line === 'Sparklines: 1 sparkline(s) on Plan were imported')).toBe(true)
    expect(lines.some((line) => line.startsWith('External links: 1 link(s) to other workbooks'))).toBe(true)
    expect(lines.some((line) => line.startsWith('Protection'))).toBe(false)
  })

  it('exports them as Excel does', async () => {
    const second = await roundTrip(await importFixture('what-if-excel.xlsx'))
    const sheetXml = await (await readParts(second.bytes)).text('xl/worksheets/sheet1.xml')
    expect(sheetXml).toMatch(/<c r="E2"[^>]*><f t="dataTable" ref="E2:E4" dt2D="0" dtr="0" r1="B1"\/><v>800<\/v><\/c>/)
    expect(sheetXml).toContain('<scenarios current="0" show="0" sqref="B1"><scenario name="High price" count="1" comment="Optimistic"><inputCells r="B1" val="12"/></scenario>')
    expect(sheetXml).toContain('<cellWatches><cellWatch r="B3"/></cellWatches>')
    // Same tables and scenarios (scenario timestamps are when they were read).
    const strip = (state: WhatIf | undefined) => JSON.stringify(state, (key, value) => (key === 'createdAt' || key === 'modifiedAt' ? undefined : value))
    expect(strip(second.resource<WhatIf>('SHEET_WHATIF_PLUGIN'))).toBe(strip((await importFixture('what-if-excel.xlsx')).resource<WhatIf>('SHEET_WHATIF_PLUGIN')))
  })

  it('writes formulas that refer to other workbooks with Excel\'s link part', async () => {
    const { hasExternalReference } = await import('../../src/io/xlsx/whatif')
    expect(hasExternalReference('[1]Rates!$A$1')).toBe(true)
    expect(hasExternalReference("'[Book.xlsx]Sheet'!A1:B2")).toBe(true)
    expect(hasExternalReference("SUM('C:\\path\\[Book.xlsx]Sheet'!A1)")).toBe(true)
    expect(hasExternalReference('SUM(Sales[Total])+Sales[[#This Row],[Units]]')).toBe(false)
    expect(hasExternalReference('"[1]x!A1"&A1')).toBe(false)
    const second = await roundTrip(await importFixture('what-if-excel.xlsx'))
    const parts = await readParts(second.bytes)
    const sheetXml = await parts.text('xl/worksheets/sheet1.xml')
    expect(sheetXml).toMatch(/<c r="F4"><f>\[1\]Rates!\$A\$1<\/f><v>0\.05<\/v><\/c>/)
    expect(await parts.text('xl/externalLinks/externalLink1.xml')).toContain('<sheetData sheetId="0"><row r="1"><cell r="A1"><v>0.05</v></cell></row></sheetData>')
    expect(second.exportReport.items.map((item) => item.message)).not.toContain('Formulas that refer to other workbooks were exported as their last values (the links are not exported)')
  })

  it('writes =SQL() formulas as values and reports it', async () => {
    const workbook = { sheetOrder: ['s'], sheets: { s: { id: 's', name: 'S', cellData: { 0: { 0: { f: '=SQL("select 1")', v: 1, t: 2 }, 1: { f: '=SUM(A1)', v: 1, t: 2 } } } } } } as unknown as IWorkbookData
    const { FileReport } = await import('../../src/io/index')
    const report = new FileReport()
    const sheetXml = await (await readParts(await exportWorkbook(workbook, report))).text('xl/worksheets/sheet1.xml')
    expect(sheetXml).toMatch(/<c r="A1"><v>1<\/v><\/c>/)
    expect(sheetXml).toMatch(/<c r="B1"><f>SUM\(A1\)<\/f>/)
    expect(report.items.map((item) => item.message)).toContain('=SQL() formulas were exported as their current values (Excel has no SQL function)')
  })
})
