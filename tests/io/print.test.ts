import { describe, expect, it } from 'vitest'
import type { PrintResource } from '../../src/io/xlsx/print'
import { hasOpenpyxl, importFixture, openpyxl, readParts, roundTrip } from './helpers'

const RESOURCE = 'SHEET_PRINT_SETTINGS_PLUGIN'

describe('print settings', () => {
  it('imports page setup, margins, headers/footers, print area and titles, flags and page breaks', async () => {
    const book = await importFixture('print.xlsx')
    const sheets = book.resource<PrintResource>(RESOURCE)!.sheets
    expect(sheets[book.sheet('Report').id as string]).toEqual({
      orientation: 'landscape',
      paperSize: 9,
      fitToPage: true,
      fitToWidth: 1,
      fitToHeight: 0,
      margins: { left: 0.5, right: 0.5, top: 0.8, bottom: 0.8, header: 0.3, footer: 0.3 },
      headerFooter: { oddHeader: '&C&BQuarterly report', oddFooter: '&RPage &P of &N' },
      printArea: ['A1:D60'],
      printTitles: { rows: '1:1', columns: 'A:A' },
      gridLines: true,
      headings: true,
      horizontalCentered: true,
      rowBreaks: [30],
      colBreaks: [2],
    })
    expect(sheets[book.sheet('Scaled').id as string]).toMatchObject({ scale: 75, paperSize: 1 })
  })

  it('round-trips', async () => {
    const first = await importFixture('print.xlsx')
    const second = await roundTrip(first)
    expect(second.resource(RESOURCE)).toEqual(first.resource(RESOURCE))
    const workbook = await (await readParts(second.bytes)).text('xl/workbook.xml')
    expect(workbook).toContain('<definedName name="_xlnm.Print_Area" localSheetId="0">Report!$A$1:$D$60</definedName>')
    expect(workbook).toContain('<definedName name="_xlnm.Print_Titles" localSheetId="0">Report!$A:$A,Report!$1:$1</definedName>')
  })

  it.skipIf(!hasOpenpyxl)('is read by openpyxl', async () => {
    const { bytes } = await roundTrip(await importFixture('print.xlsx'))
    const result = openpyxl<Record<string, unknown>>(bytes, [
      'ws = openpyxl.load_workbook(path)["Report"]',
      'print(json.dumps({"o": ws.page_setup.orientation, "paper": ws.page_setup.paperSize, "fit": ws.sheet_properties.pageSetUpPr.fitToPage, "left": ws.page_margins.left, "head": ws.oddHeader.center.text, "area": ws.print_area, "rows": ws.print_title_rows, "grid": ws.print_options.gridLines, "breaks": [b.id for b in ws.row_breaks.brk]}))',
    ].join('\n'))
    expect(result).toEqual({ o: 'landscape', paper: 9, fit: true, left: 0.5, head: '&BQuarterly report', area: "'Report'!$A$1:$D$60", rows: '$1:$1', grid: true, breaks: [30] })
  })
})
