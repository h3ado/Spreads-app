import { describe, expect, it } from 'vitest'
import { applyTint } from '../../src/io/xlsx/styles'
import { hasOpenpyxl, importFixture, openpyxl, readParts, roundTrip } from './helpers'

type Extras = { sheets: Record<string, { view?: { activeCell?: string } }>; workbook: { activeTab?: number; r1c1?: boolean; themeXml?: string; defaultFont?: { name: string; size: number } } }

describe('workbook view, theme and calculation', () => {
  it('tints like Excel (HLS luminance)', () => {
    // Excel shows 8EA9DB and 2F5597; its integer HLS steps can differ by one unit per channel.
    const near = (a: string, b: string) => [0, 2, 4].every((i) => Math.abs(Number.parseInt(a.slice(i, i + 2), 16) - Number.parseInt(b.slice(i, i + 2), 16)) <= 1)
    expect(near(applyTint('4472C4', 0.3999755851924192), '8EA9DB')).toBe(true)
    expect(near(applyTint('4472C4', -0.249977111117893), '2F5597')).toBe(true)
  })

  it('imports zoom, headings, selection, active sheet, theme colours and calculation settings', async () => {
    const book = await importFixture('view.xlsx')
    const first = book.sheet('First')
    const second = book.sheet('Second')
    // Accent 1, 40% lighter, from the file's own theme (openpyxl writes the Office 2007 theme: accent 1 is 4F81BD).
    const style = (book.workbook.styles as Record<string, { bg?: { rgb: string }; cl?: { rgb: string } }>)[first.cellData![0][0].s as string]
    expect(style.bg).toEqual({ rgb: '#95B3D7' })
    expect(second.zoomRatio).toBe(1.5)
    expect(second.showGridlines).toBe(0)
    expect(second.rowHeader).toMatchObject({ hidden: 1 })
    const extras = book.resource<Extras>('SHEET_XLSX_EXTRAS_PLUGIN')!
    expect(extras.workbook.activeTab).toBe(1)
    expect(extras.workbook.r1c1).toBe(true)
    expect(extras.workbook.themeXml).toContain('<a:clrScheme')
    expect(extras.workbook.defaultFont).toEqual({ name: 'Calibri', size: 11 })
    expect(extras.sheets[second.id as string].view?.activeCell).toBe('C3')
    expect(book.resource<{ calculation: string }>('SHEET_AUDIT_PLUGIN')).toEqual({ calculation: 'manual' })
    expect(book.workbook.calculationSettings).toEqual({ iterativeCalculation: true, maxIterations: 50, maxChange: 0.01 })
  })

  it('writes them back', async () => {
    const second = await roundTrip(await importFixture('view.xlsx'))
    expect(second.sheet('Second').zoomRatio).toBe(1.5)
    expect(second.workbook.calculationSettings).toEqual({ iterativeCalculation: true, maxIterations: 50, maxChange: 0.01 })
    const parts = await readParts(second.bytes)
    const workbook = await parts.text('xl/workbook.xml')
    expect(workbook).toMatch(/<workbookView[^>]*activeTab="1"/)
    expect(workbook).toMatch(/<calcPr [^>]*calcMode="manual"/)
    expect(workbook).toMatch(/refMode="R1C1"/)
    if (hasOpenpyxl) {
      const result = openpyxl<Record<string, unknown>>(second.bytes, [
        'wb = openpyxl.load_workbook(path)',
        'ws = wb["Second"]',
        'print(json.dumps({"active": wb.active.title, "zoom": ws.sheet_view.zoomScale, "headers": ws.sheet_view.showRowColHeaders, "cell": ws.sheet_view.selection[0].activeCell, "mode": wb.calculation.calcMode, "iterate": wb.calculation.iterate, "count": wb.calculation.iterateCount}))',
      ].join('\n'))
      expect(result).toEqual({ active: 'Second', zoom: 150, headers: false, cell: 'C3', mode: 'manual', iterate: true, count: 50 })
    }
  })
})
