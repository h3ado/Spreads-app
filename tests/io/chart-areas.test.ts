import type { IWorkbookData } from '@univerjs/presets'
import { describe, expect, it } from 'vitest'
import { type ChartSpec, createSpec } from '../../src/charts/model'
import type { DrawingResource } from '../../src/io/xlsx/drawings'
import { exportWorkbook, importBytes, readParts } from './helpers'

/** Charts whose source is several areas, or on a sheet with a comma in its name, to .xlsx and back. */
const RESOURCE = 'SHEET_DRAWING_PLUGIN'

function book(rows: Array<Array<string | number | null>>, spec: Partial<ChartSpec>, name = 'Data'): Partial<IWorkbookData> {
  const cellData = Object.fromEntries(rows.map((row, r) => [r, Object.fromEntries(row.flatMap((v, c) => (v === null ? [] : [[c, { v }]])))]))
  const chart = createSpec({ id: 'c1', type: 'line', source: { sheetId: 's1', range: { startRow: 0, endRow: 0, startColumn: 0, endColumn: 0 } }, ...spec })
  const anchor = { from: { column: 8, columnOffset: 0, row: 1, rowOffset: 0 }, to: { column: 14, columnOffset: 0, row: 15, rowOffset: 0 } }
  const drawing = { unitId: 'wb', subUnitId: 's1', drawingId: 'c1', drawingType: 8, componentKey: 'sheet-chart', sheetTransform: anchor, axisAlignSheetTransform: anchor, transform: { left: 600, top: 20, width: 480, height: 280 }, data: { spec: chart } }
  return {
    sheetOrder: ['s1'],
    sheets: { s1: { id: 's1', name, cellData: cellData as never, rowCount: 100, columnCount: 26 } },
    resources: [{ name: RESOURCE, data: JSON.stringify({ s1: { data: { c1: drawing }, order: ['c1'] } }) }],
  }
}

async function trip(data: Partial<IWorkbookData>) {
  const bytes = await exportWorkbook(data)
  const parts = await readParts(bytes)
  const xml = await parts.text('xl/charts/chart1.xml')
  const again = await importBytes('again.xlsx', bytes)
  const entry = Object.values(again.resource<DrawingResource>(RESOURCE) ?? {})[0]
  return { xml, formulas: [...xml.matchAll(/<c:f>([^<]*)<\/c:f>/g)].map((m) => m[1].replace(/&apos;|&#39;/g, "'")), spec: entry && (entry.data[entry.order[0]].data as { spec: ChartSpec }).spec }
}
const at = (startRow: number, endRow: number, startColumn: number, endColumn: number) => ({ startRow, endRow, startColumn, endColumn })

describe('multi-area charts in xlsx', () => {
  const months = [['Month', 'Cost', 'Sales'], ['Jan', 1, 10], ['Feb', 2, 20], ['Mar', 3, 30]]
  it('keeps series that sit apart from their labels', async () => {
    const { formulas, xml, spec } = await trip(book(months, { source: { sheetId: 's1', range: at(0, 3, 0, 0) }, extraRanges: [at(0, 3, 2, 2)], headers: true, categories: true }))
    expect(formulas).toEqual(['Data!$C$1', 'Data!$A$2:$A$4', 'Data!$C$2:$C$4'])
    expect(xml).toContain('<c:v>30</c:v>')
    expect(spec?.source.range).toMatchObject(at(0, 3, 0, 2))
    expect(spec?.series).toMatchObject({ 0: { hidden: true } })
    expect(spec?.series[1]?.hidden).toBeUndefined()
  })

  it('writes stacked areas as one reference with a gap, and reads it back as the same areas', async () => {
    const rows = [['Month', 'Sales'], ['Jan', 10], ['Feb', 20], ['Note', null], ['Mar', 30], ['Apr', 40]]
    const { formulas, xml, spec } = await trip(book(rows, { source: { sheetId: 's1', range: at(0, 2, 0, 1) }, extraRanges: [at(4, 5, 0, 1)], headers: true, categories: true }))
    expect(formulas).toEqual(['Data!$B$1', '(Data!$A$2:$A$3,Data!$A$5:$A$6)', '(Data!$B$2:$B$3,Data!$B$5:$B$6)'])
    expect(xml).toContain('<c:ptCount val="4"/>')
    expect(spec?.source.range).toMatchObject(at(0, 2, 0, 1))
    expect(spec?.extraRanges.map((r) => at(r.startRow, r.endRow, r.startColumn, r.endColumn))).toEqual([at(4, 5, 0, 1)])
  })

  it('keeps a header row and one data row picked with Ctrl', async () => {
    const rows = [['Region', 'Q1', 'Q2'], ['North', 1, 2], ['South', 5, 7]]
    const { formulas, spec } = await trip(book(rows, { source: { sheetId: 's1', range: at(0, 0, 0, 2) }, extraRanges: [at(2, 2, 0, 2)], headers: true, categories: true, orientation: 'rows' }))
    expect(formulas).toEqual(['Data!$A$3', 'Data!$B$1:$C$1', 'Data!$B$3:$C$3'])
    expect(spec?.orientation).toBe('rows')
  })

  it('reads a chart on a sheet whose name has a comma', async () => {
    const { spec } = await trip(book(months, { source: { sheetId: 's1', range: at(0, 3, 0, 1) }, headers: true, categories: true }, 'Smith, J'))
    expect(spec?.source.range).toMatchObject(at(0, 3, 0, 1))
  })
})
