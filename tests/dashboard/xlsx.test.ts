import type { IWorkbookData } from '@univerjs/presets'
import { describe, expect, it } from 'vitest'
import type { SlicerSpec } from '../../src/data/pivot/slicers'
import { salesDashboard } from '../../src/dashboard/templates'
import { FileReport } from '../../src/io/xlsx/report'
import type { UniverTable } from '../../src/io/xlsx/tables'
import { exportWorkbook, importBytes, readParts } from '../io/helpers'

type Drawings = Record<string, { data: Record<string, { componentKey?: string; data?: { slicer?: SlicerSpec } }>; order: string[] }>

/** The sales dashboard template with the region slicer set to East, plus app-only slicers. */
function workbook(): Partial<IWorkbookData> {
  const book = salesDashboard()
  const drawings = JSON.parse(book.resources!.find((r) => r.name === 'SHEET_DRAWING_PLUGIN')!.data) as Drawings
  const dash = drawings['sales-dashboard']
  dash.data['sales-slicer-region'].data!.slicer!.selected = ['East']
  const base = dash.data['sales-slicer-product']
  dash.data['pivot-slicer'] = { ...base, drawingId: 'pivot-slicer', data: { slicer: { id: 'pivot-slicer', pivotIds: ['p1'], column: 'Region', kind: 'list', selected: null } } } as never
  dash.data['timeline'] = { ...base, drawingId: 'timeline', data: { slicer: { id: 'timeline', pivotIds: [], column: 'Date', kind: 'timeline', selected: null, unit: 'month', from: null, to: null, source: { kind: 'table', tableId: 'sales-table' } } } } as never
  dash.order.push('pivot-slicer', 'timeline')
  book.resources = book.resources!.map((r) => (r.name === 'SHEET_DRAWING_PLUGIN' ? { ...r, data: JSON.stringify(drawings) } : r))
  return book
}

describe('table slicers in xlsx', () => {
  it('exports Excel table slicers: cache, slicer part, workbook and sheet ext lists, drawing anchor, defined name, table filter', async () => {
    const report = new FileReport()
    const bytes = await exportWorkbook(workbook(), report)
    const parts = await readParts(bytes)
    expect(parts.paths).toEqual(expect.arrayContaining(['xl/slicerCaches/slicerCache1.xml', 'xl/slicerCaches/slicerCache2.xml', 'xl/slicers/slicer1.xml']))

    const cache = await parts.text('xl/slicerCaches/slicerCache1.xml')
    expect(cache).toContain('<slicerCacheDefinition xmlns="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"')
    expect(cache).toContain('name="Slicer_Region" sourceName="Region"')
    expect(cache).toMatch(/<x:ext uri="\{2F2917AC-EB37-4324-AD4E-5DD8C200BD13\}"[^>]*><x15:tableSlicerCache tableId="1" column="3"\/>/)

    const slicers = await parts.text('xl/slicers/slicer1.xml')
    expect(slicers).toMatch(/<slicer name="Region" cache="Slicer_Region" caption="Region" columnCount="2" style="SlicerStyleLight1" rowHeight="\d+"\/>/)
    expect(slicers).toContain('<slicer name="Product" cache="Slicer_Product" caption="Product" style="SlicerStyleLight6"')

    const workbookXml = await parts.text('xl/workbook.xml')
    expect(workbookXml).toMatch(/<ext uri="\{46BE6895-7355-4a93-B00E-2C351335B9C9\}"[^>]*><x15:slicerCaches[^>]*><x14:slicerCache r:id="rId\d+"\/><x14:slicerCache r:id="rId\d+"\/><\/x15:slicerCaches><\/ext>/)
    expect(workbookXml).toMatch(/<definedName name="Slicer_Region">#N\/A<\/definedName>/)
    const workbookRels = await parts.text('xl/_rels/workbook.xml.rels')
    expect(workbookRels).toContain('Type="http://schemas.microsoft.com/office/2007/relationships/slicerCache" Target="slicerCaches/slicerCache1.xml"')
    const types = await parts.text('[Content_Types].xml')
    expect(types).toContain('PartName="/xl/slicers/slicer1.xml" ContentType="application/vnd.ms-excel.slicer+xml"')
    expect(types).toContain('PartName="/xl/slicerCaches/slicerCache1.xml" ContentType="application/vnd.ms-excel.slicerCache+xml"')

    const sheet = await parts.text('xl/worksheets/sheet1.xml')
    expect(sheet).toMatch(/<extLst><ext uri="\{3A4CF648-6AED-40f4-86FF-DC5316D8AED3\}"[^>]*><x14:slicerList[^>]*><x14:slicer r:id="rId\d+"\/><\/x14:slicerList><\/ext><\/extLst><\/worksheet>/)
    const drawing = await parts.text('xl/drawings/drawing1.xml')
    expect(drawing.match(/<sle:slicer [^>]*name="(Region|Product)"\/>/g)).toHaveLength(2)
    expect(drawing).toContain('Requires="sle15"')
    expect(drawing).toContain('This shape represents a table slicer.')

    // The selection is the table's AutoFilter, with the other rows hidden.
    const table = await parts.text('xl/tables/table1.xml')
    expect(table).toContain('<autoFilter ref="A1:G49"><filterColumn colId="2"><filters><filter val="East"/></filters></filterColumn></autoFilter>')
    const data = await parts.text('xl/worksheets/sheet2.xml')
    const hidden = [...data.matchAll(/<row r="(\d+)"[^>]*hidden="1"/g)].map((m) => Number(m[1]))
    expect(hidden).toHaveLength(36)
    expect(hidden).not.toContain(2)

    // Pivot-bound slicers and timelines stay in the app, and the report says so.
    const lines = report.items.map((item) => item.message)
    expect(lines.some((line) => /filters a pivot table; pivots are exported as values, so the slicer stays in this app only/.test(line))).toBe(true)
    expect(lines.some((line) => /Timeline "Date" .* stays in this app only/.test(line))).toBe(true)
    expect(lines).toContain('2 table slicer(s) were exported as Excel slicers')
  })

  it('imports them back as slicers that filter their table, with the selection applied', async () => {
    const bytes = await exportWorkbook(workbook())
    const book = await importBytes('dashboard.xlsx', bytes)
    const drawings = book.resource<Drawings>('SHEET_DRAWING_PLUGIN')!
    const dashId = book.sheet('Dashboard').id as string
    const slicers = Object.values(drawings[dashId].data).filter((d) => d.componentKey === 'sheet-data-slicer').map((d) => d.data!.slicer!)
    const tables = book.resource<Record<string, { tables: UniverTable[]; tableFilteredOutRows: number[] }>>('SHEET_TABLE_PLUGIN')!
    const dataId = book.sheet('Data').id as string
    const table = tables[dataId].tables[0]
    expect(slicers.map((s) => [s.column, s.selected, s.source])).toEqual([
      ['Region', ['East'], { kind: 'table', tableId: table.id }],
      ['Product', null, { kind: 'table', tableId: table.id }],
    ])
    expect(slicers[0].look).toMatchObject({ style: 'blue', columns: 2 })
    expect(slicers[1].look).toMatchObject({ style: 'green' })
    expect(table.filters.tableColumnFilterList?.[2]).toEqual({ filterType: 'manual', values: ['East'] })
    expect(tables[dataId].tableFilteredOutRows).toHaveLength(36)
    // Rows hidden by the slicer are filtered, not hidden by hand.
    expect(Object.values(book.sheet('Data').rowData ?? {}).some((row) => row?.hd)).toBe(false)
    const messages = book.report.items.map((item) => item.message)
    expect(messages.some((line) => /Slicers or timelines/.test(line))).toBe(false)
    expect(messages).toContain('Excel table slicers were imported as slicers that filter their table')
  })
})
