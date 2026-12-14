import type { IWorkbookData } from '@univerjs/presets'
import { describe, expect, it } from 'vitest'
import { DATA_RESOURCE, emptyState, type PersistedState } from '../../src/data/db/persist'
import { DEFAULT_OPTIONS, type PivotDef } from '../../src/data/pivot/model'
import { FileReport } from '../../src/io/xlsx/report'
import { exportWorkbook, importBytes, readParts } from '../io/helpers'

const rows: Array<Array<string | number>> = [
  ['Region', 'Product', 'Unit Price', 'Revenue', 'Cost'],
  ['North', 'A', 50, 100, 60],
  ['North', 'B', 25, 50, 20],
  ['South', 'A', 40, 120, 70],
  ['East', 'A', 40, 40, 45],
]

function cells(table: Array<Array<string | number | null>>, top = 0, left = 0) {
  const out: Record<number, Record<number, { v: string | number; t: number }>> = {}
  table.forEach((line, r) => line.forEach((v, c) => {
    if (v === null) return
    ;(out[top + r] ??= {})[left + c] = { v, t: typeof v === 'number' ? 2 : 1 }
  }))
  return out
}

const PIVOT: PivotDef = {
  id: 'pivot-1',
  name: 'Sales by region',
  source: { kind: 'range', sheetId: 'data', range: { startRow: 0, endRow: 4, startColumn: 0, endColumn: 4 } },
  rows: [{ column: 'Region', subtotal: true }],
  columns: [{ column: 'Product' }],
  values: [
    { column: 'Revenue', aggregate: 'sum', showAs: 'none' },
    { column: 'Margin', aggregate: 'sum', showAs: 'none', calculated: true },
    { column: 'Cost', aggregate: 'average', showAs: 'pctGrand', label: 'Cost share' },
  ],
  filters: [{ column: 'Product', op: 'notIn', values: ['B'] }],
  options: { ...DEFAULT_OPTIONS },
  anchor: { sheetId: 'report', row: 2, column: 1 },
  footprint: { rows: 6, columns: 7 },
  chartArea: null,
  chartIds: [],
  calculatedFields: [
    { name: 'Margin', formula: '=Revenue - Cost' },
    { name: 'Per price', formula: "=IF('Unit Price'>0, Revenue/'Unit Price', 0)" },
  ],
  calculatedItems: [{ field: 'Region', name: 'N+S', formula: '=North + South' }],
}

function book(pivots: PivotDef[]): Partial<IWorkbookData> {
  const state: PersistedState = { ...emptyState(), pivots }
  return {
    sheetOrder: ['data', 'report'],
    sheets: {
      data: { id: 'data', name: 'Data', cellData: cells(rows) },
      report: { id: 'report', name: 'Report', cellData: cells([['Region', 'Sum of Revenue'], ['East', 40]], 2, 1) },
    },
    resources: [{ name: DATA_RESOURCE, data: JSON.stringify(state) }],
  }
}

describe('pivot tables in .xlsx', () => {
  it('exports a range pivot as an Excel PivotTable with calculated fields and items', async () => {
    const report = new FileReport()
    const bytes = await exportWorkbook(book([PIVOT]), report)
    const parts = await readParts(bytes)
    expect(parts.paths).toEqual(expect.arrayContaining(['xl/pivotCache/pivotCacheDefinition1.xml', 'xl/pivotCache/pivotCacheRecords1.xml', 'xl/pivotTables/pivotTable1.xml']))
    const cache = await parts.text('xl/pivotCache/pivotCacheDefinition1.xml')
    expect(cache).toContain('refreshOnLoad="1"')
    expect(cache).toContain('<worksheetSource ref="A1:E5" sheet="Data"/>')
    expect(cache).toContain('<cacheField name="Margin" numFmtId="0" formula="Revenue - Cost" databaseField="0"/>')
    expect(cache).toContain(`formula="IF('Unit Price'&gt;0, Revenue/'Unit Price', 0)"`)
    // Region's items: East, North, South as in the data, then the calculated item, which the calculatedItem points at (x=3).
    expect(cache).toMatch(/<cacheField name="Region" numFmtId="0"><sharedItems count="4"><s v="North"\/><s v="South"\/><s v="East"\/><s v="N\+S"\/><\/sharedItems><\/cacheField>/)
    expect(cache).toContain('<calculatedItems count="1"><calculatedItem formula="North + South"><pivotArea cacheIndex="1" outline="0" fieldPosition="0"><references count="1"><reference field="0" count="1"><x v="3"/></reference></references></pivotArea></calculatedItem></calculatedItems>')
    expect(cache).toMatch(/<cacheField name="Revenue" numFmtId="0"><sharedItems containsSemiMixedTypes="0" containsString="0" containsNumber="1" containsInteger="1" minValue="40" maxValue="120"\/>/)

    const table = await parts.text('xl/pivotTables/pivotTable1.xml')
    expect(table).toContain('name="Sales by region" cacheId="1"')
    expect(table).toContain('<location ref="B3:H8" firstHeaderRow="1" firstDataRow="2" firstDataCol="1"/>')
    expect(table).toContain('<item f="1" x="3"/>')
    // Product B is filtered out: hidden item.
    expect(table).toContain('<pivotField axis="axisCol" showAll="0"><items count="3"><item x="0"/><item h="1" x="1"/><item t="default"/></items></pivotField>')
    expect(table).toContain('<rowFields count="1"><field x="0"/></rowFields>')
    expect(table).toContain('<colFields count="2"><field x="1"/><field x="-2"/></colFields>')
    expect(table).toContain('<dataField name="Sum of Margin" fld="5" baseField="0" baseItem="0"/>')
    expect(table).toContain('<dataField name="Cost share" fld="4" subtotal="average" showDataAs="percentOfTotal" baseField="0" baseItem="0"/>')

    const workbook = await parts.text('xl/workbook.xml')
    expect(workbook).toMatch(/<pivotCaches><pivotCache cacheId="1" r:id="rId\d+"\/><\/pivotCaches>/)
    const types = await parts.text('[Content_Types].xml')
    expect(types).toContain('/xl/pivotTables/pivotTable1.xml')
    expect(await parts.text('xl/worksheets/_rels/sheet2.xml.rels')).toContain('../pivotTables/pivotTable1.xml')
    expect(await parts.text('xl/pivotTables/_rels/pivotTable1.xml.rels')).toContain('../pivotCache/pivotCacheDefinition1.xml')
    expect(report.items.map((item) => item.message).join('\n')).toMatch(/exported as an Excel PivotTable over Data!A1:E5 with 2 calculated field\(s\) and 1 calculated item\(s\)/)
  })

  it('round-trips the definition: fields, values, filters, calculated fields and items', async () => {
    const bytes = await exportWorkbook(book([PIVOT]))
    const again = await importBytes('again.xlsx', bytes)
    const state = again.resource<PersistedState>(DATA_RESOURCE)!
    expect(state.pivots).toHaveLength(1)
    const [def] = state.pivots
    const sheetIds = Object.fromEntries(Object.values(again.workbook.sheets!).map((sheet) => [sheet!.name, sheet!.id]))
    expect(def).toMatchObject({
      name: 'Sales by region',
      source: { kind: 'range', sheetId: sheetIds.Data, range: PIVOT.source.kind === 'range' ? PIVOT.source.range : null },
      rows: [{ column: 'Region', subtotal: true }],
      columns: [{ column: 'Product', subtotal: true }],
      values: [
        { column: 'Revenue', aggregate: 'sum', showAs: 'none' },
        { column: 'Margin', aggregate: 'sum', showAs: 'none', calculated: true },
        { column: 'Cost', aggregate: 'average', showAs: 'pctGrand', label: 'Cost share' },
      ],
      filters: [{ column: 'Product', op: 'notIn', values: ['B'] }],
      anchor: { sheetId: sheetIds.Report, row: 2, column: 1 },
      footprint: { rows: 6, columns: 7 },
      calculatedFields: [
        { name: 'Margin', formula: '=Revenue - Cost' },
        { name: 'Per price', formula: "=IF('Unit Price'>0, Revenue/'Unit Price', 0)" },
      ],
      calculatedItems: [{ field: 'Region', name: 'N+S', formula: '=North + South' }],
    })
    expect(again.report.items.map((item) => item.message).join('\n')).toMatch(/imported as a live pivot table with 2 calculated field\(s\) and 1 calculated item\(s\)/)
  })

  it('keeps data-table pivots as values, with a report line', async () => {
    const report = new FileReport()
    const bytes = await exportWorkbook(book([{ ...PIVOT, source: { kind: 'table', tableId: 't1' } }]), report)
    const parts = await readParts(bytes)
    expect(parts.paths.some((name) => name.includes('pivot'))).toBe(false)
    expect(report.items.map((item) => item.message).join('\n')).toMatch(/reads a data table.*exported as its values/)
  })

  it('reports what Excel does not receive', async () => {
    const report = new FileReport()
    await exportWorkbook(book([{ ...PIVOT, rows: [{ column: 'Region', top: { count: 2, value: 0 } }], values: [{ column: 'Product', aggregate: 'countDistinct' }] }]), report)
    const text = report.items.map((item) => item.message).join('\n')
    expect(text).toMatch(/Excel does not receive the Top 2 filter on Region, "Count distinct of Product" \(Count distinct is not an Excel summary function; written as Count\)/)
  })

  it('imports calculated fields it cannot compute as a report line, not a broken pivot', async () => {
    const bytes = await exportWorkbook(book([{ ...PIVOT, calculatedFields: [{ name: 'Margin', formula: '=Revenue - Cost' }] }]))
    // Replace the formula with one that uses a function this app does not have.
    const JSZip = (await import('jszip')).default
    const zip = await JSZip.loadAsync(bytes)
    const path = 'xl/pivotCache/pivotCacheDefinition1.xml'
    zip.file(path, (await zip.file(path)!.async('string')).replace('formula="Revenue - Cost"', 'formula="SUM(Revenue)"'))
    const again = await importBytes('odd.xlsx', await zip.generateAsync({ type: 'uint8array' }))
    const [def] = again.resource<PersistedState>(DATA_RESOURCE)!.pivots
    expect(def.calculatedFields).toBeUndefined()
    expect(def.values.map((value) => value.column)).toEqual(['Revenue', 'Cost'])
    expect(again.report.items.map((item) => item.message).join('\n')).toMatch(/left out calculated field Margin \(SUM is not a function/)
  })
})
