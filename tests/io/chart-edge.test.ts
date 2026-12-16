import type { IWorkbookData } from '@univerjs/presets'
import { describe, expect, it } from 'vitest'
import { type ChartSpec, createSpec } from '../../src/charts/model'
import type { DrawingResource } from '../../src/io/xlsx/drawings'
import { exportWorkbook, fixtureBytes, hasOpenpyxl, importBytes, openpyxl, readParts } from './helpers'

const RESOURCE = 'SHEET_DRAWING_PLUGIN'
type Book = Awaited<ReturnType<typeof importBytes>>

function specs(book: Book): ChartSpec[] {
  const resource = book.resource<DrawingResource>(RESOURCE) ?? {}
  return Object.values(resource).flatMap((entry) => entry.order.map((id) => (entry.data[id].data as { spec: ChartSpec }).spec))
}

/** A sunburst written by hand the way Excel writes one: size dimension, Excel's 2014 chartex namespace, data labels. */
const SUNBURST = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
  + '<cx:chartSpace xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:cx="http://schemas.microsoft.com/office/drawing/2014/chartex">'
  + '<cx:chartData><cx:data id="0"><cx:strDim type="cat"><cx:f>Data!$A$2:$A$7</cx:f><cx:lvl ptCount="6"><cx:pt idx="0">Start</cx:pt><cx:pt idx="1">Sales</cx:pt><cx:pt idx="2">Costs</cx:pt><cx:pt idx="3">Tax</cx:pt><cx:pt idx="4">Other</cx:pt><cx:pt idx="5">End</cx:pt></cx:lvl></cx:strDim>'
  + '<cx:numDim type="size"><cx:f>Data!$D$2:$D$7</cx:f><cx:lvl ptCount="6" formatCode="General"><cx:pt idx="0">7</cx:pt><cx:pt idx="1">8</cx:pt><cx:pt idx="2">9</cx:pt><cx:pt idx="3">6</cx:pt><cx:pt idx="4">5</cx:pt><cx:pt idx="5">10</cx:pt></cx:lvl></cx:numDim></cx:data></cx:chartData>'
  + '<cx:chart><cx:title pos="t" align="ctr" overlay="0"><cx:tx><cx:txData><cx:v>Rings</cx:v></cx:txData></cx:tx></cx:title><cx:plotArea><cx:plotAreaRegion>'
  + '<cx:series layoutId="sunburst" uniqueId="{20000000-0000-4000-8000-000000000001}"><cx:tx><cx:txData><cx:f>Data!$D$1</cx:f><cx:v>Scores B</cx:v></cx:txData></cx:tx><cx:dataLabels pos="ctr"><cx:visibility seriesName="0" categoryName="1" value="0"/></cx:dataLabels><cx:dataId val="0"/></cx:series>'
  + '</cx:plotAreaRegion></cx:plotArea><cx:legend pos="t" align="ctr" overlay="0"/></cx:chart></cx:chartSpace>'

describe('chartEx and stock edge cases', () => {
  it('imports a hand-made sunburst', async () => {
    const JSZip = (await import('jszip')).default
    const zip = await JSZip.loadAsync(fixtureBytes('chartex.xlsx'))
    zip.file('xl/charts/chartEx6.xml', SUNBURST)
    const book = await importBytes('sunburst.xlsx', new Uint8Array(await zip.generateAsync({ type: 'uint8array' })))
    const sunburst = specs(book).find((spec) => spec.type === 'sunburst')
    expect(sunburst).toBeDefined()
    expect(sunburst).toMatchObject({ subtype: 'default', title: 'Rings' })
    expect(sunburst!.source.range).toMatchObject({ startRow: 0, endRow: 6, startColumn: 0, endColumn: 3 })
    // Only the size column (D) is drawn; B and C inside the block are hidden series.
    const drawn = [0, 1, 2].filter((i) => !sunburst!.series[String(i)]?.hidden)
    expect(drawn).toEqual([2])
    expect(book.report.items.some((i) => /Rings|sunburst/i.test(i.message) && i.severity === 'dropped')).toBe(false)
  })

  it("exports an older stock chart's volume panel as Excel's volume stock chart and reads it back", async () => {
    const cellData: Record<number, Record<number, { v: string | number; t: number }>> = { 0: { 0: { v: 'Day', t: 1 }, 1: { v: 'Open', t: 1 }, 2: { v: 'High', t: 1 }, 3: { v: 'Low', t: 1 }, 4: { v: 'Close', t: 1 }, 5: { v: 'Volume', t: 1 } } }
    for (let r = 1; r <= 5; r++) cellData[r] = { 0: { v: `D${r}`, t: 1 }, 1: { v: 10 + r, t: 2 }, 2: { v: 14 + r, t: 2 }, 3: { v: 8 + r, t: 2 }, 4: { v: 12 + r, t: 2 }, 5: { v: 1000 * r, t: 2 } }
    // A chart saved before the volume subtypes: open-high-low-close with a trailing Volume column drawn in a panel.
    const spec = createSpec({ id: 'st', type: 'stock', subtype: 'ohlc', source: { sheetId: 's', range: { startRow: 0, endRow: 5, startColumn: 0, endColumn: 5 } } })
    spec.options.volume = true
    const data = { st: { subUnitId: 's', drawingId: 'st', drawingType: 8, componentKey: 'sheet-chart', data: { spec }, transform: { left: 400, top: 20, width: 420, height: 250 } } }
    const book = { sheetOrder: ['s'], sheets: { s: { id: 's', name: 'Data', cellData } }, resources: [{ name: RESOURCE, data: JSON.stringify({ s: { data, order: ['st'] } }) }] } as unknown as IWorkbookData
    const bytes = await exportWorkbook(book)
    const xml = await (await readParts(bytes)).text('xl/charts/chart1.xml')
    expect(xml).toMatch(/<c:barChart>.*Data!\$F\$2:\$F\$6.*<\/c:barChart><c:stockChart>.*<c:axId val="333"\/><c:axId val="444"\/><\/c:stockChart>/)
    const back = specs(await importBytes('stock.xlsx', bytes))[0]
    expect(back).toMatchObject({ type: 'stock', subtype: 'ohlc', source: { range: { startColumn: 0, endColumn: 5 } } })
    expect(back.options.volume).toBe(true)
    if (hasOpenpyxl) {
      const kinds = openpyxl<string[]>(bytes, 'ws = openpyxl.load_workbook(path)["Data"]\nprint(json.dumps([type(c).__name__ for c in ws._charts]))')
      expect(kinds.length).toBe(1)
    }
  })
})
