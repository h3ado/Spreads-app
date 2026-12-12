/**
 * Horizontal bar charts list the first category at the top in the app; Excel draws the first at
 * the bottom unless "Categories in reverse order" is on. Export turns that on (with the value axis
 * crossing at the maximum category, so it stays at the bottom); import reads it back as the app's
 * normal order, and an Excel chart in Excel's normal order as the app's reversed one.
 */
import type { IWorkbookData } from '@univerjs/presets'
import { describe, expect, it } from 'vitest'
import { type ChartSpec, createSpec } from '../../src/charts/model'
import type { DrawingResource } from '../../src/io/xlsx/drawings'
import { reportChartSpec } from '../../src/risk/charts'
import { tornadoReport } from '../../src/risk/reports'
import { exportWorkbook, importBytes, readParts } from './helpers'
import JSZip from 'jszip'

const RESOURCE = 'SHEET_DRAWING_PLUGIN'
type Book = Awaited<ReturnType<typeof importBytes>>

function specs(book: Book): ChartSpec[] {
  const resource = book.resource<DrawingResource>(RESOURCE) ?? {}
  return Object.values(resource).flatMap((entry) => entry.order.map((id) => (entry.data[id].data as { spec: ChartSpec }).spec))
}

function workbook(cellData: Record<number, Record<number, { v: string | number; t: number }>>, list: ChartSpec[]): IWorkbookData {
  const data: Record<string, unknown> = {}
  const order: string[] = []
  list.forEach((spec, i) => {
    data[spec.id] = { subUnitId: 's', drawingId: spec.id, drawingType: 8, componentKey: 'sheet-chart', data: { spec }, transform: { left: 400, top: 20 + i * 260, width: 420, height: 250 } }
    order.push(spec.id)
  })
  return {
    sheetOrder: ['s'],
    sheets: { s: { id: 's', name: 'Data', cellData } },
    resources: [{ name: RESOURCE, data: JSON.stringify({ s: { data, order } }) }],
  } as unknown as IWorkbookData
}

const letters = { 0: { 0: { v: 'Item', t: 1 }, 1: { v: 'Value', t: 1 } }, ...Object.fromEntries(['A', 'B', 'C', 'D', 'E'].map((c, i) => [i + 1, { 0: { v: c, t: 1 }, 1: { v: (i + 1) * 10, t: 2 } }])) }
const range = { startRow: 0, endRow: 5, startColumn: 0, endColumn: 1 }
const bar = (id: string, reverse = false): ChartSpec => {
  const spec = createSpec({ id, type: 'bar', source: { sheetId: 's', range } })
  return { ...spec, headers: true, categories: true, axes: { ...spec.axes, x: { ...spec.axes.x, reverse } } }
}
const catAx = (xml: string) => /<c:catAx>.*?<\/c:catAx>/.exec(xml)![0]
const valAx = (xml: string) => /<c:valAx>.*?<\/c:valAx>/.exec(xml)![0]

describe('bar chart category order in .xlsx', () => {
  it('writes the app order as Excel\'s reversed category axis, value axis at the bottom', async () => {
    const column = { ...createSpec({ id: 'col', type: 'column', source: { sheetId: 's', range } }), headers: true, categories: true }
    const bytes = await exportWorkbook(workbook(letters, [bar('normal'), bar('flipped', true), column]))
    const parts = await readParts(bytes)
    const normal = await parts.text('xl/charts/chart1.xml')
    expect(normal).toContain('<c:barDir val="bar"/>')
    expect(catAx(normal)).toContain('<c:orientation val="maxMin"/>')
    expect(valAx(normal)).toContain('<c:crosses val="max"/>')
    expect(valAx(normal)).toContain('<c:axPos val="b"/>')
    const flipped = await parts.text('xl/charts/chart2.xml')
    expect(catAx(flipped)).toContain('<c:orientation val="minMax"/>')
    expect(valAx(flipped)).toContain('<c:crosses val="autoZero"/>')
    const columns = await parts.text('xl/charts/chart3.xml')
    expect(catAx(columns)).toContain('<c:orientation val="minMax"/>')
    expect(valAx(columns)).toContain('<c:crosses val="autoZero"/>')

    const again = specs(await importBytes('bars.xlsx', bytes))
    expect(again.map((s) => [s.type, s.axes.x.reverse])).toEqual([['bar', false], ['bar', true], ['column', false]])
  })

  it('reads a bar chart in Excel\'s own order as the app\'s reversed one', async () => {
    const bytes = await exportWorkbook(workbook(letters, [bar('normal')]))
    const zip = await JSZip.loadAsync(bytes)
    const xml = await zip.file('xl/charts/chart1.xml')!.async('string')
    // As Excel writes a bar chart by default: first category at the bottom.
    zip.file('xl/charts/chart1.xml', xml.replace('<c:orientation val="maxMin"/>', '<c:orientation val="minMax"/>').replace('<c:crosses val="max"/>', '<c:crosses val="autoZero"/>'))
    const book = await importBytes('excel.xlsx', new Uint8Array(await zip.generateAsync({ type: 'uint8array' })))
    expect(specs(book)[0].axes.x.reverse).toBe(true)
  })

  it('writes the tornado with the largest swing on top', async () => {
    const rows = [
      { label: 'Growth', base: 0.05, low: 0.03, high: 0.07, outputLow: 80, outputHigh: 130, swing: 50 },
      { label: 'Margin', base: 0.2, low: 0.18, high: 0.22, outputLow: 95, outputHigh: 115, swing: 20 },
      { label: 'Tax', base: 0.25, low: 0.2, high: 0.3, outputLow: 104, outputHigh: 98, swing: 6 },
    ]
    const report = tornadoReport({ outputLabel: 'NPV', base: 100, rows })
    const chart = report.charts.find((c) => c.type === 'bar')!
    const cellData: Record<number, Record<number, { v: string | number; t: number }>> = {}
    for (const [r, line] of report.grid.cells) {
      for (const [c, cell] of line) {
        if (typeof cell.value === 'number' || typeof cell.value === 'string') (cellData[r] ??= {})[c] = { v: cell.value, t: typeof cell.value === 'number' ? 2 : 1 }
      }
    }
    const bytes = await exportWorkbook(workbook(cellData, [reportChartSpec(chart, 's', 'tornado')]))
    const xml = await (await readParts(bytes)).text('xl/charts/chart1.xml')
    expect(catAx(xml)).toContain('<c:orientation val="maxMin"/>')
    expect(xml).toContain('<c:overlap val="100"/>')
    // The categories are read top to bottom from the sheet, largest swing first.
    const firstCategory = cellData[chart.range.startRow + 1][chart.range.startColumn].v
    expect(firstCategory).toBe('Growth')
    expect(xml).toMatch(/<c:cat><c:strRef><c:f>Data!\$[A-Z]+\$\d+:\$[A-Z]+\$\d+<\/c:f>/)
  })
})
