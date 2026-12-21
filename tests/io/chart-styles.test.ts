import type { IWorkbookData } from '@univerjs/presets'
import { describe, expect, it } from 'vitest'
import { type ChartSpec, createSpec } from '../../src/charts/model'
import { applyStyle, builtInStyle } from '../../src/charts/styles/model'
import type { DrawingResource } from '../../src/io/xlsx/drawings'
import { exportWorkbook, importBytes, readParts } from './helpers'

const RESOURCE = 'SHEET_DRAWING_PLUGIN'

function book(specs: ChartSpec[]): IWorkbookData {
  const cellData: Record<number, Record<number, { v: string | number; t: number }>> = { 0: { 0: { v: 'Item', t: 1 }, 1: { v: 'A', t: 1 }, 2: { v: 'B', t: 1 } } }
  for (let r = 1; r <= 4; r++) cellData[r] = { 0: { v: `R${r}`, t: 1 }, 1: { v: r * 10, t: 2 }, 2: { v: r * 3, t: 2 } }
  const data: Record<string, unknown> = {}
  specs.forEach((spec, i) => {
    data[spec.id] = { subUnitId: 's', drawingId: spec.id, drawingType: 8, componentKey: 'sheet-chart', data: { spec }, transform: { left: 300, top: 40 + i * 260, width: 400, height: 250 } }
  })
  return { sheetOrder: ['s'], sheets: { s: { id: 's', name: 'Data', cellData } }, resources: [{ name: RESOURCE, data: JSON.stringify({ s: { data, order: specs.map((s) => s.id) } }) }] } as unknown as IWorkbookData
}

const range = { startRow: 0, endRow: 4, startColumn: 0, endColumn: 2 }

describe('chart styles in .xlsx', () => {
  it('writes the style\'s palette, background, text and gridline colours and font, and reports what Excel cannot show', async () => {
    const terminal = builtInStyle('terminal')!
    const styled = applyStyle({ ...createSpec({ id: 'c1', type: 'line', source: { sheetId: 's', range } }), title: 'Prices' }, terminal)
    const classic = createSpec({ id: 'c2', type: 'column', source: { sheetId: 's', range } })
    const { FileReport } = await import('../../src/io/index')
    const report = new FileReport()
    const bytes = await exportWorkbook(book([styled, classic]), report)
    const parts = await readParts(bytes)
    const xml = await parts.text('xl/charts/chart1.xml')
    expect(xml).toContain('<a:srgbClr val="FF8C1A"/>')
    expect(xml).toContain('<a:srgbClr val="F2F2F2"/>')
    // Background of the chart area, title and axis text colours, the monospace font.
    expect(xml).toMatch(/<\/c:chart><c:spPr><a:solidFill><a:srgbClr val="000000"\/>/)
    expect(xml).toContain('<a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill><a:latin typeface="Consolas"/>')
    expect(xml).toContain('<c:txPr><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="1100"><a:solidFill><a:srgbClr val="B0B0B0"/>')
    expect(xml).toContain('<c:majorGridlines><c:spPr><a:ln w="9525"><a:solidFill><a:srgbClr val="262626"/></a:solidFill><a:prstDash val="dash"/>')
    // Classic charts are written as before: no colours of the app's own for text or gridlines.
    const plain = await parts.text('xl/charts/chart2.xml')
    expect(plain).not.toContain('<c:txPr>')
    expect(plain).toContain('<c:majorGridlines/>')
    expect(report.items.map((item) => item.message)).toContain('Chart "Prices": its Terminal chart style was exported as series colours, fonts and text and gridline colours')

    // On import the chart keeps its colours.
    const back = await importBytes('x.xlsx', bytes)
    const resource = back.resource<DrawingResource>(RESOURCE)!
    const specs = Object.values(resource).flatMap((entry) => entry.order.map((id) => (entry.data[id].data as { spec: ChartSpec }).spec))
    expect(specs[0].series[0]?.color?.toLowerCase()).toBe('#ff8c1a')
    expect(specs[0].chartArea.fill?.toLowerCase()).toBe('#000000')
  })
})
