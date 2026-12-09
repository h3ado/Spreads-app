import type { IWorkbookData } from '@univerjs/presets'
import { describe, expect, it } from 'vitest'
import { type ChartSpec, createSpec, defaultDataTable } from '../../src/charts/model'
import type { DrawingResource } from '../../src/io/xlsx/drawings'
import { exportWorkbook, importBytes, readParts } from './helpers'

const RESOURCE = 'SHEET_DRAWING_PLUGIN'
const range = { startRow: 0, endRow: 4, startColumn: 0, endColumn: 2 }

function workbook(list: ChartSpec[]): IWorkbookData {
  const rows = [['Region', 'Q1', 'Q2'], ['North', 12, 15], ['South', 9, 11], ['East', 14, 13], ['West', 7, 9]]
  const cellData = Object.fromEntries(rows.map((row, r) => [r, Object.fromEntries(row.map((v, c) => [c, { v, t: typeof v === 'number' ? 2 : 1 }]))]))
  const data: Record<string, unknown> = {}
  list.forEach((spec, i) => {
    data[spec.id] = { subUnitId: 's', drawingId: spec.id, drawingType: 8, componentKey: 'sheet-chart', data: { spec }, transform: { left: 300, top: 20 + i * 260, width: 420, height: 250 } }
  })
  return {
    sheetOrder: ['s'],
    sheets: { s: { id: 's', name: 'Data', cellData } },
    resources: [{ name: RESOURCE, data: JSON.stringify({ s: { data, order: list.map((s) => s.id) } }) }],
  } as unknown as IWorkbookData
}

function chart(id: string, type: ChartSpec['type'], table: Partial<ChartSpec['dataTable']>): ChartSpec {
  const spec = createSpec({ id, type, source: { sheetId: 's', range } })
  spec.dataTable = { ...defaultDataTable(), ...table }
  return spec
}

describe('chart data table in Excel files', () => {
  const list = [
    chart('a', 'column', { show: true }),
    chart('b', 'line', { show: true, verticalBorders: false, outline: false, showLegendKeys: false }),
    chart('c', 'column', { show: false }),
  ]

  it('writes c:dTable after the axes, before the plot area spPr', async () => {
    const parts = await readParts(await exportWorkbook(workbook(list)))
    const [a, b, c] = await Promise.all([1, 2, 3].map((n) => parts.text(`xl/charts/chart${n}.xml`)))
    expect(a).toContain('<c:dTable><c:showHorzBorder val="1"/><c:showVertBorder val="1"/><c:showOutline val="1"/><c:showKeys val="1"/></c:dTable>')
    expect(a).toMatch(/<\/c:valAx><c:dTable>.*<\/c:dTable>(<c:spPr>.*)?<\/c:plotArea>/)
    // With legend keys the table stands in for the legend.
    expect(a).not.toContain('<c:legend>')
    expect(b).toContain('<c:dTable><c:showHorzBorder val="1"/><c:showVertBorder val="0"/><c:showOutline val="0"/><c:showKeys val="0"/></c:dTable>')
    expect(b).toContain('<c:legend>')
    expect(c).not.toContain('dTable')
  })

  it('keeps schema order with a plot-area fill', async () => {
    const spec = chart('f', 'area', { show: true })
    spec.plotArea = { fill: '#f0f4ff', border: null }
    const parts = await readParts(await exportWorkbook(workbook([spec])))
    const xml = await parts.text('xl/charts/chart1.xml')
    const at = (s: string) => xml.indexOf(s)
    expect(at('<c:dTable>')).toBeGreaterThan(at('</c:valAx>'))
    expect(at('</c:dTable>')).toBeLessThan(at('<c:spPr><a:solidFill><a:srgbClr val="F0F4FF"/>'))
    expect(at('<c:spPr><a:solidFill><a:srgbClr val="F0F4FF"/>')).toBeLessThan(at('</c:plotArea>'))
  })

  it('reads the data table back', async () => {
    const book = await importBytes('x.xlsx', await exportWorkbook(workbook(list)))
    const resource = book.resource<DrawingResource>(RESOURCE) ?? {}
    const back = Object.values(resource).flatMap((entry) => entry.order.map((id) => (entry.data[id].data as { spec: ChartSpec }).spec))
    expect(back.map((s) => s.dataTable)).toEqual(list.map((s) => s.dataTable))
  })
})
