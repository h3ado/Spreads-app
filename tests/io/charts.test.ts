import type { IWorkbookData } from '@univerjs/presets'
import { describe, expect, it } from 'vitest'
import { type ChartSpec, createSpec } from '../../src/charts/model'
import type { DrawingResource } from '../../src/io/xlsx/drawings'
import { exportWorkbook, hasOpenpyxl, importBytes, importFixture, openpyxl, readParts, roundTrip } from './helpers'

type Book = Awaited<ReturnType<typeof importFixture>>
const RESOURCE = 'SHEET_DRAWING_PLUGIN'

function specs(book: Book): ChartSpec[] {
  const resource = book.resource<DrawingResource>(RESOURCE) ?? {}
  return Object.values(resource).flatMap((entry) => entry.order.map((id) => (entry.data[id].data as { spec: ChartSpec }).spec))
}

/** What should survive a round trip: everything but generated ids. */
const comparable = (list: ChartSpec[]) => list.map(({ id: _id, ...rest }) => rest)

describe('chart import (classic charts)', () => {
  it('maps every family with its data block, titles, legend and labels', async () => {
    const book = await importFixture('charts.xlsx')
    const list = specs(book)
    expect(list.map((s) => `${s.type}/${s.subtype}`)).toEqual([
      'column/clustered', 'bar/percent', 'line/smooth', 'pie/pie', 'pie/doughnut', 'scatter/markers', 'area/stacked', 'radar/filled', 'bubble/default', 'combo/default', 'stock/ohlc',
    ])
    const model = book.sheet('Model').id
    const [column, bar, line, pie, doughnut, scatter, , , bubble, combo, stock] = list
    expect(column).toMatchObject({
      source: { sheetId: model, range: { startRow: 0, endRow: 6, startColumn: 0, endColumn: 2 } },
      orientation: 'columns', headers: true, categories: true, title: 'Revenue', legend: { show: true, position: 'top' }, dataLabels: true,
      axes: { x: { title: 'Month' }, y: { title: 'EUR k', gridlines: true } },
    })
    expect(bar.title).toBe('Mix')
    expect(line.series).toEqual({ 0: { color: '#FF0000' } })
    // Pie of column C only: B sits inside the block and is hidden.
    expect(pie.series).toEqual({ 0: { hidden: true } })
    expect(doughnut.options.holeSize).toBe(60)
    expect(scatter.source.range).toEqual({ startRow: 0, endRow: 6, startColumn: 1, endColumn: 2 })
    expect(bubble).toMatchObject({ headers: false, categories: true, series: { 0: { name: 'Bubbles' } } })
    expect(combo.series).toEqual({ 0: { kind: 'column' }, 1: { hidden: true }, 2: { kind: 'line', secondary: true } })
    expect(combo.axes.y2.title).toBe('Margin')
    expect(stock.source).toMatchObject({ sheetId: book.sheet('Stock').id, range: { startRow: 0, endRow: 4, startColumn: 0, endColumn: 4 } })
  })

  it('places charts where Excel anchored them', async () => {
    const book = await importFixture('charts.xlsx')
    const entry = book.resource<DrawingResource>(RESOURCE)![book.sheet('Model').id as string]
    const first = entry.data[entry.order[0]]
    expect(first).toMatchObject({ drawingType: 8, componentKey: 'sheet-chart', axisAlignSheetTransform: { from: { column: 5, row: 1 } } })
  })
})

describe('chart import (Office 2016 charts)', () => {
  it('reads waterfall, funnel, histogram, Pareto, box & whisker and treemap', async () => {
    const book = await importFixture('chartex.xlsx')
    const list = specs(book)
    expect(list.map((s) => `${s.type}/${s.subtype}`)).toEqual(['waterfall/default', 'funnel/default', 'histogram/histogram', 'histogram/pareto', 'boxplot/default', 'treemap/default'])
    const [waterfall, funnel, histogram, pareto, box, treemap] = list
    expect(waterfall).toMatchObject({ title: 'Bridge', headers: true, categories: true, options: { totals: [5] }, dataLabels: true, source: { range: { startRow: 0, endRow: 6, startColumn: 0, endColumn: 1 } } })
    expect(funnel.source.range).toEqual({ startRow: 0, endRow: 6, startColumn: 0, endColumn: 2 })
    expect(funnel.series).toEqual({ 0: { hidden: true } })
    expect(histogram).toMatchObject({ categories: false, options: { binRule: 'count', binCount: 3 }, source: { range: { startColumn: 2, endColumn: 2 } } })
    expect(pareto.series).toEqual({ 0: { hidden: true }, 1: { hidden: true } })
    expect(box).toMatchObject({ options: { quartiles: 'inclusive', outliers: true }, legend: { show: true, position: 'bottom' }, source: { range: { startColumn: 2, endColumn: 3 } } })
    expect(treemap.title).toBe('Blocks')
  })
})

describe('chart export', () => {
  it('writes live charts that read back to the same specs', async () => {
    for (const name of ['charts.xlsx', 'chartex.xlsx']) {
      const first = await importFixture(name)
      const second = await roundTrip(first, { chartEx: 'force' })
      expect(comparable(specs(second))).toEqual(comparable(specs(first)))
    }
  })

  it('references the sheet ranges in classic and chartEx parts', async () => {
    const second = await roundTrip(await importFixture('charts.xlsx'))
    const parts = await readParts(second.bytes)
    const chart1 = await parts.text('xl/charts/chart1.xml')
    expect(chart1).toContain('<c:barDir val="col"/><c:grouping val="clustered"/>')
    expect(chart1).toContain('<c:f>Model!$B$2:$B$7</c:f>')
    expect(chart1).toContain('<c:f>Model!$A$2:$A$7</c:f>')
    expect(chart1).toContain('<c:f>Model!$B$1</c:f>')
    const ex = await roundTrip(await importFixture('chartex.xlsx'), { chartEx: 'force' })
    const exParts = await readParts(ex.bytes)
    const waterfall = await exParts.text('xl/charts/chartEx1.xml')
    expect(waterfall).toContain('layoutId="waterfall"')
    expect(waterfall).toContain('<cx:subtotals><cx:idx val="5"/></cx:subtotals>')
    // Funnel too must require cx1: Excel 16.115 drew it only that way (cx2 and cx4 showed the fallback text).
    const exDrawing = await exParts.text('xl/drawings/drawing1.xml')
    expect(exDrawing.match(/<mc:Choice [^>]*>/g)).toEqual(Array(6).fill('<mc:Choice xmlns:cx1="http://schemas.microsoft.com/office/drawing/2015/9/8/chartex" Requires="cx1">'))
  })

  it('exports app-made charts of every Excel family and reports the ones Excel has no type for', async () => {
    const cellData: Record<number, Record<number, { v: string | number; t: number }>> = { 0: { 0: { v: 'Item', t: 1 }, 1: { v: 'A', t: 1 }, 2: { v: 'B', t: 1 }, 3: { v: 'C', t: 1 }, 4: { v: 'D', t: 1 } } }
    for (let r = 1; r <= 5; r++) cellData[r] = { 0: { v: `R${r}`, t: 1 }, 1: { v: r * 10, t: 2 }, 2: { v: r * 3 + 1, t: 2 }, 3: { v: 20 - r, t: 2 }, 4: { v: r * 2, t: 2 } }
    const range = { startRow: 0, endRow: 5, startColumn: 0, endColumn: 4 }
    const types: Array<[ChartSpec['type'], string]> = [
      ['column', 'stacked'], ['bar', 'clustered'], ['line', 'markers'], ['area', 'percent'], ['pie', 'doughnut'], ['scatter', 'lines'], ['bubble', 'default'],
      ['radar', 'line'], ['stock', 'ohlc'], ['combo', 'default'], ['waterfall', 'default'], ['funnel', 'default'], ['treemap', 'default'], ['sunburst', 'default'],
      ['histogram', 'pareto'], ['boxplot', 'default'], ['heatmap', 'default'], ['gauge', 'default'],
    ]
    const data: Record<string, unknown> = {}
    const order: string[] = []
    types.forEach(([type, subtype], i) => {
      const id = `c${i}`
      const spec = createSpec({ id, type, subtype, source: { sheetId: 's', range } })
      if (type === 'combo') spec.series = { 1: { kind: 'line', secondary: true } }
      data[id] = { subUnitId: 's', drawingId: id, drawingType: 8, componentKey: 'sheet-chart', data: { spec }, transform: { left: 300, top: 40 + i * 20, width: 400, height: 250 } }
      order.push(id)
    })
    const workbook = { sheetOrder: ['s'], sheets: { s: { id: 's', name: 'Data', cellData } }, resources: [{ name: RESOURCE, data: JSON.stringify({ s: { data, order } }) }] } as unknown as IWorkbookData
    const { FileReport } = await import('../../src/io/index')
    const report = new FileReport()
    const bytes = await exportWorkbook(workbook, report, { chartEx: 'force' })
    const parts = await readParts(bytes)
    expect(parts.paths.filter((p) => /^xl\/charts\/chart\d+\.xml$/.test(p))).toHaveLength(10)
    expect(parts.paths.filter((p) => /^xl\/charts\/chartEx\d+\.xml$/.test(p))).toHaveLength(6)
    expect(report.items.filter((item) => item.severity === 'dropped').map((item) => item.message)).toEqual([
      'Chart "heatmap chart" on Data: Excel has no heatmap chart; it was left out (its data is in the cells)',
      'Chart "gauge chart" on Data: Excel has no gauge chart; it was left out (its data is in the cells)',
    ])
    const back = await importBytes('x.xlsx', bytes)
    expect(specs(back).map((s) => `${s.type}/${s.subtype}`)).toEqual(types.slice(0, 16).map(([t, s]) => `${t}/${s}`))
    if (hasOpenpyxl) {
      const result = openpyxl<string[]>(bytes, 'ws = openpyxl.load_workbook(path)["Data"]\nprint(json.dumps([type(c).__name__ for c in ws._charts]))')
      expect(result).toEqual(['BarChart', 'BarChart', 'LineChart', 'AreaChart', 'DoughnutChart', 'ScatterChart', 'BubbleChart', 'RadarChart', 'StockChart', 'BarChart'])
    }
  })

  // Found in real Excel 16.115: chartEx parts without the style/colour parts (and with the
  // fallback shape repeating the frame's id) made Excel repair the file and drop every chart.
  // This is the packaging of the variant Excel opened cleanly (v11 in scripts/xlsx-chartex-variants.mjs).
  it('packages chartEx charts as Excel needs them: style and colour parts, unique shape ids, print settings', async () => {
    const second = await roundTrip(await importFixture('chartex.xlsx'))
    const parts = await readParts(second.bytes)
    const charts = parts.paths.filter((p) => /^xl\/charts\/chartEx\d+\.xml$/.test(p))
    expect(charts).toHaveLength(6)
    const types = await parts.text('[Content_Types].xml')
    for (const chart of charts) {
      const rels = await parts.text(chart.replace('charts/', 'charts/_rels/') + '.rels')
      expect(rels).toContain('Type="http://schemas.microsoft.com/office/2011/relationships/chartStyle"')
      expect(rels).toContain('Type="http://schemas.microsoft.com/office/2011/relationships/chartColorStyle"')
      const body = await parts.text(chart)
      expect(body).toMatch(/<\/cx:chart><cx:spPr>.*<\/cx:spPr><cx:printSettings>/)
    }
    expect(types.match(/ContentType="application\/vnd\.ms-office\.chartstyle\+xml"/g)).toHaveLength(6)
    expect(types.match(/ContentType="application\/vnd\.ms-office\.chartcolorstyle\+xml"/g)).toHaveLength(6)
    const drawing = await parts.text('xl/drawings/drawing1.xml')
    const ids = [...drawing.matchAll(/<xdr:cNvPr id="(\d+)"/g)].map((m) => m[1])
    expect(ids).toHaveLength(12)
    expect(new Set(ids).size).toBe(ids.length)
    expect(drawing).toContain('<xdr:cNvPr id="3" name=""/>')
    expect(drawing).toContain('a16:creationId')
    expect(drawing).toMatch(/^<\?xml[^>]*>\s*<xdr:wsDr [^>]*xmlns:mc=/)
    // Waterfall bars coloured by kind, the other single-colour types by their series colour.
    const waterfall = await parts.text('xl/charts/chartEx1.xml')
    expect(waterfall).toContain('<cx:dataPt idx="0"><cx:spPr><a:solidFill><a:srgbClr val=')
    expect(await parts.text('xl/charts/chartEx2.xml')).toMatch(/<\/cx:tx><cx:spPr><a:solidFill><a:srgbClr val="[0-9A-F]{6}"\/>/)
    const style = await parts.text('xl/charts/style1.xml')
    expect(style).toContain('<cs:dataPoint><cs:lnRef idx="0"/><cs:fillRef idx="0"><cs:styleClr val="auto"/></cs:fillRef>')
  })

  it('exports Office 2016 chart types as classic stand-ins when asked, never as chartEx parts', async () => {
    const first = await importFixture('chartex.xlsx')
    const second = await roundTrip(first, { chartEx: 'classic' })
    const parts = await readParts(second.bytes)
    expect(parts.paths.some((p) => p.includes('chartEx'))).toBe(false)
    expect(parts.paths.filter((p) => /^xl\/charts\/chart\d+\.xml$/.test(p))).toHaveLength(6)
    const drawing = await parts.text('xl/drawings/drawing1.xml')
    expect(drawing).not.toContain('AlternateContent')
    // Funnel and treemap come back as live bar charts; the stand-ins with computed values
    // (waterfall, histogram, Pareto, box) hold literals, which the importer reports and leaves out.
    expect(specs(second).map((s) => `${s.type}/${s.subtype}`)).toEqual(['bar/clustered', 'bar/clustered'])
    expect(second.report.items.filter((item) => item.severity === 'dropped' && item.part === 'Charts')).toHaveLength(4)
    const waterfall = await parts.text('xl/charts/chart1.xml')
    expect(waterfall).toContain('<c:grouping val="stacked"/>')
    expect(waterfall).toContain('<c:tx><c:v>Base</c:v></c:tx><c:spPr><a:noFill/>')
    // Funnel keeps live references.
    expect(await parts.text('xl/charts/chart2.xml')).toContain('<c:f>Data!$C$2:$C$7</c:f>')
    expect(second.exportReport.items.filter((item) => item.part === 'Charts').map((item) => item.message).join('\n')).toMatch(/exported as a classic chart|exported as a bar chart/)
    if (hasOpenpyxl) {
      const result = openpyxl<string[]>(second.bytes, 'ws = openpyxl.load_workbook(path)["Data"]\nprint(json.dumps([type(c).__name__ for c in ws._charts]))')
      expect(result).toEqual(['BarChart', 'BarChart', 'BarChart', 'BarChart', 'StockChart', 'BarChart'])
    }
  })
})
