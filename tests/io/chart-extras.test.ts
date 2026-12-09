import type { IWorkbookData } from '@univerjs/presets'
import { describe, expect, it } from 'vitest'
import { type ChartSpec, createSpec, defaultErrorBars, defaultTrendline } from '../../src/charts/model'
import type { DrawingResource } from '../../src/io/xlsx/drawings'
import { exportWorkbook, hasOpenpyxl, importBytes, openpyxl, readParts } from './helpers'

const RESOURCE = 'SHEET_DRAWING_PLUGIN'
type Book = Awaited<ReturnType<typeof importBytes>>

function specs(book: Book): ChartSpec[] {
  const resource = book.resource<DrawingResource>(RESOURCE) ?? {}
  return Object.values(resource).flatMap((entry) => entry.order.map((id) => (entry.data[id].data as { spec: ChartSpec }).spec))
}

/** A sheet with months (as dates) in A, three number columns, error amounts in E:F and a title in H1. */
function workbook(list: ChartSpec[]): IWorkbookData {
  const cellData: Record<number, Record<number, { v: string | number; t: number; s?: string }>> = {
    0: { 0: { v: 'Day', t: 1 }, 1: { v: 'Sales', t: 1 }, 2: { v: 'Cost', t: 1 }, 3: { v: 'Margin', t: 1 }, 7: { v: 'Linked title', t: 1 } },
  }
  const days = [45292, 45293, 45323, 45352, 45383, 45658]
  days.forEach((day, i) => {
    const r = i + 1
    cellData[r] = { 0: { v: day, t: 2, s: 'd' }, 1: { v: 10 + r * 3, t: 2 }, 2: { v: 5 + r, t: 2 }, 3: { v: r % 2 ? -r : r, t: 2 }, 4: { v: 1 + r / 10, t: 2 }, 5: { v: 0.5, t: 2 } }
  })
  const data: Record<string, unknown> = {}
  const order: string[] = []
  list.forEach((spec, i) => {
    data[spec.id] = { subUnitId: 's', drawingId: spec.id, drawingType: 8, componentKey: 'sheet-chart', data: { spec }, transform: { left: 400, top: 20 + i * 260, width: 420, height: 250 } }
    order.push(spec.id)
  })
  return {
    sheetOrder: ['s'],
    styles: { d: { n: { pattern: 'd mmm yyyy' } } },
    sheets: { s: { id: 's', name: 'Data', cellData } },
    resources: [{ name: RESOURCE, data: JSON.stringify({ s: { data, order } }) }],
  } as unknown as IWorkbookData
}

const range = { startRow: 0, endRow: 6, startColumn: 0, endColumn: 3 }

function lineChart(): ChartSpec {
  const spec = createSpec({ id: 'line', type: 'line', subtype: 'plain', source: { sheetId: 's', range } })
  spec.series = {
    0: {
      trendline: { ...defaultTrendline('polynomial'), order: 3, forward: 2, showEquation: true, showR2: true },
      errorBars: { y: { ...defaultErrorBars('custom'), plus: 'Data!E2:E7', minus: 'F2:F7', cap: false } },
      marker: { symbol: 'diamond', size: 9 },
      lineWidth: 4,
      dash: 'dash',
      points: { 2: { color: '#ff0000' } },
      label: { value: true, category: true, series: false, percent: false, position: 'above', format: '0.0' },
      labels: true,
    },
    1: { trendline: { ...defaultTrendline('movingAverage'), period: 3 }, errorBars: { y: { ...defaultErrorBars('stddev'), value: 2 } }, legendHidden: true },
    2: { trendline: { ...defaultTrendline('linear'), intercept: 1, name: 'Fit' }, errorBars: { y: { ...defaultErrorBars('percent'), value: 10, direction: 'plus' } } },
  }
  spec.titleRef = '=Data!H1'
  spec.axes.y = { ...spec.axes.y, displayUnits: 'thousands', majorTicks: 'out', minorTicks: 'in', minorGridlines: true, reverse: true, crossesAt: 12, labelRotation: -30 }
  spec.axes.x = { ...spec.axes.x, labelRotation: 45 }
  spec.chartArea = { fill: '#fafafa', border: '#cccccc' }
  spec.plotArea = { fill: '#f0f4ff', border: null }
  return spec
}

function columnChart(): ChartSpec {
  const spec = createSpec({ id: 'col', type: 'column', subtype: 'clustered', source: { sheetId: 's', range } })
  spec.axes.x = { ...spec.axes.x, kind: 'text' }
  spec.options = { ...spec.options, gapWidth: 80, overlap: -20 }
  spec.series = {
    0: { invertIfNegative: true, points: { 0: { color: '#6a4ce2' } }, errorBars: { y: { ...defaultErrorBars('fixed'), value: 2 } }, trendline: { ...defaultTrendline('exponential'), backward: 1 } },
    2: { invertIfNegative: true, trendline: { ...defaultTrendline('logarithmic'), showR2: true } },
  }
  return spec
}

function pieChart(): ChartSpec {
  const spec = createSpec({ id: 'pie', type: 'pie', subtype: 'pie', source: { sheetId: 's', range: { startRow: 0, endRow: 6, startColumn: 1, endColumn: 1 } } })
  spec.series = { 0: { points: { 1: { color: '#123456', explode: 25 } }, labels: true, label: { value: false, category: true, series: false, percent: true, position: 'bestFit', format: null } } }
  return spec
}

function scatterChart(): ChartSpec {
  const spec = createSpec({ id: 'xy', type: 'scatter', subtype: 'markers', source: { sheetId: 's', range: { startRow: 0, endRow: 6, startColumn: 1, endColumn: 2 } } })
  spec.series = { 0: { trendline: { ...defaultTrendline('power'), showEquation: true }, errorBars: { x: { ...defaultErrorBars('fixed'), value: 0.5 }, y: { ...defaultErrorBars('stderr') } } } }
  spec.axes.x = { ...spec.axes.x, log: true, logBase: 2 }
  return spec
}

describe('chart details in Excel files', () => {
  const list = [lineChart(), columnChart(), pieChart(), scatterChart()]

  it('writes trendlines, error bars, points, labels, markers, lines and axis extras as DrawingML', async () => {
    const bytes = await exportWorkbook(workbook(list), undefined, { chartEx: 'force' })
    const parts = await readParts(bytes)
    const [line, column, pie, scatter] = await Promise.all([1, 2, 3, 4].map((n) => parts.text(`xl/charts/chart${n}.xml`)))
    // Line: polynomial trendline with forecast and labels, custom error bars, marker, dash, point, labels, date axis.
    expect(line).toContain('<c:trendline><c:spPr>')
    expect(line).toContain('<c:trendlineType val="poly"/><c:order val="3"/><c:forward val="2"/><c:dispRSqr val="1"/><c:dispEq val="1"/>')
    expect(line).toContain('<c:errBars><c:errBarType val="both"/><c:errValType val="cust"/><c:noEndCap val="1"/><c:plus><c:numRef><c:f>Data!$E$2:$E$7</c:f></c:numRef></c:plus><c:minus><c:numRef><c:f>Data!$F$2:$F$7</c:f></c:numRef></c:minus>')
    expect(line).toContain('<c:marker><c:symbol val="diamond"/><c:size val="9"/>')
    expect(line).toContain('<a:ln w="38100" cap="rnd"><a:solidFill><a:srgbClr val="257DE0"/></a:solidFill><a:prstDash val="dash"/>')
    expect(line).toContain('<c:dPt><c:idx val="2"/>')
    expect(line).toMatch(/<c:dLbls><c:numFmt formatCode="0.0" sourceLinked="0"\/>.*<c:dLblPos val="t"\/><c:showLegendKey val="0"\/><c:showVal val="1"\/><c:showCatName val="1"\/>/)
    expect(line).toContain('<c:trendlineType val="movingAvg"/><c:period val="3"/>')
    expect(line).toContain('<c:errValType val="stdDev"/><c:noEndCap val="0"/><c:val val="2"/>')
    expect(line).toContain('<c:name>Fit</c:name>')
    expect(line).toContain('<c:intercept val="1"/>')
    expect(line).toContain('<c:errBarType val="plus"/><c:errValType val="percentage"/>')
    expect(line).toContain('<c:dateAx><c:axId val="111"/>')
    expect(line).toContain('<c:crossesAt val="12"/>')
    expect(line).toContain('<c:dispUnits><c:builtInUnit val="thousands"/><c:dispUnitsLbl/></c:dispUnits>')
    expect(line).toContain('<c:orientation val="maxMin"/>')
    expect(line).toContain('<c:majorTickMark val="out"/><c:minorTickMark val="in"/>')
    expect(line).toContain('<c:minorGridlines/>')
    expect(line).toContain('<a:bodyPr rot="-2700000" vert="horz"/>')
    expect(line).toContain('<c:legendEntry><c:idx val="1"/><c:delete val="1"/></c:legendEntry>')
    expect(line).toContain('<c:title><c:tx><c:strRef><c:f>Data!$H$1</c:f>')
    expect(line).toMatch(/<c:spPr><a:solidFill><a:srgbClr val="F0F4FF"\/><\/a:solidFill><\/c:spPr><\/c:plotArea>/)
    expect(line).toMatch(/<\/c:chart><c:spPr><a:solidFill><a:srgbClr val="FAFAFA"\/><\/a:solidFill><a:ln w="9525">/)
    // Column: gap, overlap, invert if negative, point fill, fixed bars, exponential backward forecast; text axis.
    expect(column).toContain('<c:gapWidth val="80"/><c:overlap val="-20"/>')
    expect(column).toContain('<c:invertIfNegative val="1"/>')
    expect(column).toContain('<c:dPt><c:idx val="0"/><c:invertIfNegative val="1"/><c:spPr><a:solidFill><a:srgbClr val="6A4CE2"/>')
    expect(column).toContain('<c:errValType val="fixedVal"/><c:noEndCap val="0"/><c:val val="2"/>')
    expect(column).toContain('<c:trendlineType val="exp"/><c:backward val="1"/>')
    expect(column).toContain('<c:catAx>')
    // Pie: slice colour and explosion, labels with category and percent at best fit.
    expect(pie).toContain('<c:dPt><c:idx val="1"/><c:bubble3D val="0"/><c:explosion val="25"/><c:spPr><a:solidFill><a:srgbClr val="123456"/>')
    expect(pie).toMatch(/<c:dLblPos val="bestFit"\/><c:showLegendKey val="0"\/><c:showVal val="0"\/><c:showCatName val="1"\/><c:showSerName val="0"\/><c:showPercent val="1"\/>/)
    // Scatter: X and Y error bars carry their direction; log base 2.
    expect(scatter).toContain('<c:errBars><c:errDir val="x"/>')
    expect(scatter).toContain('<c:errBars><c:errDir val="y"/><c:errBarType val="both"/><c:errValType val="stdErr"/>')
    expect(scatter).toContain('<c:logBase val="2"/>')
  })

  it('reads them back into the same settings', async () => {
    const bytes = await exportWorkbook(workbook(list), undefined, { chartEx: 'force' })
    const back = specs(await importBytes('x.xlsx', bytes))
    const [line, column, pie, scatter] = back
    const sid = line.source.sheetId
    expect(line.series[0]).toMatchObject({
      trendline: { type: 'polynomial', order: 3, forward: 2, showEquation: true, showR2: true },
      errorBars: { y: { type: 'custom', plus: 'Data!$E$2:$E$7', minus: 'Data!$F$2:$F$7', cap: false } },
      marker: { symbol: 'diamond', size: 9 },
      lineWidth: 4,
      dash: 'dash',
      points: { 2: { color: '#ff0000' } },
      label: { value: true, category: true, position: 'above', format: '0.0' },
    })
    expect(line.series[1]).toMatchObject({ trendline: { type: 'movingAverage', period: 3 }, errorBars: { y: { type: 'stddev', value: 2 } }, legendHidden: true })
    expect(line.series[2]).toMatchObject({ trendline: { type: 'linear', intercept: 1, name: 'Fit' }, errorBars: { y: { type: 'percent', value: 10, direction: 'plus' } } })
    expect(line.titleRef).toBe('=Data!$H$1')
    expect(line.axes.x.kind).toBe('date')
    expect(line.axes.x.labelRotation).toBe(45)
    expect(line.axes.y).toMatchObject({ displayUnits: 'thousands', majorTicks: 'out', minorTicks: 'in', minorGridlines: true, reverse: true, crossesAt: 12, labelRotation: -30 })
    expect(line.chartArea).toEqual({ fill: '#fafafa', border: '#cccccc' })
    expect(line.plotArea).toEqual({ fill: '#f0f4ff', border: null })
    expect(column.options).toMatchObject({ gapWidth: 80, overlap: -20 })
    expect(column.series[0]).toMatchObject({ invertIfNegative: true, points: { 0: { color: '#6a4ce2' } }, errorBars: { y: { type: 'fixed', value: 2 } }, trendline: { type: 'exponential', backward: 1 } })
    expect(column.series[2]).toMatchObject({ invertIfNegative: true, trendline: { type: 'logarithmic', showR2: true } })
    expect(pie.series[0]).toMatchObject({ points: { 1: { color: '#123456', explode: 25 } }, labels: true, label: { value: false, category: true, percent: true, position: 'bestFit' } })
    expect(scatter.series[0]).toMatchObject({ trendline: { type: 'power', showEquation: true }, errorBars: { x: { type: 'fixed', value: 0.5 }, y: { type: 'stderr' } } })
    expect(scatter.axes.x).toMatchObject({ log: true, logBase: 2 })
    expect(sid).toBeTruthy()
  })

  it.runIf(hasOpenpyxl)('produces charts openpyxl reads, trendlines and error bars included', async () => {
    const bytes = await exportWorkbook(workbook(list), undefined, { chartEx: 'force' })
    const result = openpyxl<Array<[string, string | null, string | null]>>(bytes, [
      'ws = openpyxl.load_workbook(path)["Data"]',
      'out = []',
      'for c in ws._charts:',
      '    s = c.series[0]',
      '    out.append([type(c).__name__, s.trendline.trendlineType if s.trendline else None, s.errBars.errValType if s.errBars else None])',
      'print(json.dumps(out))',
    ].join('\n'))
    expect(result).toEqual([['LineChart', 'poly', 'cust'], ['BarChart', 'exp', 'fixedVal'], ['PieChart', null, null], ['ScatterChart', 'power', 'stdErr']])
  })
})
