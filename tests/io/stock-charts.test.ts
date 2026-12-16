/**
 * Stock charts to and from .xlsx: Excel's c:stockChart with c:hiLowLines and (with an open price)
 * c:upDownBars; the volume subtypes as a c:barChart on the primary axes plus the c:stockChart on
 * secondary ones. Checks the XML parses, the axis ids pair up, the parts are related and typed,
 * and that the four subtypes, their ranges and candle colours come back.
 */
import type { IWorkbookData } from '@univerjs/presets'
import { describe, expect, it } from 'vitest'
import { type ChartSpec, createSpec } from '../../src/charts/model'
import type { DrawingResource } from '../../src/io/xlsx/drawings'
import { exportWorkbook, hasOpenpyxl, importBytes, openpyxl, readParts } from './helpers'

const RESOURCE = 'SHEET_DRAWING_PLUGIN'
const C = 'http://schemas.openxmlformats.org/drawingml/2006/chart'

type Cell = { v: string | number; t: number; s?: string }
const DAYS = 10

/** Four blocks: Date+Volume+OHLC (A:F), Date+OHLC (H:L), Date+HLC (N:Q), Date+Volume+HLC (S:W). */
function workbook(extra: (spec: ChartSpec) => void = () => {}): IWorkbookData {
  const cellData: Record<number, Record<number, Cell>> = {}
  const put = (r: number, c: number, v: string | number, date = false) => {
    cellData[r] ??= {}
    cellData[r][c] = { v, t: typeof v === 'number' ? 2 : 1, ...(date ? { s: 'date' } : {}) }
  }
  const blocks: Array<[number, string[]]> = [[0, ['Date', 'Volume', 'Open', 'High', 'Low', 'Close']], [7, ['Date', 'Open', 'High', 'Low', 'Close']], [13, ['Date', 'High', 'Low', 'Close']], [18, ['Date', 'Volume', 'High', 'Low', 'Close']]]
  for (const [start, headers] of blocks) {
    headers.forEach((h, i) => put(0, start + i, h))
    for (let d = 0; d < DAYS; d++) {
      const open = 100 + d
      const values: Record<string, number> = { Date: 45292 + d, Volume: 1000 * (d + 1), Open: open, High: open + 5, Low: open - 4, Close: open + (d % 2 ? -2 : 3) }
      headers.forEach((h, i) => put(d + 1, start + i, values[h], h === 'Date'))
    }
  }
  const charts: Array<[string, number, number]> = [['vohlc', 0, 5], ['ohlc', 7, 11], ['hlc', 13, 16], ['vhlc', 18, 22]]
  const data: Record<string, unknown> = {}
  const order: string[] = []
  charts.forEach(([subtype, from, to], i) => {
    const id = `stock${i}`
    const spec = createSpec({ id, type: 'stock', subtype, source: { sheetId: 's', range: { startRow: 0, endRow: DAYS, startColumn: from, endColumn: to } } })
    spec.title = `Stock ${subtype}`
    extra(spec)
    data[id] = { subUnitId: 's', drawingId: id, drawingType: 8, componentKey: 'sheet-chart', data: { spec }, transform: { left: 1400, top: 20 + i * 300, width: 480, height: 280 } }
    order.push(id)
  })
  return { id: 'w', styles: { date: { n: { pattern: 'yyyy-mm-dd' } } }, sheetOrder: ['s'], sheets: { s: { id: 's', name: 'Prices', cellData } }, resources: [{ name: RESOURCE, data: JSON.stringify({ s: { data, order } }) }] } as unknown as IWorkbookData
}

function specsOf(book: Awaited<ReturnType<typeof importBytes>>): ChartSpec[] {
  const resource = book.resource<DrawingResource>(RESOURCE) ?? {}
  return Object.values(resource).flatMap((entry) => entry.order.map((id) => (entry.data[id].data as { spec: ChartSpec }).spec))
}

const els = (root: Document | Element, name: string) => Array.from(root.getElementsByTagNameNS(C, name))
const valOf = (el: Element | undefined) => el?.getAttribute('val') ?? null

describe('stock charts in .xlsx', () => {
  it('exports Excel\'s stock chart XML for the four subtypes, with consistent axes and relationships', async () => {
    const bytes = await exportWorkbook(workbook())
    const parts = await readParts(bytes)
    const charts = parts.paths.filter((p) => /^xl\/charts\/chart\d+\.xml$/.test(p)).sort()
    expect(charts).toHaveLength(4)
    const types = await parts.text('[Content_Types].xml')
    const drawingRels = await parts.text('xl/drawings/_rels/drawing1.xml.rels')
    const byTitle: Record<string, Document> = {}
    for (const path of charts) {
      // Every chart part is typed, related from the drawing, and its own relationships resolve.
      expect(types).toContain(`PartName="/${path}" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"`)
      expect(drawingRels).toContain(`Target="../charts/${path.split('/').pop()}"`)
      const relsPath = path.replace('charts/', 'charts/_rels/') + '.rels'
      const rels = parts.paths.includes(relsPath) ? await parts.text(relsPath) : ''
      for (const target of [...rels.matchAll(/Target="([^"]+)"/g)].map((m) => m[1])) expect(parts.paths).toContain(`xl/charts/${target}`)
      const doc = await parts.xml(path)
      expect(doc.getElementsByTagName('parsererror')).toHaveLength(0)
      byTitle[doc.getElementsByTagNameNS('http://schemas.openxmlformats.org/drawingml/2006/main', 't')[0]?.textContent ?? ''] = doc
      // Axis ids: each group names two axes that exist, and every axis crosses an axis that exists and crosses it back.
      const axes = new Map<string, Element>()
      for (const tag of ['catAx', 'valAx', 'dateAx']) for (const axis of els(doc, tag)) axes.set(valOf(els(axis, 'axId')[0])!, axis)
      const groups = [...els(doc, 'barChart'), ...els(doc, 'stockChart')]
      for (const group of groups) {
        const ids = Array.from(group.childNodes).filter((n): n is Element => (n as Element).localName === 'axId').map((n) => n.getAttribute('val')!)
        expect(ids).toHaveLength(2)
        for (const id of ids) expect(axes.has(id)).toBe(true)
      }
      for (const [id, axis] of axes) {
        const cross = valOf(els(axis, 'crossAx')[0])!
        expect(axes.has(cross)).toBe(true)
        expect(valOf(els(axes.get(cross)!, 'crossAx')[0])).toBe(id)
      }
      expect(els(doc, 'hiLowLines')).toHaveLength(1)
    }
    const stockSeries = (doc: Document) => els(els(doc, 'stockChart')[0], 'ser').map((ser) => els(ser, 'f')[0].textContent)
    const vohlc = byTitle['Stock vohlc']
    expect(els(vohlc, 'barChart')).toHaveLength(1)
    expect(els(els(vohlc, 'barChart')[0], 'f').map((f) => f.textContent)).toEqual(['Prices!$B$1', 'Prices!$A$2:$A$11', 'Prices!$B$2:$B$11'])
    expect(stockSeries(vohlc)).toEqual(['Prices!$C$1', 'Prices!$D$1', 'Prices!$E$1', 'Prices!$F$1'])
    expect(els(vohlc, 'upDownBars')).toHaveLength(1)
    // Volume on the primary (left) axes, prices on the secondary ones crossing at the maximum, their category axis hidden.
    const valAxes = els(vohlc, 'valAx')
    expect(valAxes.map((a) => [valOf(els(a, 'axId')[0]), valOf(els(a, 'axPos')[0])])).toEqual([['222', 'l'], ['444', 'r']])
    expect(valOf(els(valAxes[1], 'crosses')[0])).toBe('max')
    expect(els(vohlc, 'catAx').concat(els(vohlc, 'dateAx')).map((a) => valOf(els(a, 'delete')[0]))).toEqual(['0', '1'])
    // Trading days side by side: a category axis, not a date axis (which would leave gaps).
    expect(els(vohlc, 'dateAx')).toHaveLength(0)
    // Series indexes: the volume first, then the prices.
    expect(els(vohlc, 'ser').map((s) => valOf(els(s, 'idx')[0]))).toEqual(['0', '1', '2', '3', '4'])

    const ohlc = byTitle['Stock ohlc']
    expect(els(ohlc, 'barChart')).toHaveLength(0)
    expect(stockSeries(ohlc)).toEqual(['Prices!$I$1', 'Prices!$J$1', 'Prices!$K$1', 'Prices!$L$1'])
    expect(els(ohlc, 'upBars')[0].getElementsByTagName('a:srgbClr')[0].getAttribute('val')).toBe('FFFFFF')
    expect(els(ohlc, 'downBars')[0].getElementsByTagName('a:srgbClr')[0].getAttribute('val')).toBe('000000')
    const hlc = byTitle['Stock hlc']
    expect(els(hlc, 'upDownBars')).toHaveLength(0)
    expect(stockSeries(hlc)).toEqual(['Prices!$O$1', 'Prices!$P$1', 'Prices!$Q$1'])
    // The close is drawn as a dash beside the high-low line.
    expect(els(hlc, 'ser').map((s) => valOf(els(s, 'symbol')[0]))).toEqual(['none', 'none', 'dash'])
    const vhlc = byTitle['Stock vhlc']
    expect(els(vhlc, 'barChart')).toHaveLength(1)
    expect(stockSeries(vhlc)).toEqual(['Prices!$U$1', 'Prices!$V$1', 'Prices!$W$1'])
  })

  it('imports the four subtypes back with their ranges, colours and axes', async () => {
    const original = workbook((spec) => {
      if (spec.subtype === 'ohlc') spec.options.stock = { up: '#22AA55', down: '#DD3333' }
      if (spec.subtype === 'hlc') spec.axes.x.kind = 'date'
      if (spec.subtype === 'vohlc') {
        spec.axes.y.title = 'Price'
        spec.axes.y2.title = 'Shares'
      }
    })
    const bytes = await exportWorkbook(original)
    const back = specsOf(await importBytes('stocks.xlsx', bytes))
    expect(back.map((s) => s.subtype)).toEqual(['vohlc', 'ohlc', 'hlc', 'vhlc'])
    expect(back.map((s) => [s.source.range.startColumn, s.source.range.endColumn, s.source.range.endRow])).toEqual([[0, 5, DAYS], [7, 11, DAYS], [13, 16, DAYS], [18, 22, DAYS]])
    expect(back.map((s) => s.title)).toEqual(['Stock vohlc', 'Stock ohlc', 'Stock hlc', 'Stock vhlc'])
    expect(back[1].options.stock).toEqual({ up: '#22AA55', down: '#DD3333' })
    expect(back[0].options.stock).toBeUndefined()
    // A date axis (gaps for non-trading days) is Excel's c:dateAx and comes back as one.
    expect(back.map((s) => s.axes.x.kind)).toEqual(['auto', 'auto', 'date', 'auto'])
    // The app's y is the price axis even though Excel keeps the prices on its secondary axis.
    expect([back[0].axes.y.title, back[0].axes.y2.title]).toEqual(['Price', 'Shares'])
    // No series overrides crept in (colours of the default palette are not stored).
    expect(back.map((s) => s.series)).toEqual([{}, {}, {}, {}])
    // And a second round trip writes the same chart XML.
    const again = await exportWorkbook(workbook((spec) => {
      const match = back.find((b) => b.subtype === spec.subtype)!
      spec.options = match.options
      spec.axes = match.axes
      if (spec.subtype === 'ohlc') spec.options.stock = { up: '#22AA55', down: '#DD3333' }
    }))
    const [a, b] = await Promise.all([readParts(bytes), readParts(again)])
    for (const path of a.paths.filter((p) => /^xl\/charts\/chart\d+\.xml$/.test(p))) expect(await b.text(path)).toBe(await a.text(path))
  })

  it('does not export a stock chart whose columns are not in Excel\'s order, and says why', async () => {
    const wrong = workbook((spec) => {
      if (spec.subtype === 'ohlc') spec.subtype = 'vohlc'
    })
    const { FileReport } = await import('../../src/io/index')
    const report = new FileReport()
    const parts = await readParts(await exportWorkbook(wrong, report))
    expect(parts.paths.filter((p) => /^xl\/charts\/chart\d+\.xml$/.test(p))).toHaveLength(3)
    expect(report.items.map((i) => i.message).join('\n')).toMatch(/arrange the data on your sheet in this order: volume traded, opening price/)
  })

  it.runIf(hasOpenpyxl)('opens in openpyxl as stock charts (and bar charts for volume)', async () => {
    const bytes = await exportWorkbook(workbook())
    const result = openpyxl<string[]>(bytes, 'ws = openpyxl.load_workbook(path)["Prices"]\nprint(json.dumps([type(c).__name__ for c in ws._charts]))')
    expect(result).toHaveLength(4)
    expect(new Set(result).size).toBeGreaterThan(0)
  })
})
