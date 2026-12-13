/**
 * Alternative text survives .xlsx both ways: `descr` on each object's
 * `xdr:cNvPr` <-> the drawing's `description`, and Office's decorative mark.
 */
import type { IWorkbookData } from '@univerjs/presets'
import { describe, expect, it } from 'vitest'
import { salesDashboard } from '../../src/dashboard/templates'
import { altTextIn } from '../../src/io/xlsx/drawings'
import type { DrawingResource } from '../../src/io/xlsx/drawings'
import { ensureDom, parseXml } from '../../src/io/xlsx/xml'
import { createPicture, createShape } from '../../src/objects/model'
import { exportWorkbook, importBytes, importFixture, readParts, roundTrip } from '../io/helpers'

const RESOURCE = 'SHEET_DRAWING_PLUGIN'

/** Sets alt text (and decorative marks) on drawings in a workbook's drawing resource, by position. */
function withAltText(workbook: Partial<IWorkbookData>, texts: Array<string | { decorative: true }>): Partial<IWorkbookData> {
  const resources = workbook.resources!.map((r) => {
    if (r.name !== RESOURCE) return r
    const drawings = JSON.parse(r.data) as DrawingResource
    let i = 0
    for (const entry of Object.values(drawings)) {
      for (const id of entry.order) {
        const text = texts[i++]
        if (text === undefined) continue
        if (typeof text === 'string') entry.data[id].description = text
        else entry.data[id].decorative = true
      }
    }
    return { ...r, data: JSON.stringify(drawings) }
  })
  return { ...workbook, resources }
}

function drawingsOf(workbook: Partial<IWorkbookData>) {
  const resource = JSON.parse(workbook.resources!.find((r) => r.name === RESOURCE)!.data) as DrawingResource
  return Object.values(resource).flatMap((entry) => entry.order.map((id) => entry.data[id]))
}

describe('alternative text in .xlsx', () => {
  it('reads descr, the legacy title and the decorative mark from xdr:cNvPr', async () => {
    await ensureDom()
    const doc = parseXml(`<xdr:pic xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><xdr:nvPicPr><xdr:cNvPr id="2" name="Picture 1" descr="A red apple"/></xdr:nvPicPr></xdr:pic>`)!
    expect(altTextIn(doc.documentElement)).toEqual({ description: 'A red apple' })
    const legacy = parseXml(`<xdr:pic xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"><xdr:nvPicPr><xdr:cNvPr id="2" name="P" title="Old style"/></xdr:nvPicPr></xdr:pic>`)!
    expect(altTextIn(legacy.documentElement)).toEqual({ description: 'Old style' })
    const decorative = parseXml(`<xdr:pic xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><xdr:nvPicPr><xdr:cNvPr id="2" name="P"><a:extLst><a:ext uri="{C183D7F6-B498-43B3-948B-1728B52AA6E4}"><adec:decorative xmlns:adec="http://schemas.microsoft.com/office/drawing/2017/decorative" val="1"/></a:ext></a:extLst></xdr:cNvPr></xdr:nvPicPr></xdr:pic>`)!
    expect(altTextIn(decorative.documentElement)).toEqual({ decorative: true })
  })

  it('round-trips pictures', async () => {
    const book = await importFixture('images.xlsx')
    const again = await roundTrip({ ...book, workbook: withAltText(book.workbook, ['Sales by month, & rising', { decorative: true }]) })
    const drawings = drawingsOf(again.workbook)
    expect(drawings[0].description).toBe('Sales by month, & rising')
    expect(drawings[1].decorative).toBe(true)
    const xml = await (await readParts(again.bytes)).text('xl/drawings/drawing1.xml')
    expect(xml).toContain('descr="Sales by month, &amp; rising"')
    expect(xml).toContain('<adec:decorative xmlns:adec="http://schemas.microsoft.com/office/drawing/2017/decorative" val="1"/>')
  })

  it('round-trips classic and Office 2016 charts', async () => {
    for (const [name, chartEx] of [['charts.xlsx', 'classic'], ['chartex.xlsx', 'force']] as const) {
      const book = await importFixture(name)
      const count = drawingsOf(book.workbook).length
      expect(count).toBeGreaterThan(0)
      const texts = Array.from({ length: count }, (_, i) => `Chart ${i + 1} described`)
      const again = await roundTrip({ ...book, workbook: withAltText(book.workbook, texts) }, { chartEx })
      expect(drawingsOf(again.workbook).map((d) => d.description)).toEqual(texts)
      const xml = await (await readParts(again.bytes)).text('xl/drawings/drawing1.xml')
      expect(xml).toContain('descr="Chart 1 described"')
    }
  })

  it('round-trips shapes and linked pictures', async () => {
    const shape = { subUnitId: 's', drawingId: 'sh', drawingType: 8, componentKey: 'sheet-object', data: { object: createShape('arrow', 'Arrow 1') }, transform: { left: 300, top: 40, width: 120, height: 40, angle: 0 }, anchorType: '1', description: 'Arrow pointing at the total' }
    const camera = { subUnitId: 's', drawingId: 'cam', drawingType: 8, componentKey: 'sheet-object', data: { object: createPicture('=Data!$A$1:$B$2', 'Picture 1') }, transform: { left: 300, top: 120, width: 120, height: 60, angle: 0 }, anchorType: '1', description: 'Live copy of the summary' }
    const workbook = {
      sheetOrder: ['s'],
      sheets: { s: { id: 's', name: 'Data', cellData: { 0: { 0: { v: 'a', t: 1 } } } } },
      resources: [{ name: RESOURCE, data: JSON.stringify({ s: { data: { sh: shape, cam: camera }, order: ['sh', 'cam'] } }) }],
    } as unknown as IWorkbookData
    const bytes = await exportWorkbook(workbook)
    const xml = await (await readParts(bytes)).text('xl/drawings/drawing1.xml')
    expect(xml).toContain('name="Arrow 1" descr="Arrow pointing at the total"')
    const again = await importBytes('again.xlsx', bytes)
    expect(drawingsOf(again.workbook).map((d) => d.description)).toEqual(['Arrow pointing at the total', 'Live copy of the summary'])
  })

  it('round-trips table slicers', async () => {
    const book = withAltText(salesDashboard(), [])
    const drawings = drawingsOf(book)
    const slicers = drawings.filter((d) => d.componentKey === 'sheet-data-slicer')
    expect(slicers.length).toBeGreaterThan(0)
    const resource = JSON.parse(book.resources!.find((r) => r.name === RESOURCE)!.data) as DrawingResource
    for (const entry of Object.values(resource)) for (const id of entry.order) if (entry.data[id].componentKey === 'sheet-data-slicer') entry.data[id].description = `Filter ${id}`
    book.resources = book.resources!.map((r) => (r.name === RESOURCE ? { ...r, data: JSON.stringify(resource) } : r))
    const bytes = await exportWorkbook(book)
    const again = await importBytes('again.xlsx', bytes)
    const back = drawingsOf(again.workbook).filter((d) => d.componentKey === 'sheet-data-slicer')
    expect(back.length).toBe(slicers.length)
    expect(back.every((d) => typeof d.description === 'string' && d.description.startsWith('Filter '))).toBe(true)
  })
})
