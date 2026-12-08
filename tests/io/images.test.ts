import { describe, expect, it } from 'vitest'
import type { DrawingResource } from '../../src/io/xlsx/drawings'
import { hasOpenpyxl, importFixture, openpyxl, readParts, roundTrip } from './helpers'

const RESOURCE = 'SHEET_DRAWING_PLUGIN'

describe('pictures', () => {
  it('imports one-cell and two-cell anchored pictures with position, size and data', async () => {
    const book = await importFixture('images.xlsx')
    const sheet = book.sheet('Pictures')
    expect(sheet.defaultColumnWidth).toBe(64)
    expect(sheet.defaultRowHeight).toBe(20)
    const entry = book.resource<DrawingResource>(RESOURCE)![sheet.id as string]
    const drawings = entry.order.map((id) => entry.data[id])
    expect(drawings).toHaveLength(2)
    // The two-cell picture: E2 to G6, moving and sizing with cells.
    expect(drawings[0]).toMatchObject({
      drawingType: 0,
      anchorType: '1',
      axisAlignSheetTransform: { from: { column: 4, columnOffset: 0, row: 1, rowOffset: 0 }, to: { column: 6, columnOffset: 0, row: 5, rowOffset: 0 } },
      transform: { left: 46 + 4 * 64, top: 20 + 20, width: 128, height: 80 },
    })
    expect(String(drawings[0].source)).toMatch(/^data:image\/png;base64,iVBOR/)
    // The one-cell picture at B3: 80 x 40 px.
    expect(drawings[1]).toMatchObject({ anchorType: '0', axisAlignSheetTransform: { from: { column: 1, row: 2 } }, transform: { width: 80, height: 40 } })
  })

  it('exports pictures into a drawing part and reads them back the same', async () => {
    const first = await importFixture('images.xlsx')
    const second = await roundTrip(first)
    const strip = (book: typeof first) => {
      const entry = book.resource<DrawingResource>(RESOURCE)![book.sheet('Pictures').id as string]
      return entry.order.map((id) => { const { drawingId: _d, ...rest } = entry.data[id]; return rest })
    }
    expect(strip(second)).toEqual(strip(first))
    const parts = await readParts(second.bytes)
    expect(parts.paths.filter((p) => p.startsWith('xl/media/') && !p.endsWith('/'))).toHaveLength(2)
    const drawing = await parts.text('xl/drawings/drawing1.xml')
    expect(drawing).toContain('<xdr:twoCellAnchor><xdr:from><xdr:col>4</xdr:col>')
    expect(drawing).toContain('<xdr:twoCellAnchor editAs="oneCell">')
  })

  it.skipIf(!hasOpenpyxl)('is read by openpyxl', async () => {
    const { bytes } = await roundTrip(await importFixture('images.xlsx'))
    const result = openpyxl<Array<[number, number, string]>>(bytes, [
      'ws = openpyxl.load_workbook(path)["Pictures"]',
      'print(json.dumps([[i.anchor._from.col, i.anchor._from.row, i.format] for i in ws._images]))',
    ].join('\n'))
    expect(result).toEqual([[4, 1, 'png'], [1, 2, 'png']])
  })
})
