import { describe, expect, it } from 'vitest'
import { book, sheet, TITLE } from '../../src/workbook/templates/sheet-builder'

describe('templates: a title in large type', () => {
  it('gets a row tall enough for its letters, and a drawing below starts where its cell does', () => {
    const drawing = { id: 'd', componentKey: 'x', data: {}, description: '', at: 'B6', width: 200, height: 100 }
    const built = sheet('s', 'S', { A1: { v: 'Grade Book', s: TITLE }, A2: 'small' }, {}, undefined, { drawings: [drawing] })
    expect(built.rowData).toEqual({ 0: { h: 31, ia: 0 } })
    const data = JSON.parse(book('B', [built]).resources!.find((r) => r.name === 'SHEET_DRAWING_PLUGIN')!.data).s.data.d
    expect(data.transform.top).toBe(20 + 31 + 4 * 24)
    expect(data.axisAlignSheetTransform.from).toEqual({ column: 1, columnOffset: 0, row: 5, rowOffset: 0 })
    expect(data.axisAlignSheetTransform.to).toMatchObject({ row: 9, rowOffset: 4 })
  })
})
