import { describe, expect, it } from 'vitest'
import type { SheetOutline } from '../../src/tools/outline/logic'
import { hasOpenpyxl, importFixture, openpyxl, readParts, roundTrip } from './helpers'

type Tools = { sheets: Record<string, { outline: SheetOutline }> }
const outlineOf = (book: Awaited<ReturnType<typeof importFixture>>) => book.resource<Tools>('SHEET_DATA_TOOLS_PLUGIN')!.sheets[book.sheet('Outline').id as string].outline

describe('outline groups', () => {
  it('imports row and column levels, collapsed groups and summary positions', async () => {
    const outline = outlineOf(await importFixture('outline.xlsx'))
    expect(outline.rows).toEqual({ levels: [[1, 1, 1], [2, 3, 2], [4, 8, 1]], collapsed: [[2, 2]], hidden: [[2, 3, 1]], summaryAfter: true })
    expect(outline.columns).toEqual({ levels: [[1, 4, 1]], collapsed: [[1, 1]], hidden: [[1, 4, 1]], summaryAfter: true })
  })

  it('round-trips and writes Excel\'s collapsed flags', async () => {
    const first = await importFixture('outline.xlsx')
    const second = await roundTrip(first)
    expect(outlineOf(second)).toEqual(outlineOf(first))
    const sheet = await (await readParts(second.bytes)).text('xl/worksheets/sheet1.xml')
    expect(sheet).toMatch(/<row r="3"[^>]*outlineLevel="2"[^>]*hidden="1"|<row r="3"[^>]*hidden="1"[^>]*outlineLevel="2"/)
    expect(sheet).toMatch(/<row r="5"[^>]*collapsed="1"/)
    expect(sheet).toContain('<outlinePr summaryBelow="1" summaryRight="1"/>')
  })

  it.skipIf(!hasOpenpyxl)('is read by openpyxl', async () => {
    const { bytes } = await roundTrip(await importFixture('outline.xlsx'))
    const result = openpyxl<Record<string, unknown>>(bytes, [
      'ws = openpyxl.load_workbook(path)["Outline"]',
      'print(json.dumps({"rows": [ws.row_dimensions[r].outline_level for r in range(1, 11)], "hidden": [r for r in range(1, 11) if ws.row_dimensions[r].hidden], "col": ws.column_dimensions["B"].outline_level}))',
    ].join('\n'))
    expect(result).toEqual({ rows: [0, 1, 2, 2, 1, 1, 1, 1, 1, 0], hidden: [3, 4], col: 1 })
  })
})
