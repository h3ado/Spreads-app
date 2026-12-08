import type { ICellData } from '@univerjs/presets'
import { describe, expect, it } from 'vitest'
import { hasOpenpyxl, importFixture, openpyxl, roundTrip } from './helpers'

const link = (cell: ICellData | undefined) => (cell?.p?.body?.customRanges?.[0] as { properties?: { url: string; tooltip?: string } } | undefined)?.properties

describe('hyperlinks', () => {
  it('imports web, mail, sheet and name links, and leaves HYPERLINK() formulas alone', async () => {
    const book = await importFixture('hyperlinks.xlsx')
    const cells = book.sheet('Links').cellData!
    expect(link(cells[0][0])).toEqual({ url: 'https://example.com/report?q=1', tooltip: 'Open the report' })
    expect(cells[0][0]).toMatchObject({ v: 'Example', t: 1 })
    expect(link(cells[1][0])?.url).toBe('mailto:finance@example.com?subject=Budget')
    const target = book.sheet('Target Sheet').id
    expect(link(cells[2][0])?.url).toBe(`#gid=${target}&range=B2`)
    expect(link(cells[3][0])?.url).toMatch(/^#rangeid=name-x\d+$/)
    expect(cells[4][0].f).toBe('=HYPERLINK("https://example.org","Formula link")')
    expect(cells[4][0].p).toBeUndefined()
  })

  it('round-trips', async () => {
    const second = await roundTrip(await importFixture('hyperlinks.xlsx'))
    const cells = second.sheet('Links').cellData!
    expect(link(cells[0][0])).toEqual({ url: 'https://example.com/report?q=1', tooltip: 'Open the report' })
    expect(link(cells[2][0])?.url).toBe(`#gid=${second.sheet('Target Sheet').id}&range=B2`)
    expect(link(cells[3][0])?.url).toMatch(/^#rangeid=/)
    expect(cells[4][0].f).toBe('=HYPERLINK("https://example.org","Formula link")')
  })

  it.skipIf(!hasOpenpyxl)('is read by openpyxl', async () => {
    const { bytes } = await roundTrip(await importFixture('hyperlinks.xlsx'))
    const result = openpyxl<Array<[string | null, string | null, string | null]>>(bytes, [
      'ws = openpyxl.load_workbook(path)["Links"]',
      'print(json.dumps([[ws[c].hyperlink.target, ws[c].hyperlink.location, ws[c].hyperlink.tooltip] for c in ("A1","A2","A3","A4")]))',
    ].join('\n'))
    expect(result).toEqual([
      ['https://example.com/report?q=1', null, 'Open the report'],
      ['mailto:finance@example.com?subject=Budget', null, null],
      [null, "'Target Sheet'!B2", null],
      [null, 'Destination', null],
    ])
  })
})
