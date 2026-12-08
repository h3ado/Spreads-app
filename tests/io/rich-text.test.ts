import { describe, expect, it } from 'vitest'
import { hasOpenpyxl, importFixture, openpyxl, roundTrip } from './helpers'

describe('rich text in cells', () => {
  it('imports runs with their fonts and colours', async () => {
    const book = await importFixture('rich-text.xlsx')
    const cell = book.sheet('Rich').cellData![0][0]
    expect(cell.v).toBe('Plain bold red and italic big')
    expect(cell.p?.body?.dataStream).toBe('Plain bold red and italic big\r\n')
    expect(cell.p?.body?.textRuns).toEqual([
      { st: 6, ed: 14, ts: { bl: 1, cl: { rgb: '#FF0000' } } },
      { st: 19, ed: 29, ts: { ff: 'Georgia', fs: 14, it: 1 } },
    ])
    // Plain text stays plain.
    expect(book.sheet('Rich').cellData![1][0].p).toBeUndefined()
  })

  it('round-trips', async () => {
    const first = await importFixture('rich-text.xlsx')
    const second = await roundTrip(first)
    expect(second.sheet('Rich').cellData![0][0].p?.body?.textRuns).toEqual(first.sheet('Rich').cellData![0][0].p?.body?.textRuns)
    if (hasOpenpyxl) {
      const runs = openpyxl<Array<[string, boolean | null, string | null]>>(second.bytes, [
        'wb = openpyxl.load_workbook(path, rich_text=True)',
        'v = wb["Rich"]["A1"].value',
        'print(json.dumps([[b.text, b.font.b, b.font.color.rgb if b.font.color else None] if hasattr(b, "font") else [b, None, None] for b in v]))',
      ].join('\n'))
      expect(runs).toEqual([['Plain ', null, null], ['bold red', true, 'FFFF0000'], [' and ', null, null], ['italic big', false, null]])
    }
  })
})
