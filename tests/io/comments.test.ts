import { describe, expect, it } from 'vitest'
import type { UniverNote, UniverThreadComment } from '../../src/io/xlsx/comments'
import { hasOpenpyxl, importFixture, openpyxl, readParts, roundTrip } from './helpers'

type Notes = Record<string, Record<string, Record<string, UniverNote>>>
type Threads = Record<string, UniverThreadComment[]>
const text = (comment: UniverThreadComment) => comment.text.dataStream.replace(/\r\n$/, '')

describe('notes (legacy comments)', () => {
  it('imports text, size and visibility', async () => {
    const book = await importFixture('comments.xlsx')
    const notes = book.resource<Notes>('SHEET_NOTE_PLUGIN')!
    const sheet = notes[book.sheet('Notes').id as string]
    expect(sheet[0][0]).toMatchObject({ row: 0, col: 0, note: 'Source: FY24 budget pack', show: false })
    expect(sheet[0][0].width).toBe(220)
    expect(sheet[0][0].height).toBe(90)
    expect(sheet[2][1]).toMatchObject({ note: 'Check this number\nwith finance' })
    expect(notes[book.sheet('More').id as string][4][2]).toMatchObject({ note: 'On another sheet' })
  })

  it('round-trips through comments + VML', async () => {
    const first = await importFixture('comments.xlsx')
    const second = await roundTrip(first)
    const strip = (notes: Notes) => Object.values(notes).map((sheet) => Object.values(sheet).flatMap((row) => Object.values(row).map(({ id: _id, ...rest }) => rest)))
    expect(strip(second.resource<Notes>('SHEET_NOTE_PLUGIN')!)).toEqual(strip(first.resource<Notes>('SHEET_NOTE_PLUGIN')!))
    const parts = await readParts(second.bytes)
    expect(parts.paths).toContain('xl/drawings/vmlDrawing1.vml')
    expect(await parts.text('xl/worksheets/sheet1.xml')).toMatch(/<legacyDrawing r:id="rId\d+"\/>/)
  })

  it.skipIf(!hasOpenpyxl)('is read by openpyxl', async () => {
    const { bytes } = await roundTrip(await importFixture('comments.xlsx'))
    const result = openpyxl<string[]>(bytes, 'wb = openpyxl.load_workbook(path)\nprint(json.dumps([wb["Notes"]["A1"].comment.text, wb["Notes"]["B3"].comment.text, wb["More"]["C5"].comment.text]))')
    expect(result).toEqual(['Source: FY24 budget pack', 'Check this number\nwith finance', 'On another sheet'])
  })
})

describe('threaded comments', () => {
  it('imports threads with replies, authors and resolved state, ignoring the legacy fallbacks', async () => {
    const book = await importFixture('threaded-comments.xlsx')
    const sheetId = book.sheet('Plan').id as string
    const threads = book.resource<Threads>('SHEET_UNIVER_THREAD_COMMENT_PLUGIN')![sheetId]
    expect(threads).toHaveLength(2)
    expect(threads[0]).toMatchObject({ ref: 'B1', authorName: 'Ana Analyst', dT: '2026/11/02 09:15' })
    expect(text(threads[0])).toBe('Is this price final?')
    expect(threads[0].children).toHaveLength(1)
    expect(threads[0].children![0]).toMatchObject({ authorName: 'Bob Builder', threadId: threads[0].threadId, parentId: threads[0].id })
    expect(text(threads[0].children![0])).toBe('Yes, signed off by sales.')
    expect(threads[1]).toMatchObject({ ref: 'B3', resolved: true })
    // Only the genuine note is a note.
    const notes = book.resource<Notes>('SHEET_NOTE_PLUGIN')![sheetId]
    expect(Object.keys(notes)).toEqual(['1'])
    expect(notes[1][0].note).toBe('Old Note Author:\nA plain note')
  })

  it('exports threads with persons and the legacy fallback, and reads them back', async () => {
    const first = await importFixture('threaded-comments.xlsx')
    const second = await roundTrip(first)
    const parts = await readParts(second.bytes)
    const threaded = await parts.text('xl/threadedComments/threadedComment1.xml')
    expect(threaded.match(/<threadedComment /g)).toHaveLength(3)
    expect(threaded).toContain('done="1"')
    expect(await parts.text('xl/persons/person.xml')).toContain('displayName="Bob Builder"')
    const legacy = await parts.text('xl/comments1.xml')
    expect(legacy).toContain('[Threaded comment]')
    expect(legacy).toMatch(/<author>tc=\{[0-9A-F-]+\}<\/author>/)
    const sheetId = second.sheet('Plan').id as string
    const threads = second.resource<Threads>('SHEET_UNIVER_THREAD_COMMENT_PLUGIN')![sheetId]
    expect(threads.map((t) => [t.ref, text(t), t.authorName, t.children?.length ?? 0, Boolean(t.resolved)])).toEqual([
      ['B1', 'Is this price final?', 'Ana Analyst', 1, false],
      ['B3', 'Formula checked.', 'Bob Builder', 0, true],
    ])
    expect(Object.keys(second.resource<Notes>('SHEET_NOTE_PLUGIN')![sheetId])).toEqual(['1'])
  })
})
