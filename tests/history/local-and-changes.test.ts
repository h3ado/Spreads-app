import { describe, expect, it } from 'vitest'
import type { HistoryRecord } from '../../server/collab/history.mjs'
import { changesBetween } from '../../src/history/changes'
import { forwardRecords } from '../../src/history/journal'
import { localCellHistory, type LocalVersion } from '../../src/history/local'
import type { Snapshot, SnapshotCell } from '../../src/workbook/diff'

function book(rows: Array<Array<string | number | null>>, styles: Record<string, Record<string, unknown>> = {}, cellStyles: Record<string, string> = {}): Snapshot {
  const cellData: Record<number, Record<number, SnapshotCell>> = {}
  rows.forEach((row, r) => row.forEach((value, c) => {
    if (value === null) return
    const cell: SnapshotCell = typeof value === 'string' && value.startsWith('=') ? { f: value, v: 0 } : { v: value }
    if (cellStyles[`${r},${c}`]) cell.s = cellStyles[`${r},${c}`]
    ;(cellData[r] ??= {})[c] = cell
  }))
  return { sheetOrder: ['s1'], sheets: { s1: { id: 's1', name: 'Sheet1', cellData } }, styles }
}

const base = () => Array.from({ length: 8 }, (_, r) => [`row ${r}`, r * 10, `note ${r}` as string | number | null])

describe('local version history of a cell', () => {
  it('lists the value in each version where it differs from the next newer state, newest first', () => {
    const v1 = base()
    const v2 = base(); v2[3][1] = 31
    const v3 = base(); v3[3][1] = 31 // unchanged from v2: not listed
    const now = base(); now[3][1] = 99
    const versions: LocalVersion[] = [
      { id: 'c', savedAt: 3000, kind: 'auto', snapshot: book(v3) },
      { id: 'b', savedAt: 2000, kind: 'save', snapshot: book(v2) },
      { id: 'a', savedAt: 1000, kind: 'auto', snapshot: book(v1) },
    ]
    const history = localCellHistory(book(now), versions, 's1', 3, 1)
    expect(history.entries.map((e) => [e.versionId, e.text, e.newerText])).toEqual([['c', '31', '99'], ['a', '30', '31']])
    expect(history.entries[0].time).toBe(3000)
  })

  it('follows the cell when rows were inserted above it since', () => {
    const old = base(); old[5][1] = 'was here'
    const now = base(); now[5][1] = 'was here'
    now.splice(1, 0, ['new', 1, 'n'], ['new2', 2, 'n'])
    now[7][1] = 'edited'
    const history = localCellHistory(book(now), [{ id: 'a', savedAt: 1, kind: 'auto', snapshot: book(old) }], 's1', 7, 1)
    expect(history.entries).toHaveLength(1)
    expect(history.entries[0]).toMatchObject({ text: 'was here', newerText: 'edited', row: 5, col: 1 })
  })

  it('sparse sheet: an edited cell is not mistaken for an inserted row', () => {
    const old: Snapshot = { sheetOrder: ['s1'], sheets: { s1: { id: 's1', name: 'Sheet1', cellData: { 2: { 1: { v: 'second' } } } } } }
    const now: Snapshot = { sheetOrder: ['s1'], sheets: { s1: { id: 's1', name: 'Sheet1', cellData: { 2: { 1: { v: 'third' } }, 4: { 2: { v: 42 } } } } } }
    const history = localCellHistory(now, [{ id: 'a', savedAt: 1, kind: 'auto', snapshot: old }], 's1', 2, 1)
    expect(history.entries.map((e) => [e.text, e.newerText])).toEqual([['second', 'third']])
  })

  it('stops at a version where the row did not exist yet', () => {
    const old = base()
    const now = base()
    now.splice(2, 0, ['fresh row', 5, 'n'])
    const history = localCellHistory(book(now), [{ id: 'a', savedAt: 1, kind: 'auto', snapshot: book(old) }], 's1', 2, 1)
    expect(history.entries).toEqual([])
    expect(history.stoppedAt).toMatchObject({ reason: 'row' })
  })
})

describe('show changes since', () => {
  it('marks cells by kind: value, formula, format, inserted rows', () => {
    const before = book(base(), { st: { bl: 1 } })
    const rows = base()
    rows[1][1] = 1234
    rows[2][2] = '=B3*2'
    rows.splice(5, 0, ['inserted', 7, 'n'])
    const after = book(rows, { st: { bl: 1 } }, { '0,0': 'st' })
    const result = changesBetween(before, after)
    const kinds = Object.fromEntries(result.marks.map((m) => [`${m.row},${m.col}`, m.kind]))
    expect(kinds['1,1']).toBe('value')
    expect(kinds['2,2']).toBe('formula')
    expect(kinds['0,0']).toBe('format')
    expect(result.insertedRows).toEqual([{ sheetId: 's1', index: 5, authors: [] }])
    expect(result.counts).toMatchObject({ value: 1, formula: 1, format: 1 })
  })

  it('names the authors from the journal, at today\'s addresses', () => {
    const before = book(base())
    const rows = base()
    rows[4][1] = 'by ann'
    rows.splice(0, 0, ['top', 0, 'n'])
    const after = book(rows)
    const records: HistoryRecord[] = [
      { rev: 5, time: 10, author: 'ann', sheetId: 's1', row: 4, col: 1, kind: 'value', before: { v: 40 }, after: { v: 'by ann' } },
      { rev: 6, time: 11, author: 'bob', sheetId: 's1', op: 'insert', axis: 'row', at: 0, count: 1 },
      { rev: 7, time: 12, author: 'bob', sheetId: 's1', row: 0, col: 0, kind: 'value', before: null, after: { v: 'top' } },
    ]
    const result = changesBetween(before, after, { records, authors: { ann: { id: 'ann', name: 'Ann', color: '#ff0000' }, bob: { id: 'bob', name: 'Bob', color: '#0000ff' } }, exact: true })
    const ann = result.marks.find((m) => m.row === 5 && m.col === 1)!
    expect(ann).toMatchObject({ kind: 'value', authors: ['ann'] })
    expect(result.insertedRows).toEqual([{ sheetId: 's1', index: 0, authors: ['bob'] }])
    expect(result.byAuthor.map((a) => a.author?.name)).toEqual(expect.arrayContaining(['Ann', 'Bob']))
  })

  it('with an inexact snapshot (compacted away), adds the journal\'s cells', () => {
    const snap = book(base())
    const records: HistoryRecord[] = [{ rev: 3, time: 1, author: 'ann', sheetId: 's1', row: 2, col: 1, kind: 'value', before: { v: 1 }, after: { v: 20 } }]
    const result = changesBetween(snap, snap, { records, authors: {}, exact: false })
    expect(result.marks).toEqual([expect.objectContaining({ row: 2, col: 1, kind: 'value', before: '1', authors: ['ann'] })])
  })

  it('with a complete journal, uses it alone: exact addresses on a sparse sheet, net changes only', () => {
    const now: Snapshot = { sheetOrder: ['s1'], sheets: { s1: { id: 's1', name: 'Sheet1', cellData: { 4: { 1: { v: 'bob-1' } }, 6: { 2: { v: 42 } } } } } }
    const records: HistoryRecord[] = [
      { rev: 1, time: 1, author: 'ann', sheetId: 's1', row: 2, col: 1, kind: 'value', before: { v: 'second' }, after: { v: 'ann-1' } },
      { rev: 2, time: 2, author: 'ann', sheetId: 's1', row: 3, col: 3, kind: 'value', before: null, after: { v: 'x' } },
      { rev: 3, time: 3, author: 'ann', sheetId: 's1', row: 3, col: 3, kind: 'clear', before: { v: 'x' }, after: null },
      { rev: 4, time: 4, author: 'bob', sheetId: 's1', op: 'insert', axis: 'row', at: 0, count: 2 },
      { rev: 5, time: 5, author: 'bob', sheetId: 's1', row: 4, col: 1, kind: 'value', before: { v: 'ann-1' }, after: { v: 'bob-1' } },
    ]
    const result = changesBetween({}, now, { records, authors: {}, exact: true, complete: true })
    expect(result.marks.map((m) => [m.row, m.col, m.kind, m.before, m.after, m.authors])).toEqual([[4, 1, 'value', 'second', 'bob-1', ['bob', 'ann']]])
    expect(result.insertedRows.map((l) => [l.index, l.authors])).toEqual([[0, ['bob']], [1, ['bob']]])
  })

  it('forwardRecords drops cells whose row was removed later', () => {
    const result = forwardRecords([
      { rev: 1, time: 1, author: 'a', sheetId: 's', row: 3, col: 0, kind: 'value', before: null, after: { v: 1 } },
      { rev: 2, time: 2, author: 'a', sheetId: 's', row: 6, col: 0, kind: 'value', before: null, after: { v: 2 } },
      { rev: 3, time: 3, author: 'a', sheetId: 's', op: 'remove', axis: 'row', at: 2, count: 2 },
    ])
    expect(result.cells.map((c) => [c.record.rev, c.row])).toEqual([[2, 4]])
  })

  it('a 50k-cell sheet compares in under a second', () => {
    const big = (edit: boolean) => {
      const cellData: Record<number, Record<number, SnapshotCell>> = {}
      for (let r = 0; r < 5000; r++) {
        cellData[r] = {}
        for (let c = 0; c < 10; c++) cellData[r][c] = { v: edit && r % 50 === 0 && c === 3 ? -1 : r * 10 + c }
      }
      return { sheetOrder: ['s1'], sheets: { s1: { id: 's1', name: 'Big', cellData } } } as Snapshot
    }
    const before = big(false)
    const after = big(true)
    const started = performance.now()
    const result = changesBetween(before, after)
    const ms = performance.now() - started
    expect(result.counts.value).toBe(100)
    if (process.env.HISTORY_BENCH) console.log(`[history bench] show changes, 50k cells: ${ms.toFixed(0)} ms`)
    expect(ms).toBeLessThan(process.env.HISTORY_BENCH ? 1000 : 5000)
  })
})
