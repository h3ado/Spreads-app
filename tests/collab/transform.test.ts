import { describe, expect, it } from 'vitest'
import { mapInterval } from '../../src/collab/ot/axis'
import { transform } from '../../src/collab/ot/transform'
import { MUT, type Mut, Untransformable } from '../../src/collab/ot/types'
import { createEngine, Sim } from './sim'

const unitId = 'u'
const subUnitId = 's1'
const values = (cellValue: Record<number, Record<number, unknown>>, extra: object = {}): Mut => ({ id: MUT.setValues, params: { unitId, subUnitId, cellValue, ...extra } })
const rows = (id: string, start: number, end: number): Mut => ({ id, params: { unitId, subUnitId, range: { startRow: start, endRow: end, startColumn: 0, endColumn: 9 } } })
const style = { trigger: 'sheet.command.set-style' }

describe('row and column transforms', () => {
  it('insert rows vs set values below them: the edit moves down', () => {
    const [l, r] = transform([rows(MUT.insertRow, 2, 3)], [values({ 5: { 1: { v: 'x' } }, 1: { 1: { v: 'y' } } })])
    expect(l).toEqual([rows(MUT.insertRow, 2, 3)])
    expect(r[0].params.cellValue).toEqual({ 7: { 1: { v: 'x' } }, 1: { 1: { v: 'y' } } })
  })

  it('set values vs a remote insert: the local edit moves down too', () => {
    const [l] = transform([values({ 5: { 1: { v: 'x' } } })], [rows(MUT.insertRow, 0, 0)])
    expect(l[0].params.cellValue).toEqual({ 6: { 1: { v: 'x' } } })
  })

  it('remove rows vs edits inside the removed range: the edits go', () => {
    const [l, r] = transform([rows(MUT.removeRows, 3, 5)], [values({ 4: { 0: { v: 1 } }, 9: { 0: { v: 2 } } })])
    expect(l).toEqual([rows(MUT.removeRows, 3, 5)])
    expect(r[0].params.cellValue).toEqual({ 6: { 0: { v: 2 } } })
    const [onlyInside] = transform([values({ 4: { 0: { v: 1 } } })], [rows(MUT.removeRows, 3, 5)])
    expect(onlyInside).toEqual([])
  })

  it('concurrent inserts at the same row: the remote rows (earlier on the server) come first', () => {
    const [l, r] = transform([rows(MUT.insertRow, 4, 4)], [rows(MUT.insertRow, 4, 5)])
    expect(l[0].params.range.startRow).toBe(6)
    expect(r[0].params.range.startRow).toBe(4)
  })

  it('overlapping removes keep only what is left of each', () => {
    const [l, r] = transform([rows(MUT.removeRows, 2, 5)], [rows(MUT.removeRows, 4, 8)])
    expect(l[0].params.range).toMatchObject({ startRow: 2, endRow: 3 })
    expect(r[0].params.range).toMatchObject({ startRow: 2, endRow: 4 })
  })

  it('an insert inside a removed block splits the remove around the new rows', () => {
    const [l, r] = transform([rows(MUT.insertRow, 4, 4)], [rows(MUT.removeRows, 2, 6)])
    expect(l[0].params.range.startRow).toBe(2)
    expect(r.map((m) => [m.params.range.startRow, m.params.range.endRow])).toEqual([[5, 7], [2, 3]])
  })

  it('a move of rows against an insert inside it cannot be transformed', () => {
    const move: Mut = { id: MUT.moveRows, params: { unitId, subUnitId, sourceRange: { startRow: 2, endRow: 2, startColumn: 0, endColumn: 9 }, targetRange: { startRow: 8, endRow: 8, startColumn: 0, endColumn: 9 } } }
    expect(() => transform([move], [rows(MUT.insertRow, 5, 5)])).toThrow(Untransformable)
    const [l] = transform([move], [rows(MUT.insertRow, 0, 0)])
    expect(l[0].params.sourceRange.startRow).toBe(3)
  })

  it('maps intervals through a move', () => {
    expect(mapInterval({ kind: 'move', sheet: 's', axis: 'row', from: 2, count: 1, to: 6 }, 0, 9)).toEqual([[0, 9]])
    expect(mapInterval({ kind: 'move', sheet: 's', axis: 'row', from: 2, count: 1, to: 6 }, 2, 2)).toEqual([[5, 5]])
  })

  it('row heights on rows the local side also sizes lose; merges follow inserts above them', () => {
    const height = (start: number, end: number, h: number): Mut => ({ id: MUT.rowHeight, params: { unitId, subUnitId, ranges: [{ startRow: start, endRow: end, startColumn: 0, endColumn: 0 }], rowHeight: h } })
    const [, r] = transform([height(3, 4, 30)], [height(2, 6, 20)])
    expect(r[0].params.ranges.map((x: { startRow: number; endRow: number }) => [x.startRow, x.endRow])).toEqual([[2, 2], [5, 6]])
    const merge: Mut = { id: MUT.addMerge, params: { unitId, subUnitId, ranges: [{ startRow: 5, endRow: 6, startColumn: 1, endColumn: 2 }] } }
    const [, m] = transform([rows(MUT.insertRow, 1, 1)], [merge])
    expect(m[0].params.ranges[0]).toMatchObject({ startRow: 6, endRow: 7 })
  })
})

describe('cell merges', () => {
  it('same cell, same field: the local write (later in server order) wins', () => {
    const [l, r] = transform([values({ 1: { 1: { v: 'mine' } } })], [values({ 1: { 1: { v: 'theirs' }, 2: { v: 'other' } } })])
    expect(l[0].params.cellValue).toEqual({ 1: { 1: { v: 'mine' } } })
    expect(r.flatMap((m) => Object.entries(m.params.cellValue))).toEqual([['1', { 2: { v: 'other' } }]])
  })

  it('a value and a style on the same cell both survive; style keys merge key by key', () => {
    const [, r] = transform([values({ 1: { 1: { v: 5 } } })], [values({ 1: { 1: { s: { bl: 1 } } } }, style)])
    expect(r[0].params.cellValue).toEqual({ 1: { 1: { s: { bl: 1 } } } })
    const [, r2] = transform([values({ 1: { 1: { s: { bl: 1, bd: { t: { s: 1 } } } } } }, style)], [values({ 1: { 1: { s: { bl: 0, it: 1, bd: { t: { s: 2 }, b: { s: 1 } } } } } }, style)])
    expect(r2[0].params.cellValue).toEqual({ 1: { 1: { s: { it: 1, bd: { b: { s: 1 } } } } } })
  })

  it('a local formula beats a remote value, without the formula engine clearing it again', () => {
    const [, r] = transform([values({ 1: { 1: { f: '=1+1' } } })], [values({ 1: { 1: { v: 3, s: { bl: 1 } }, 2: { v: 1 } } })])
    const quiet = r.find((m) => m.meta?.quiet)
    expect(quiet).toBeUndefined()
    expect(r.map((m) => m.params.cellValue)).toEqual(expect.arrayContaining([{ 1: { 2: { v: 1 } } }, { 1: { 1: { s: { bl: 1 } } } }]))
  })

  it('a remote delete replayed after a local write clears only what the local one did not set', () => {
    const [, r] = transform([values({ 1: { 1: { v: 9 } } })], [values({ 1: { 1: null } })])
    const cell = r[0].params.cellValue[1][1]
    expect(cell.s).toBeNull()
    expect(cell).not.toHaveProperty('v')
    expect(r[0].meta?.quiet).toBe(true)
  })
})

describe('sheets, names and keyed state', () => {
  const rename = (name: string, sheet = subUnitId): Mut => ({ id: MUT.renameSheet, params: { unitId, subUnitId: sheet, name } })

  it('two renames of the same sheet: the local one wins', () => {
    const [l, r] = transform([rename('Mine')], [rename('Theirs')])
    expect(l).toEqual([rename('Mine')])
    expect(r).toEqual([])
    const [l2, r2] = transform([rename('A', 'x')], [rename('B', 'y')])
    expect([l2, r2]).toEqual([[rename('A', 'x')], [rename('B', 'y')]])
  })

  it('removing a sheet drops concurrent edits to it', () => {
    const remove: Mut = { id: MUT.removeSheet, params: { unitId, subUnitId }, meta: { index: 0 } }
    expect(transform([values({ 1: { 1: { v: 1 } } })], [remove])).toEqual([[], [remove]])
    expect(transform([remove], [rename('X')])).toEqual([[remove], []])
  })

  it('two new sheets with the same name: the later one is renamed everywhere', () => {
    const insert = (id: string, index: number): Mut => ({ id: MUT.insertSheet, params: { unitId, index, sheet: { id, name: 'Data' } } })
    const [l, r] = transform([insert('aaaa1', 1)], [insert('bbbb2', 1)])
    expect(l[0].params.index).toBe(2)
    expect(l[0].params.sheet.name).toBe('Data (aaaa)')
    expect(r[1]).toMatchObject({ id: MUT.renameSheet, params: { subUnitId: 'aaaa1', name: 'Data (aaaa)' } })
  })

  it('sheet reorders against other sheet-order changes fall back to a reload', () => {
    const order: Mut = { id: MUT.orderSheet, params: { unitId, subUnitId, fromOrder: 0, toOrder: 1 } }
    expect(() => transform([order], [order])).toThrow(Untransformable)
  })

  it('defined names, comments and app state are last-writer-wins by key; deletes win', () => {
    const name = (id: string, ref: string): Mut => ({ id: 'formula.mutation.set-defined-name', params: { unitId, id, name: 'Rate', formulaOrRefString: ref } })
    expect(transform([name('n1', 'A1')], [name('n1', 'B1')])).toEqual([[name('n1', 'A1')], []])
    expect(transform([name('n1', 'A1')], [name('n2', 'B1')])[1]).toHaveLength(1)
    const reply: Mut = { id: 'thread-comment.mutation.add-comment', params: { unitId, subUnitId, comment: { id: 'c2', parentId: 'c1' } } }
    const del: Mut = { id: 'thread-comment.mutation.delete-comment', params: { unitId, subUnitId, commentId: 'c1' } }
    expect(transform([reply], [del])).toEqual([[], [del]])
    const print = (v: number): Mut => ({ id: 'print.mutation.set-sheet-settings', params: { unitId, subUnitId, settings: { scale: v } } })
    expect(transform([print(1)], [print(2)])).toEqual([[print(1)], []])
    // Notebooks are keyed per notebook: edits of different notebooks both apply, the same one is last-writer-wins.
    const notebook = (key: string, title: string): Mut => ({ id: 'notebook.mutation.set-notebook', params: { unitId, key, notebook: { id: key, title, blocks: [] } } })
    expect(transform([notebook('nb-1', 'Mine')], [notebook('nb-1', 'Theirs')])).toEqual([[notebook('nb-1', 'Mine')], []])
    expect(transform([notebook('nb-1', 'Mine')], [notebook('nb-2', 'Theirs')])).toEqual([[notebook('nb-1', 'Mine')], [notebook('nb-2', 'Theirs')]])
    // Branch metadata (src/branches) is keyed per branch the same way.
    const branch = (key: string, name: string): Mut => ({ id: 'branches.mutation.set-branch', params: { unitId, key, branch: { id: key, name, baseVersionId: 'v', baseSha256: '', createdAt: 1 } } })
    expect(transform([branch('b-1', 'Mine')], [branch('b-1', 'Theirs')])).toEqual([[branch('b-1', 'Mine')], []])
    expect(transform([branch('b-1', 'Mine')], [branch('b-2', 'Theirs')])).toEqual([[branch('b-1', 'Mine')], [branch('b-2', 'Theirs')]])
  })
})

describe('undo with collaboration (real engines)', () => {
  it('undo reverts only your own edit, at its new position, and never overwrites a later edit by someone else', async () => {
    const engines = [createEngine(), createEngine()]
    const sim = new Sim(engines)
    try {
      const [a, b] = sim.clients
      a.connect()
      b.connect()
      sim.settle()
      const u = a.unitId
      await a.run('sheet.command.set-range-values', { unitId: u, subUnitId: 's1', range: { startRow: 4, endRow: 4, startColumn: 0, endColumn: 1 }, value: [[{ v: 'mine' }, { v: 'shared' }]] })
      sim.settle()
      await b.run('sheet.command.insert-row', { unitId: u, subUnitId: 's1', direction: 0, range: { startRow: 0, endRow: 0, startColumn: 0, endColumn: 11, rangeType: 1 } })
      await b.run('sheet.command.set-range-values', { unitId: u, subUnitId: 's1', range: { startRow: 5, endRow: 5, startColumn: 1, endColumn: 1 }, value: { v: 'theirs' } })
      sim.settle()
      expect(await a.run('univer.command.undo', {})).toBe(true)
      sim.settle()
      const sheet = a.replica.workbook()!.getSheetBySheetId('s1')!
      expect(sheet.getCellRaw(5, 0)).toBeFalsy()
      expect(sheet.getCellRaw(5, 1)?.v).toBe('theirs')
      expect(sheet.getRowCount()).toBe(41)
      expect(b.comparable()).toBe(a.comparable())
    } finally {
      sim.dispose()
      engines.forEach((e) => e.dispose())
    }
  })
})
