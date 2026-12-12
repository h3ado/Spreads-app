import { existsSync, mkdtempSync, readFileSync, rmSync, writeFileSync } from 'node:fs'
import { createServer, type Server } from 'node:http'
import type { AddressInfo } from 'node:net'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { afterEach, beforeEach, describe, expect, it } from 'vitest'
import { UserStore } from '../../server/collab/auth.mjs'
import { CellShadow, HistoryJournal, mapIndex as serverMapIndex, traceCell, unmapIndex, type HistoryRecord } from '../../server/collab/history.mjs'
import { CollabHub, unitIdFor } from '../../server/collab/hub.mjs'
import { createCollabServer } from '../../server/collab/index.mjs'
import { DocStore } from '../../server/collab/store.mjs'
import { mapIndex, type Structural } from '../../src/collab/ot/axis'

type Message = Record<string, any> // eslint-disable-line @typescript-eslint/no-explicit-any

let dir = ''
beforeEach(() => {
  dir = mkdtempSync(join(tmpdir(), 'collab-history-'))
})
afterEach(() => rmSync(dir, { recursive: true, force: true }))

function rig(options: { compactEvery?: number; workbook?: Record<string, unknown> } = {}) {
  const store = new DocStore(dir)
  const users = new UserStore(dir)
  const hub = new CollabHub({ store, users, compactEvery: options.compactEvery ?? 1000 })
  const owner = users.guest({ name: 'Ann', color: '#c0392b' })
  const meta = store.create({ name: 'Book', ownerId: owner.id, workbook: options.workbook ?? { sheetOrder: ['s1'], sheets: { s1: { id: 's1', cellData: { 0: { 0: { v: 'start' } } } } } } })
  const unitId = unitIdFor(meta.id)
  const inbox: Message[] = []
  const session = hub.connect({ send: (m: unknown) => inbox.push(m as Message), close: () => {} }, users.get(owner.id)!)
  session.message({ t: 'hello', docId: meta.id, clientId: 'c-owner' })
  let rev = 0
  let n = 0
  const submit = (...muts: Array<{ id: string; params: Record<string, unknown> }>) => {
    session.message({ t: 'submit', changeId: `ch${++n}`, baseRev: rev, muts: muts.map((m) => ({ ...m, params: { unitId, subUnitId: 's1', ...m.params } })) })
    const ack = inbox.filter((m) => m.t === 'ack').at(-1)
    if (!ack || ack.changeId !== `ch${n}`) throw new Error(`not accepted: ${JSON.stringify(inbox.at(-1))}`)
    rev = ack.rev
    return rev
  }
  const set = (row: number, col: number, cell: Record<string, unknown> | null) => ({ id: 'sheet.mutation.set-range-values', params: { cellValue: { [row]: { [col]: cell } } } })
  const insertRows = (at: number, count = 1) => ({ id: 'sheet.mutation.insert-row', params: { range: { startRow: at, endRow: at + count - 1, startColumn: 0, endColumn: 10 } } })
  const removeRows = (at: number, count = 1) => ({ id: 'sheet.mutation.remove-rows', params: { range: { startRow: at, endRow: at + count - 1, startColumn: 0, endColumn: 10 } } })
  const insertCols = (at: number, count = 1) => ({ id: 'sheet.mutation.insert-col', params: { range: { startRow: 0, endRow: 10, startColumn: at, endColumn: at + count - 1 } } })
  const history = (row: number, col: number) => hub.history(hub.load(meta.id)!).journal.cellHistory({ sheetId: 's1', row, col })
  return { store, users, hub, owner, meta, unitId, inbox, session, submit, set, insertRows, removeRows, insertCols, history }
}

describe('change journal', () => {
  it('appends one cell record per changed cell with rev, server time, author, address, before and after', () => {
    const { submit, set, store, meta, owner } = rig()
    const t0 = Date.now()
    submit(set(0, 0, { v: 'one' }), set(2, 1, { f: '=A1&"!"' }))
    submit(set(0, 0, { v: 'two' }), set(0, 0, { v: 'three' }))
    const lines = readFileSync(store.historyPath(meta.id), 'utf8').trim().split('\n').map((line) => JSON.parse(line))
    expect(lines).toHaveLength(3)
    expect(lines[0]).toMatchObject({ rev: 1, author: owner.id, sheetId: 's1', row: 0, col: 0, kind: 'value', before: { v: 'start' }, after: { v: 'one' } })
    expect(lines[0].time).toBeGreaterThanOrEqual(t0)
    expect(lines[1]).toMatchObject({ rev: 1, row: 2, col: 1, kind: 'formula', before: null, after: { f: '=A1&"!"' } })
    // Two writes to one cell in one change: one record, first before and last after.
    expect(lines[2]).toMatchObject({ rev: 2, before: { v: 'one' }, after: { v: 'three' } })
  })

  it('records format-only changes and clears, and ignores writes that change nothing', () => {
    const { submit, set, history } = rig()
    submit(set(0, 0, { s: { bl: 1 } }))
    submit(set(0, 0, { v: 'start' }))
    submit(set(0, 0, null))
    const changes = history(0, 0).changes
    expect(changes.map((c) => c.kind)).toEqual(['clear', 'format'])
    expect(changes[0]).toMatchObject({ before: { v: 'start' }, after: null })
  })

  it('journals number formats from set.numfmt', () => {
    const { submit, history } = rig()
    submit({ id: 'sheet.mutation.set.numfmt', params: { values: { a: { ranges: [{ startRow: 0, endRow: 0, startColumn: 0, endColumn: 0 }] } }, refMap: { a: { pattern: '0.00%' } } } })
    expect(history(0, 0).changes[0]).toMatchObject({ kind: 'format' })
  })

  it('thins records older than the retention age, keeping newer ones', () => {
    const path = join(dir, 'history.jsonl')
    const day = 86_400_000
    const now = 1_000 * day
    const old: HistoryRecord[] = [
      { rev: 1, time: now - 100 * day, author: 'u', sheetId: 's', row: 0, col: 0, kind: 'value', before: null, after: { v: 1 } },
      { rev: 2, time: now - 91 * day, author: 'u', sheetId: 's', row: 0, col: 0, kind: 'value', before: { v: 1 }, after: { v: 2 } },
      { rev: 3, time: now - 10 * day, author: 'u', sheetId: 's', row: 0, col: 0, kind: 'value', before: { v: 2 }, after: { v: 3 } },
    ]
    writeFileSync(path, old.map((r) => JSON.stringify(r)).join('\n') + '\n')
    const journal = new HistoryJournal(path, { now: () => now })
    expect(journal.thin()).toBe(2)
    expect(readFileSync(path, 'utf8').trim().split('\n')).toHaveLength(1)
    expect(journal.cellHistory({ sheetId: 's', row: 0, col: 0 }).changes.map((c) => c.rev)).toEqual([3])
    // A shorter retention, configurable.
    const strict = new HistoryJournal(path, { now: () => now, maxAgeDays: 5 })
    expect(strict.thin()).toBe(1)
    expect(strict.records()).toEqual([])
  })

  it('survives compaction: the log is cut, the journal is not', () => {
    const { submit, set, session, store, meta, hub, history } = rig({ compactEvery: 2 })
    submit(set(0, 0, { v: 'a' }))
    submit(set(0, 0, { v: 'b' }))
    submit(set(0, 0, { v: 'c' }))
    session.message({ t: 'snapshot', rev: 3, workbook: { sheetOrder: ['s1'], sheets: { s1: { id: 's1', cellData: { 0: { 0: { v: 'c' } } } } } } })
    expect(store.log(meta.id)).toEqual([])
    expect(store.snapshot(meta.id).rev).toBe(3)
    expect(history(0, 0).changes.map((c) => c.after)).toEqual([{ v: 'c' }, { v: 'b' }, { v: 'a' }])
    // A restarted server (fresh hub) reads the same journal.
    const fresh = new CollabHub({ store, users: new UserStore(dir) })
    expect(fresh.history(fresh.load(meta.id)!).journal.cellHistory({ sheetId: 's1', row: 0, col: 0 }).changes).toHaveLength(3)
    submit(set(0, 0, { v: 'd' }))
    expect(history(0, 0).changes[0]).toMatchObject({ before: { v: 'c' }, after: { v: 'd' } })
    expect(hub.stateAt(hub.load(meta.id)!, 1)).toMatchObject({ exact: false, rev: 3 })
  })

  it('journals documents shared before the journal existed (backfill from the log)', () => {
    const { submit, set, store, meta } = rig()
    submit(set(0, 0, { v: 'x' }))
    submit(set(1, 0, { v: 'y' }))
    rmSync(store.historyPath(meta.id))
    const fresh = new CollabHub({ store, users: new UserStore(dir) })
    const { journal } = fresh.history(fresh.load(meta.id)!)
    expect(journal.records().map((r) => r.rev)).toEqual([1, 2])
    expect(existsSync(store.historyPath(meta.id))).toBe(true)
  })
})

describe('following a cell through row and column changes', () => {
  it('maps the current address back through inserts above and to the left', () => {
    const { submit, set, insertRows, insertCols, history } = rig()
    submit(set(3, 2, { v: 'first' }))
    submit(insertRows(0, 2))
    submit(insertCols(1))
    submit(set(5, 3, { v: 'second' }))
    const result = history(5, 3)
    expect(result.changes.map((c) => [c.after, c.row, c.col])).toEqual([[{ v: 'second' }, 5, 3], [{ v: 'first' }, 3, 2]])
    expect(result.born).toBeNull()
    // The old address now holds another cell, with no history of its own.
    expect(history(3, 2).changes).toEqual([])
  })

  it('maps back through deletes above', () => {
    const { submit, set, removeRows, history } = rig()
    submit(set(6, 0, { v: 'kept' }))
    submit(removeRows(1, 3))
    expect(history(3, 0).changes.map((c) => c.row)).toEqual([6])
  })

  it('a cell inserted after the change has no history', () => {
    const { submit, set, insertRows, history } = rig()
    submit(set(2, 0, { v: 'old' }))
    submit(insertRows(2))
    const fresh = history(2, 0)
    expect(fresh.changes).toEqual([])
    expect(fresh.born).toMatchObject({ op: 'insert', axis: 'row', at: 2, rev: 2 })
    expect(history(3, 0).changes[0]).toMatchObject({ after: { v: 'old' } })
  })

  it('deleted and reinserted rows start a new history', () => {
    const { submit, set, insertRows, removeRows, history } = rig()
    submit(set(4, 1, { v: 'gone' }))
    submit(removeRows(4))
    submit(insertRows(4))
    submit(set(4, 1, { v: 'new' }))
    const result = history(4, 1)
    expect(result.changes.map((c) => c.after)).toEqual([{ v: 'new' }])
    expect(result.born).toMatchObject({ op: 'insert', rev: 3 })
  })

  it('follows moved rows', () => {
    const { submit, set, history } = rig()
    submit(set(1, 0, { v: 'mover' }))
    submit({ id: 'sheet.mutation.move-rows', params: { sourceRange: { startRow: 1, endRow: 1, startColumn: 0, endColumn: 5 }, targetRange: { startRow: 5, endRow: 5, startColumn: 0, endColumn: 5 } } })
    // moveMatrixArray: the block goes before row 5 in pre-move coordinates, so it lands on row 4.
    expect(history(4, 0).changes[0]).toMatchObject({ after: { v: 'mover' }, row: 1 })
  })

  it('the shadow moves cells with the structure, so later befores are right', () => {
    const { submit, set, insertRows, history } = rig()
    submit(set(0, 0, { v: 'top' }))
    submit(insertRows(0))
    submit(set(1, 0, { v: 'edited' }))
    expect(history(1, 0).changes[0]).toMatchObject({ before: { v: 'top' }, after: { v: 'edited' } })
  })

  it('the server axis arithmetic matches src/collab/ot/axis.ts, and unmap inverts map', () => {
    let seed = 7
    const rnd = (n: number) => {
      seed = (seed * 1103515245 + 12345) % 2147483648
      return seed % n
    }
    for (let i = 0; i < 400; i++) {
      const kind = (['insert', 'remove', 'move'] as const)[rnd(3)]
      const op: Structural = kind === 'move'
        ? { kind, sheet: 's', axis: 'row', from: rnd(10), count: 1 + rnd(4), to: rnd(16) }
        : { kind, sheet: 's', axis: 'row', at: rnd(10), count: 1 + rnd(4) }
      for (let index = 0; index < 25; index++) {
        const mapped = mapIndex(op, index)
        expect(serverMapIndex(op, index)).toBe(mapped)
        if (mapped !== null) expect(unmapIndex(op, mapped)).toBe(index)
      }
    }
  })

  it('traceCell stops at the revision asked for', () => {
    const records: HistoryRecord[] = [
      { rev: 1, time: 1, author: 'a', sheetId: 's', row: 0, col: 0, kind: 'value', before: null, after: { v: 1 } },
      { rev: 2, time: 2, author: 'a', sheetId: 's', op: 'insert', axis: 'row', at: 0, count: 1 },
    ]
    expect(traceCell(records, { sheetId: 's', row: 0, col: 0, rev: 1 }).changes).toHaveLength(1)
    expect(traceCell(records, { sheetId: 's', row: 0, col: 0 }).born).toMatchObject({ rev: 2 })
  })
})

describe('the cell shadow', () => {
  it('rebuilds the cells at a past revision', () => {
    const { submit, set, insertRows, hub, meta } = rig()
    submit(set(0, 0, { v: 'a' }))
    submit(insertRows(0))
    submit(set(0, 0, { v: 'b' }))
    const doc = hub.load(meta.id)!
    const at1 = hub.stateAt(doc, 1)
    expect(at1.exact).toBe(true)
    expect((at1.workbook as any).sheets.s1.cellData).toEqual({ 0: { 0: { v: 'a' } } }) // eslint-disable-line @typescript-eslint/no-explicit-any
    expect((hub.stateAt(doc, 3).workbook as any).sheets.s1.cellData).toEqual({ 0: { 0: { v: 'b' } }, 1: { 0: { v: 'a' } } }) // eslint-disable-line @typescript-eslint/no-explicit-any
  })

  it('resolves style ids and handles sheets added and removed', () => {
    const shadow = new CellShadow({ sheetOrder: ['s1'], styles: { st: { bl: 1 } }, sheets: { s1: { id: 's1', cellData: { 0: { 0: { v: 1, s: 'st' } } } } } })
    expect(shadow.cell('s1', 0, 0)).toEqual({ v: 1, s: { bl: 1 } })
    const records = shadow.apply([
      { id: 'sheet.mutation.insert-sheet', params: { index: 1, sheet: { id: 's2', name: 'Two', cellData: { 1: { 1: { v: 'x' } } } } } },
      { id: 'sheet.mutation.set-range-values', params: { subUnitId: 's2', cellValue: { 1: { 1: { v: 'y' } } } } },
      { id: 'sheet.mutation.remove-sheet', params: { subUnitId: 's1' } },
    ])
    expect(records.map((r) => ('op' in r ? r.op : r.kind))).toEqual(['insert-sheet', 'value', 'remove-sheet'])
    expect(shadow.workbook().sheetOrder).toEqual(['s2'])
  })
})

describe('history API', () => {
  let server: Server
  let base = ''
  let collab: ReturnType<typeof createCollabServer>
  beforeEach(async () => {
    collab = createCollabServer({ dataDir: dir, log: () => {} })
    server = createServer((req, res) => void collab.handle(req, res).then((handled) => handled || res.writeHead(404).end()))
    await new Promise<void>((resolve) => server.listen(0, '127.0.0.1', resolve))
    base = `http://localhost:${(server.address() as AddressInfo).port}`
  })
  afterEach(async () => {
    collab.close()
    await new Promise((resolve) => server.close(resolve))
  })
  const call = async (path: string, init: { method?: string; body?: unknown; cookie?: string } = {}) => {
    const headers: Record<string, string> = { 'content-type': 'application/json', origin: base }
    if (init.cookie) headers.cookie = init.cookie
    const res = await fetch(base + path, { method: init.method ?? 'GET', headers, body: init.body ? JSON.stringify(init.body) : undefined })
    return { status: res.status, body: await res.json().catch(() => null), cookie: res.headers.get('set-cookie') }
  }
  const signIn = async (name: string) => (await call('/api/collab/auth/guest', { method: 'POST', body: { name } })).cookie!.split(';')[0]

  it('members (viewers too) read a cell history and the changes since a time; others are refused', async () => {
    const owner = await signIn('Owner')
    const doc = (await call('/api/collab/docs', { method: 'POST', cookie: owner, body: { name: 'Book', workbook: { sheetOrder: ['s1'], sheets: { s1: { id: 's1' } } } } })).body
    // A change made through the hub, as a socket would.
    const ownerUser = collab.users.get(collab.store.meta(doc.id)!.ownerId)!
    const session = collab.hub.connect({ send: () => {}, close: () => {} }, ownerUser)
    session.message({ t: 'hello', docId: doc.id, clientId: 'c-owner' })
    session.message({ t: 'submit', changeId: 'a', baseRev: 0, muts: [{ id: 'sheet.mutation.set-range-values', params: { unitId: unitIdFor(doc.id), subUnitId: 's1', cellValue: { 1: { 1: { v: 42 } } } } }] })

    const viewLink = (await call(`/api/collab/docs/${doc.id}/links`, { method: 'POST', cookie: owner, body: { role: 'view' } })).body
    const viewer = await signIn('Viewer')
    const stranger = await signIn('Stranger')
    await call('/api/collab/links/redeem', { method: 'POST', cookie: viewer, body: { token: viewLink.token } })

    const path = `/api/collab/docs/${doc.id}/history?sheet=s1&row=1&col=1`
    const seen = await call(path, { cookie: viewer })
    expect(seen.status).toBe(200)
    expect(seen.body.changes).toHaveLength(1)
    expect(seen.body.changes[0]).toMatchObject({ rev: 1, kind: 'value', before: null, after: { v: 42 }, author: { name: 'Owner' } })
    expect(seen.body.changes[0].author.color).toMatch(/^#/)
    expect((await call(path, { cookie: stranger })).status).toBe(404)
    expect((await call(path)).status).toBe(401)
    expect((await call(`/api/collab/docs/${doc.id}/history?sheet=s1&row=x&col=1`, { cookie: viewer })).status).toBe(400)

    const changes = await call(`/api/collab/docs/${doc.id}/changes?since=0`, { cookie: viewer })
    expect(changes.status).toBe(200)
    expect(changes.body).toMatchObject({ head: 1, baseRev: 0, covered: true, snapshot: null })
    expect((await call(`/api/collab/docs/${doc.id}/changes?since=0&snapshot=1`, { cookie: viewer })).body.snapshot).toMatchObject({ exact: true, rev: 0 })
    expect(changes.body.records).toHaveLength(1)
    expect(Object.values(changes.body.authors)[0]).toMatchObject({ name: 'Owner' })
    expect((await call(`/api/collab/docs/${doc.id}/changes?since=0`, { cookie: stranger })).status).toBe(404)
  })
})
