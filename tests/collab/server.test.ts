import { mkdtempSync, readFileSync, rmSync } from 'node:fs'
import { createServer, type Server } from 'node:http'
import type { AddressInfo } from 'node:net'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { afterEach, beforeEach, describe, expect, it } from 'vitest'
import WebSocket from 'ws'
import { hashPassword, readSessionCookie, sessionCookie, UserStore, verifyPassword } from '../../server/collab/auth.mjs'
import { CollabHub, unitIdFor } from '../../server/collab/hub.mjs'
import { createCollabServer } from '../../server/collab/index.mjs'

/** The page token both halves of which a browser page would send (server/page-token.mjs). */
const PAGE = 'p'.repeat(43)
import { DocStore, roleFor } from '../../server/collab/store.mjs'
import { createEngine, Sim } from './sim'

type Message = Record<string, any> // eslint-disable-line @typescript-eslint/no-explicit-any

let dir = ''
beforeEach(() => {
  dir = mkdtempSync(join(tmpdir(), 'collab-server-'))
})
afterEach(() => rmSync(dir, { recursive: true, force: true }))

/** A hub with one document and a connection helper that records what each connection receives. */
function rig(compactEvery = 1000) {
  const store = new DocStore(dir)
  const users = new UserStore(dir)
  const hub = new CollabHub({ store, users, compactEvery })
  const owner = users.guest({ name: 'Owner' })
  const meta = store.create({ name: 'Book', ownerId: owner.id, workbook: { sheetOrder: ['s1'], sheets: { s1: { id: 's1' } } } })
  const unitId = unitIdFor(meta.id)
  const join = (user: { id: string }) => {
    const inbox: Message[] = []
    const conn = { send: (m: unknown) => inbox.push(m as Message), close: () => inbox.push({ t: 'closed' }) }
    const session = hub.connect(conn, users.get(user.id)!)
    session.message({ t: 'hello', docId: meta.id, clientId: `c-${user.id.slice(-6)}` })
    return { inbox, send: (m: Message) => session.message(m), close: () => session.close() }
  }
  const grant = (role: 'view' | 'edit', options: { expiresInHours?: number } = {}) => {
    const user = users.guest({ name: role })
    const fresh = store.meta(meta.id)!
    const { link } = store.addLink(fresh, { role, createdBy: owner.id, ...options })
    fresh.grants.push({ userId: user.id, linkId: link.id, at: '' })
    store.saveMeta(fresh)
    return { user, link }
  }
  const mut = (v: unknown) => ({ id: 'sheet.mutation.set-range-values', params: { unitId, subUnitId: 's1', cellValue: { 0: { 0: { v } } } } })
  return { store, users, hub, owner, meta, unitId, join, grant, mut }
}

describe('protocol and ordering', () => {
  it('orders changes, acknowledges the sender, broadcasts to the others and persists the log', () => {
    const { join, owner, grant, mut, store, meta } = rig()
    const a = join(owner)
    const b = join(grant('edit').user)
    expect(a.inbox[0]).toMatchObject({ t: 'welcome', role: 'owner', rev: 0, mode: 'full' })
    a.send({ t: 'submit', changeId: 'x1', baseRev: 0, muts: [mut(1)] })
    expect(a.inbox.find((m) => m.t === 'ack')).toEqual({ t: 'ack', changeId: 'x1', rev: 1 })
    expect(b.inbox.find((m) => m.t === 'op')).toMatchObject({ rev: 1, changeId: 'x1' })
    // b had not seen revision 1: its change is stale and must be rebased.
    b.send({ t: 'submit', changeId: 'y1', baseRev: 0, muts: [mut(2)] })
    expect(b.inbox.at(-1)).toEqual({ t: 'stale', changeId: 'y1', head: 1 })
    b.send({ t: 'submit', changeId: 'y1', baseRev: 1, muts: [mut(2)] })
    expect(b.inbox.at(-1)).toEqual({ t: 'ack', changeId: 'y1', rev: 2 })
    // Sent again after a reconnect: acknowledged, not applied twice.
    b.send({ t: 'submit', changeId: 'y1', baseRev: 2, muts: [mut(2)] })
    expect(b.inbox.at(-1)).toEqual({ t: 'ack', changeId: 'y1', rev: 2 })
    expect(store.log(meta.id).map((e: { rev: number }) => e.rev)).toEqual([1, 2])
  })

  it('a reconnecting client gets only what it missed', () => {
    const { join, owner, mut, hub, users, meta } = rig()
    const a = join(owner)
    for (let i = 0; i < 3; i++) a.send({ t: 'submit', changeId: `c${i}`, baseRev: i, muts: [mut(i)] })
    const inbox: Message[] = []
    hub.connect({ send: (m: unknown) => inbox.push(m as Message), close: () => {} }, users.get(owner.id)!).message({ t: 'hello', docId: meta.id, clientId: 'again', rev: 1 })
    expect(inbox[0]).toMatchObject({ mode: 'catchup', rev: 3 })
    expect(inbox[0].ops.map((e: { rev: number }) => e.rev)).toEqual([2, 3])
  })

  it('refuses mutations for another workbook and things that are not mutations', () => {
    const { join, owner } = rig()
    const a = join(owner)
    a.send({ t: 'submit', changeId: 'z', baseRev: 0, muts: [{ id: 'sheet.mutation.set-range-values', params: { unitId: 'other' } }] })
    expect(a.inbox.at(-1)).toMatchObject({ t: 'reject', reason: 'invalid' })
    a.send({ t: 'submit', changeId: 'z2', baseRev: 0, muts: [{ id: 'sheet.command.remove-sheet', params: {} }] })
    expect(a.inbox.at(-1)).toMatchObject({ t: 'reject', reason: 'invalid' })
  })

  it('view role: the server rejects every change, presence still flows', () => {
    const { join, owner, grant, mut, store, meta } = rig()
    const a = join(owner)
    const viewer = join(grant('view').user)
    expect(viewer.inbox[0]).toMatchObject({ t: 'welcome', role: 'view' })
    viewer.send({ t: 'submit', changeId: 'v1', baseRev: 0, muts: [mut('nope')] })
    expect(viewer.inbox.at(-1)).toMatchObject({ t: 'reject', reason: 'view-only' })
    expect(store.log(meta.id)).toHaveLength(0)
    viewer.send({ t: 'presence', sheetId: 's1', ranges: [{ startRow: 1, endRow: 1, startColumn: 1, endColumn: 1 }], cell: { row: 1, column: 1 } })
    expect(a.inbox.at(-1)).toMatchObject({ t: 'presence', peer: { role: 'view', cell: { row: 1, column: 1 } } })
  })

  it('revoking a link closes the connections that used it', () => {
    const { join, grant, store, meta, hub } = rig()
    const { user, link } = grant('edit')
    const b = join(user)
    const fresh = store.meta(meta.id)!
    fresh.links.find((l: { id: string }) => l.id === link.id)!.revoked = true
    store.saveMeta(fresh)
    hub.reauthorize(meta.id)
    expect(b.inbox.slice(-2)).toEqual([expect.objectContaining({ t: 'revoked' }), { t: 'closed' }])
    expect(roleFor(store.meta(meta.id)!, user.id)).toBeNull()
  })

  it('an expired link gives no access', () => {
    const { grant, store, meta } = rig()
    const { user, link } = grant('edit', { expiresInHours: 1 })
    expect(roleFor(store.meta(meta.id)!, user.id)).toBe('edit')
    const fresh = store.meta(meta.id)!
    fresh.links.find((l: { id: string }) => l.id === link.id)!.expires = new Date(Date.now() - 1000).toISOString()
    store.saveMeta(fresh)
    expect(roleFor(store.meta(meta.id)!, user.id)).toBeNull()
  })

  it('asks an editor for a snapshot once the log is long, and compacts the log into it', () => {
    const { join, owner, mut, store, meta } = rig(3)
    const a = join(owner)
    for (let i = 0; i < 3; i++) a.send({ t: 'submit', changeId: `c${i}`, baseRev: i, muts: [mut(i)] })
    expect(a.inbox.find((m) => m.t === 'compact')).toEqual({ t: 'compact', rev: 3 })
    a.send({ t: 'snapshot', rev: 3, workbook: { compacted: true } })
    expect(store.snapshot(meta.id)).toEqual({ rev: 3, workbook: { compacted: true } })
    expect(store.log(meta.id)).toEqual([])
  })

  it('a comment that @mentions someone notifies them', () => {
    const { join, owner, grant, unitId } = rig()
    const a = join(owner)
    const { user } = grant('edit')
    const b = join(user)
    a.send({ t: 'submit', changeId: 'm', baseRev: 0, muts: [{ id: 'thread-comment.mutation.add-comment', params: { unitId, subUnitId: 's1', comment: { id: 'c1', ref: 'B2', mentions: [user.id], text: { dataStream: '@edit look\r\n' } } } }] })
    expect(b.inbox.find((m) => m.t === 'notify')?.notification).toMatchObject({ commentId: 'c1', ref: 'B2', text: '@edit look', from: { name: 'Owner' } })
  })
})

describe('accounts and sessions', () => {
  it('hashes passwords with salted scrypt', async () => {
    const one = await hashPassword('correct horse')
    const two = await hashPassword('correct horse')
    expect(one).toMatch(/^scrypt\$16384\$8\$1\$/)
    expect(one).not.toBe(two)
    expect(await verifyPassword('correct horse', one)).toBe(true)
    expect(await verifyPassword('wrong', one)).toBe(false)
  })

  it('stores only hashes on disk', async () => {
    const users = new UserStore(dir)
    const user = await users.register({ name: 'Ada', password: 'analytical' })
    const token = users.createSession(user.id)
    const files = readFileSync(join(dir, 'users.json'), 'utf8') + readFileSync(join(dir, 'sessions.json'), 'utf8')
    expect(files).not.toContain('analytical')
    expect(files).not.toContain(token)
    expect(users.userForToken(token)?.name).toBe('Ada')
    await expect(users.register({ name: 'ada', password: 'whatever1' })).rejects.toThrow(/taken/)
    await expect(users.login({ name: 'Ada', password: 'nope-nope' })).rejects.toThrow(/not recognised/)
  })

  it('session cookies are HttpOnly, SameSite=Strict and scoped to the API', () => {
    const cookie = sessionCookie('t'.repeat(43))
    expect(cookie).toContain('HttpOnly')
    expect(cookie).toContain('SameSite=Strict')
    expect(cookie).toContain('Path=/api/collab')
    expect(cookie).not.toContain('Secure')
    expect(sessionCookie('t'.repeat(43), { secure: true })).toContain('Secure')
    expect(readSessionCookie(`a=b; sa_collab=${'t'.repeat(43)}`)).toBe('t'.repeat(43))
  })
})

describe('HTTP and WebSocket server', () => {
  let server: Server
  let base = ''
  let collab: ReturnType<typeof createCollabServer>
  beforeEach(async () => {
    collab = createCollabServer({ dataDir: dir, log: () => {} })
    server = createServer((req, res) => void collab.handle(req, res).then((handled) => handled || res.writeHead(404).end()))
    collab.attach(server)
    await new Promise<void>((resolve) => server.listen(0, '127.0.0.1', resolve))
    base = `http://localhost:${(server.address() as AddressInfo).port}`
  })
  afterEach(async () => {
    collab.close()
    await new Promise((resolve) => server.close(resolve))
  })

  const call = async (path: string, init: { method?: string; body?: unknown; cookie?: string; origin?: string | null } = {}) => {
    const headers: Record<string, string> = { 'content-type': 'application/json' }
    if (init.origin !== null) headers.origin = init.origin ?? base
    if (init.cookie) headers.cookie = init.cookie
    const res = await fetch(base + path, { method: init.method ?? 'GET', headers, body: init.body ? JSON.stringify(init.body) : undefined })
    return { status: res.status, body: await res.json().catch(() => null), cookie: res.headers.get('set-cookie') }
  }

  it('signs in, shares, makes and revokes a view link; refuses other origins', async () => {
    expect((await call('/api/collab/auth/guest', { method: 'POST', body: { name: 'X' }, origin: 'http://evil.example' })).status).toBe(403)
    const owner = await call('/api/collab/auth/register', { method: 'POST', body: { name: 'Owner', password: 'password1' } })
    expect(owner.cookie).toMatch(/HttpOnly; SameSite=Strict/)
    const ownerCookie = owner.cookie!.split(';')[0]
    const doc = await call('/api/collab/docs', { method: 'POST', cookie: ownerCookie, body: { name: 'Budget', workbook: { sheetOrder: [], sheets: {} } } })
    expect(doc.body).toMatchObject({ name: 'Budget', role: 'owner' })
    const link = await call(`/api/collab/docs/${doc.body.id}/links`, { method: 'POST', cookie: ownerCookie, body: { role: 'view', expiresInHours: 24 } })
    expect(link.body.token).toMatch(/^[\w-]{22}$/)
    const guest = await call('/api/collab/auth/guest', { method: 'POST', body: { name: 'Guest' } })
    const guestCookie = guest.cookie!.split(';')[0]
    expect((await call(`/api/collab/docs/${doc.body.id}`, { cookie: guestCookie })).status).toBe(404)
    expect((await call('/api/collab/links/redeem', { method: 'POST', cookie: guestCookie, body: { token: link.body.token } })).body).toMatchObject({ docId: doc.body.id, role: 'view' })
    expect((await call('/api/collab/docs', { cookie: guestCookie })).body.docs).toHaveLength(1)
    expect((await call(`/api/collab/docs/${doc.body.id}/links`, { cookie: guestCookie })).status).toBe(403)

    // The view-only guest's socket: changes are refused by the server.
    const ws = new WebSocket(`${base.replace('http', 'ws')}/api/collab?page=${PAGE}`, { headers: { origin: base, cookie: `${guestCookie}; sa_page=${PAGE}` } })
    const inbox: Message[] = []
    ws.on('message', (data) => inbox.push(JSON.parse(data.toString())))
    await new Promise((resolve) => ws.on('open', resolve))
    ws.send(JSON.stringify({ t: 'hello', docId: doc.body.id, clientId: 'guest-tab' }))
    await waitFor(() => inbox.length > 0)
    expect(inbox[0]).toMatchObject({ t: 'welcome', role: 'view' })
    ws.send(JSON.stringify({ t: 'submit', changeId: 'g1', baseRev: 0, muts: [{ id: 'sheet.mutation.set-range-values', params: { unitId: unitIdFor(doc.body.id) } }] }))
    await waitFor(() => inbox.some((m) => m.t === 'reject'))
    expect(inbox.find((m) => m.t === 'reject')).toMatchObject({ reason: 'view-only' })

    const links = await call(`/api/collab/docs/${doc.body.id}/links`, { cookie: ownerCookie })
    expect(links.body.links[0]).not.toHaveProperty('tokenHash')
    await call(`/api/collab/docs/${doc.body.id}/links/${links.body.links[0].id}/revoke`, { method: 'POST', cookie: ownerCookie })
    await waitFor(() => inbox.some((m) => m.t === 'revoked'))
    expect((await call('/api/collab/links/redeem', { method: 'POST', cookie: guestCookie, body: { token: link.body.token } })).status).toBe(410)
    ws.close()
  })

  it('refuses sockets without a session, from another origin, or without the page token', async () => {
    const status = (headers: Record<string, string>, query = `?page=${PAGE}`) => new Promise<number>((resolve) => {
      const ws = new WebSocket(`${base.replace('http', 'ws')}/api/collab${query}`, { headers: { cookie: `sa_page=${PAGE}`, ...headers } })
      ws.on('unexpected-response', (_req, res) => resolve(res.statusCode ?? 0))
      ws.on('open', () => resolve(101))
      ws.on('error', () => {})
    })
    expect(await status({ origin: base })).toBe(401)
    expect(await status({ origin: 'http://evil.example' })).toBe(403)
    // The script sandbox shares the origin and cookies but cannot read the page token (server/page-token.mjs).
    const owner = await call('/api/collab/auth/register', { method: 'POST', body: { name: 'TokenCheck', password: 'correct horse battery' } })
    const session = owner.cookie!.split(';')[0]
    expect(await status({ origin: base, cookie: `${session}; sa_page=${PAGE}` })).toBe(101)
    expect(await status({ origin: base, cookie: `${session}; sa_page=${PAGE}` }, '')).toBe(403)
    expect(await status({ origin: base, cookie: session })).toBe(403)
    expect(await status({ origin: base, cookie: `${session}; sa_page=${PAGE}` }, `?page=${PAGE.replace(/^./, 'z')}`)).toBe(403)
  })
})

describe('offline and reconnect', () => {
  it('queues changes while disconnected, counts them, and rebases them on reconnect', async () => {
    const engines = [createEngine(), createEngine()]
    const sim = new Sim(engines)
    try {
      const [a, b] = sim.clients
      a.connect()
      b.connect()
      sim.settle()
      const u = a.unitId
      a.disconnect()
      expect(a.client.status().connection).toBe('reconnecting')
      await a.run('sheet.command.set-range-values', { unitId: u, subUnitId: 's1', range: { startRow: 3, endRow: 3, startColumn: 0, endColumn: 0 }, value: { v: 'offline 1' } })
      await a.run('sheet.command.set-range-values', { unitId: u, subUnitId: 's1', range: { startRow: 4, endRow: 4, startColumn: 0, endColumn: 0 }, value: { v: 'offline 2' } })
      expect(a.client.status().waiting).toBe(2)
      await b.run('sheet.command.insert-row', { unitId: u, subUnitId: 's1', direction: 0, range: { startRow: 0, endRow: 1, startColumn: 0, endColumn: 11, rangeType: 1 } })
      sim.settle()
      a.connect()
      sim.settle()
      expect(a.client.status().waiting).toBe(0)
      const sheet = b.replica.workbook()!.getSheetBySheetId('s1')!
      expect(sheet.getCellRaw(5, 0)?.v).toBe('offline 1')
      expect(sheet.getCellRaw(6, 0)?.v).toBe('offline 2')
      expect(a.comparable()).toBe(b.comparable())
    } finally {
      sim.dispose()
      engines.forEach((e) => e.dispose())
    }
  })
})

async function waitFor(check: () => boolean, ms = 3000): Promise<void> {
  const end = Date.now() + ms
  while (!check()) {
    if (Date.now() > end) throw new Error('Timed out.')
    await new Promise((resolve) => setTimeout(resolve, 10))
  }
}
