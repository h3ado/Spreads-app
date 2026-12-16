/**
 * Internet collaboration end to end without a browser: the real relay on loopback, the page's
 * internet module (src/collab/relay/internet.ts) with its browser globals stood in for, the
 * adapter and the real sync client (src/collab/client.ts) over a small map-backed replica.
 * The stand-in WebSocket plays the app's local server (server/collab/relay-proxy.mjs): it
 * records the URL the page asked for and connects to the relay named in it.
 */
import { afterAll, afterEach, beforeAll, describe, expect, it } from 'vitest'
import RealWebSocket from 'ws'
import { CollabClient, type ClientEvents, type LogEntry, type Replica } from '../../src/collab/client'
import type { Mut } from '../../src/collab/ot/types'
import { allFiles, connect, ofType, type Rig, startRelay } from './helpers'

type Message = Record<string, any> // eslint-disable-line @typescript-eslint/no-explicit-any

// ------------------------------------------------------------------ browser stand-ins

const requested: string[] = []
const sockets = new Set<FakeWebSocket>()

class FakeWebSocket {
  static readonly CONNECTING = 0
  static readonly OPEN = 1
  static readonly CLOSING = 2
  static readonly CLOSED = 3
  readyState = 0
  onopen: (() => void) | null = null
  onmessage: ((event: { data: string }) => void) | null = null
  onclose: ((event: { code: number }) => void) | null = null
  onerror: (() => void) | null = null
  private readonly real: RealWebSocket
  /** Tests can hold back or inject frames. */
  intercept: ((data: string) => string | null) | null = null

  constructor(readonly url: string) {
    requested.push(url)
    sockets.add(this)
    const target = new URL(url).searchParams.get('relay') ?? ''
    this.real = new RealWebSocket(target)
    this.real.on('open', () => {
      this.readyState = 1
      this.onopen?.()
    })
    this.real.on('message', (data) => {
      const text = this.intercept ? this.intercept(data.toString()) : data.toString()
      if (text !== null) this.onmessage?.({ data: text })
    })
    this.real.on('close', (code) => {
      this.readyState = 3
      sockets.delete(this)
      this.onclose?.({ code })
    })
    this.real.on('error', () => this.onerror?.())
  }

  send(data: string): void {
    this.real.send(data)
  }

  /** A frame as if from the relay. */
  inject(message: Message): void {
    this.onmessage?.({ data: JSON.stringify(message) })
  }

  close(): void {
    this.real.close()
  }
}

class MemoryStorage {
  private map = new Map<string, string>()
  getItem(key: string) {
    return this.map.get(key) ?? null
  }
  setItem(key: string, value: string) {
    this.map.set(key, String(value))
  }
  removeItem(key: string) {
    this.map.delete(key)
  }
}

const globals = globalThis as unknown as Record<string, unknown>
const saved: Record<string, unknown> = {}
beforeAll(() => {
  for (const key of ['WebSocket', 'location', 'document', 'localStorage', 'sessionStorage']) saved[key] = globals[key]
  globals.WebSocket = FakeWebSocket
  globals.location = { protocol: 'http:', host: 'localhost:5173', origin: 'http://localhost:5173', pathname: '/', hash: '' }
  globals.document = { cookie: `sa_page=${'p'.repeat(43)}` }
  globals.localStorage = new MemoryStorage()
  globals.sessionStorage = new MemoryStorage()
})
afterAll(() => {
  for (const [key, value] of Object.entries(saved)) globals[key] = value
})

let rig: Rig | null = null
afterEach(async () => {
  for (const socket of [...sockets]) socket.close()
  await rig?.close()
  rig = null
  requested.length = 0
})

// ------------------------------------------------------------------ a replica and a page-like binding

const SET = 'sheet.mutation.set-range-values'

class MapReplica implements Replica {
  cells: Record<string, unknown> = {}
  loads = 0
  constructor(readonly unitId: string) {}
  private run(muts: Mut[]) {
    for (const mut of muts) {
      if (mut.id !== SET) continue
      for (const [row, cols] of Object.entries(mut.params.cellValue as Record<string, Record<string, { v: unknown }>>)) for (const [col, cell] of Object.entries(cols)) this.cells[`${mut.params.subUnitId}!${row},${col}`] = cell.v
    }
  }
  apply(muts: Mut[]) { this.run(muts) }
  load(workbook: Record<string, unknown>, entries: LogEntry[]) {
    this.loads++
    this.cells = { ...(workbook.cells as Record<string, unknown>) }
    for (const entry of entries) this.run(entry.muts)
  }
  replay(muts: Mut[]) {
    this.run(muts)
    return muts
  }
  transformHistory() {}
  snapshot() { return { id: this.unitId, cells: { ...this.cells } } }
  hash() { return JSON.stringify(Object.entries(this.cells).sort()) }
}

const set = (unitId: string, row: number, col: number, v: unknown): Mut[] => [{ id: SET, params: { unitId, subUnitId: 's1', cellValue: { [row]: { [col]: { v } } } } }]

interface Peer {
  client: CollabClient
  replica: MapReplica
  session: Awaited<ReturnType<typeof import('../../src/collab/relay/internet')['relaySession']>>
  notices: string[]
  revoked: string[]
  moved: string[]
  closeCodes: number[]
  socket(): FakeWebSocket
}

async function join(access: { relay: string; room: string; token: string; key: string }, name: string): Promise<Peer> {
  const internet = await import('../../src/collab/relay/internet')
  const unitId = `shared-r-${access.room}`
  const replica = new MapReplica(unitId)
  const notices: string[] = []
  const revoked: string[] = []
  const moved: string[] = []
  const closeCodes: number[] = []
  const session = await internet.relaySession({
    access,
    user: { id: `user-${name}`, name, color: '#336699', guest: true },
    unitId,
    docName: () => 'Book',
    onMove: (fragment) => moved.push(fragment),
    onSecurity: (text) => notices.push(text),
  })
  const events: ClientEvents = { notice: (text) => notices.push(text), revoked: (text) => revoked.push(text) }
  const client = new CollabClient(`r-${access.room}`, `tab-${name}-0001`, replica, events)
  let current: FakeWebSocket | null = null
  const before = new Set(sockets)
  const channel = session.channel()
  current = [...sockets].find((s) => !before.has(s)) ?? null
  channel.onopen = () => client.connected((message) => channel.send(message))
  channel.onmessage = (message) => client.receive(message)
  channel.onclose = (code) => {
    closeCodes.push(code)
    client.disconnected()
  }
  await until(() => client.loaded)
  return { client, replica, session, notices, revoked, moved, closeCodes, socket: () => current! }
}

/** A local edit: applied to this replica (as Univer runs it), then handed to the sync client. */
function edit(peer: Peer, row: number, col: number, v: unknown): void {
  const muts = set(peer.replica.unitId, row, col, v)
  peer.replica.apply(muts)
  peer.client.local(muts)
}

async function until(check: () => boolean, timeout = 5000): Promise<void> {
  const deadline = Date.now() + timeout
  while (!check()) {
    if (Date.now() > deadline) throw new Error('timed out')
    await new Promise((r) => setTimeout(r, 10))
  }
}

const settled = (...peers: Peer[]) => until(() => peers.every((p) => p.client.isIdle) && new Set(peers.map((p) => p.client.rev)).size === 1 && new Set(peers.map((p) => p.replica.hash())).size === 1)

async function share(rigUrl: string, cells: Record<string, unknown>, passphrase?: string) {
  const internet = await import('../../src/collab/relay/internet')
  const owned = await internet.createSharedRoom({ relay: rigUrl, name: 'Book', workbook: { cells }, passphrase })
  return { internet, owned }
}

// ------------------------------------------------------------------ tests

describe('internet collaboration through the relay', () => {
  it('two people edit through the relay; the relay stores ciphertext only; no URL the page requests carries a key or token', async () => {
    rig = await startRelay()
    const { internet, owned } = await share(rig.url, { 's1!0,0': 'MARKER-SNAPSHOT-7d3f' })
    const ann = await join(internet.accessFor(owned.room)!, 'Ann')
    expect(ann.client.role).toBe('owner')
    expect(ann.replica.cells['s1!0,0']).toBe('MARKER-SNAPSHOT-7d3f')
    const links = internet.shareLinks(owned)
    const link = internet.parseRelayLink(links.edit)!
    const bob = await join({ relay: link.relay, room: link.room, token: link.token, key: await internet.keyOfLink(link) }, 'Bob')
    expect(bob.client.role).toBe('edit')
    expect(bob.replica.cells['s1!0,0']).toBe('MARKER-SNAPSHOT-7d3f')

    edit(ann, 1, 0, 'MARKER-ANN-91c2')
    edit(bob, 2, 0, 'MARKER-BOB-44aa')
    await settled(ann, bob)
    expect(ann.replica.cells).toEqual(bob.replica.cells)
    expect(bob.replica.cells['s1!1,0']).toBe('MARKER-ANN-91c2')
    // Presence: each learns the other's self-declared name.
    await until(() => ann.client && ann.session.adapter.peers().some((p) => p.user.name === 'Bob'))
    await until(() => bob.session.adapter.peers().some((p) => p.user.name === 'Ann'))

    // Compaction: the snapshot the client sends is encrypted too.
    ann.client.receive({ t: 'compact' })
    await until(() => rig!.relay.store.snapshot(owned.room)!.seq === ann.client.rev)

    const stored = allFiles(rig.dir)
    for (const marker of ['MARKER', 'Ann', 'Bob', 'Book', 's1!']) expect(stored).not.toContain(marker)
    for (const secret of [owned.key, owned.ownerToken, owned.writeToken, owned.readToken]) expect(stored).not.toContain(secret)

    expect(requested.length).toBeGreaterThanOrEqual(4)
    for (const url of requested) {
      expect(url).not.toContain('#')
      expect(url.startsWith('ws://localhost:5173/api/collab/relay?')).toBe(true)
      for (const secret of [owned.key, owned.ownerToken, owned.writeToken, owned.readToken]) expect(url).not.toContain(secret)
      expect(url).not.toMatch(/[?&](k|kp|t|token|key)=/)
    }
    expect(ann.session.adapter.stats).toEqual({ rejectedTamper: 0, rejectedReplay: 0, rejectedInvalid: 0 })
  })

  it('refuses a replayed message and a tampered one (then reloads the relay\'s state)', async () => {
    rig = await startRelay()
    const { internet, owned } = await share(rig.url, {})
    const ann = await join(internet.accessFor(owned.room)!, 'Ann')
    const link = internet.parseRelayLink(internet.shareLinks(owned).edit)!
    const bob = await join({ relay: link.relay, room: link.room, token: link.token, key: link.key! }, 'Bob')
    // Bob keeps a copy of every op he receives.
    const ops: Message[] = []
    bob.socket().intercept = (data) => {
      const message = JSON.parse(data)
      if (message.t === 'op') ops.push(message)
      return data
    }
    edit(ann, 0, 0, 1)
    await settled(ann, bob)
    edit(ann, 0, 0, 2)
    await settled(ann, bob)
    expect(bob.replica.cells['s1!0,0']).toBe(2)

    // Replay: the first op again (same position), and at a new position (fails its tag).
    bob.socket().inject(ops[0])
    await until(() => bob.session.adapter.stats.rejectedReplay === 1)
    expect(bob.replica.cells['s1!0,0']).toBe(2)
    const loadsBefore = bob.replica.loads
    bob.socket().inject({ ...ops[0], seq: bob.client.rev + 1 })
    await until(() => bob.session.adapter.stats.rejectedTamper === 1)
    await until(() => bob.replica.loads > loadsBefore && bob.client.isIdle)
    expect(bob.replica.cells['s1!0,0']).toBe(2)

    // Tamper: a flipped bit at the right position.
    const ct = ops[1].ct as string
    const flipped = ct.slice(0, 20) + (ct[20] === 'A' ? 'B' : 'A') + ct.slice(21)
    bob.socket().inject({ t: 'op', seq: bob.client.rev + 1, ct: flipped })
    await until(() => bob.session.adapter.stats.rejectedTamper === 2)
    await settled(ann, bob)
    expect(bob.notices.join('\n')).toMatch(/integrity check/)
  })

  it('a view-only link cannot edit: the change is refused by the relay and undone locally', async () => {
    rig = await startRelay()
    const { internet, owned } = await share(rig.url, { 's1!0,0': 'kept' })
    const ann = await join(internet.accessFor(owned.room)!, 'Ann')
    const link = internet.parseRelayLink(internet.shareLinks(owned).view)!
    const viewer = await join({ relay: link.relay, room: link.room, token: link.token, key: link.key! }, 'Vic')
    expect(viewer.client.role).toBe('view')
    // The page blocks viewers' edits before they run; this goes around that, as a modified page would.
    viewer.client.role = 'edit'
    edit(viewer, 0, 0, 'overwritten')
    await until(() => viewer.replica.loads >= 2 && viewer.client.isIdle)
    expect(viewer.replica.cells['s1!0,0']).toBe('kept')
    expect(ann.replica.cells['s1!0,0']).toBe('kept')
    expect(rig.relay.store.log(owned.room)).toEqual([])
  })

  it('a passphrase protects the key in the link', async () => {
    rig = await startRelay()
    const { internet, owned } = await share(rig.url, { 's1!0,0': 'secret' }, 'open sesame')
    const url = internet.shareLinks(owned).edit
    expect(url).not.toContain(owned.key)
    const link = internet.parseRelayLink(url)!
    expect(link.key).toBeUndefined()
    await expect(internet.keyOfLink(link)).rejects.toThrow(/passphrase/)
    await expect(internet.keyOfLink(link, 'wrong')).rejects.toThrow(/Wrong passphrase/)
    const bob = await join({ relay: link.relay, room: link.room, token: link.token, key: await internet.keyOfLink(link, 'open sesame') }, 'Bob')
    expect(bob.replica.cells['s1!0,0']).toBe('secret')
  })

  it('rotate link moves connected people to a new room; old links stop working; stop sharing ends the room', async () => {
    rig = await startRelay()
    const { internet, owned } = await share(rig.url, { 's1!0,0': 'v1' })
    const ann = await join(internet.accessFor(owned.room)!, 'Ann')
    const old = internet.parseRelayLink(internet.shareLinks(owned).edit)!
    const bob = await join({ relay: old.relay, room: old.room, token: old.token, key: old.key! }, 'Bob')
    await until(() => ann.session.adapter.connectedPeers().length === 1)

    const next = await internet.rotateRoom(owned, ann.replica.snapshot() as Record<string, unknown>)
    for (const peer of ann.session.adapter.connectedPeers()) await ann.session.adapter.sendMove(peer.sid, internet.moveFragment(next, peer.role))
    await until(() => bob.moved.length === 1)
    const moved = internet.parseRelayLink(bob.moved[0])!
    expect(moved.room).toBe(next.room)
    expect(moved.token).toBe(next.writeToken)
    await internet.deleteRoom(owned)
    await until(() => bob.revoked.length === 1)
    expect(internet.ownedRoom(owned.room)).toBeNull()

    // The old link no longer opens anything; the new one does, with the workbook as it was.
    const probe = await connect(rig.url)
    probe.send({ t: 'auth', room: old.room, token: old.token })
    await probe.next(ofType('denied'))
    const bob2 = await join({ relay: moved.relay, room: moved.room, token: moved.token, key: moved.key! }, 'Bob')
    expect(bob2.replica.cells['s1!0,0']).toBe('v1')

    // Stop sharing the new room: Bob is told, the room's files are gone.
    await internet.deleteRoom(next)
    await until(() => bob2.revoked.length === 1)
    expect(bob2.revoked[0]).toMatch(/stopped sharing/)
    expect(rig.relay.store.count()).toBe(0)
  })
})
