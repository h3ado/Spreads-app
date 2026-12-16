import { readFileSync } from 'node:fs'
import { join } from 'node:path'
import { afterEach, describe, expect, it } from 'vitest'
import { relayConfig, RelayConfigError } from '../../server/relay/config.mjs'
import { allFiles, connect, makeRoom, ofType, type Rig, startRelay } from './helpers'

let rig: Rig | null = null
afterEach(async () => {
  await rig?.close()
  rig = null
})

describe('relay configuration', () => {
  it('refuses a non-loopback bind without TLS unless RELAY_ALLOW_INSECURE=1, with a loud warning', () => {
    expect(() => relayConfig({ RELAY_HOST: '0.0.0.0' })).toThrow(RelayConfigError)
    expect(() => relayConfig({ RELAY_HOST: '203.0.113.5' })).toThrow(/without TLS/)
    expect(() => relayConfig({ RELAY_HOST: '192.168.1.10' })).toThrow(/without TLS/)
    const insecure = relayConfig({ RELAY_HOST: '0.0.0.0', RELAY_ALLOW_INSECURE: '1' })
    expect(insecure.warnings.join('\n')).toMatch(/WITHOUT TLS/)
    for (const host of ['127.0.0.1', 'localhost', '::1', '[::1]', '127.0.0.2']) expect(relayConfig({ RELAY_HOST: host }).host).toBe(host)
    expect(relayConfig({}).host).toBe('127.0.0.1')
  })

  it('reads flags as well as the environment and checks values', () => {
    const config = relayConfig({}, ['--port=9443', '--max-rooms=3', '--open-rooms'])
    expect(config.port).toBe(9443)
    expect(config.maxRooms).toBe(3)
    expect(config.openRooms).toBe(true)
    expect(() => relayConfig({ RELAY_MAX_ROOMS: 'lots' })).toThrow(/RELAY_MAX_ROOMS/)
    expect(() => relayConfig({ RELAY_ADMIN_TOKEN: 'short' })).toThrow(/at least 16/)
    expect(() => relayConfig({ RELAY_TLS_CERT: 'cert.pem' })).toThrow(/both/)
    expect(relayConfig({}).warnings.join(' ')).toMatch(/nobody can create rooms/)
  })
})

describe('relay rooms and authentication', () => {
  it('answers /health with nothing but ok, and 404 elsewhere', async () => {
    rig = await startRelay()
    const http = rig.url.replace('ws:', 'http:')
    const health = await fetch(`${http}/health`)
    expect(health.status).toBe(200)
    expect(await health.json()).toEqual({ ok: true })
    expect((await fetch(`${http}/rooms`)).status).toBe(404)
  })

  it('needs authentication first, and closes a connection that never authenticates', async () => {
    rig = await startRelay({}, { authTimeoutMs: 200 })
    const client = await connect(rig.url)
    client.send({ t: 'submit', base: 0, dk: 'abcdefgh', ct: 'AAAA' })
    expect(await client.next(ofType('error'))).toMatchObject({ code: 'auth-first' })
    expect((await client.closed).code).toBe(4401)
  })

  it('refuses a wrong token and an unknown room with the same answer', async () => {
    rig = await startRelay()
    const { room } = await makeRoom(rig)
    for (const attempt of [{ room, token: 'x'.repeat(43) }, { room: '0'.repeat(32), token: 'x'.repeat(43) }, { room, token: 'short' }]) {
      const client = await connect(rig.url)
      client.send({ t: 'auth', ...attempt })
      const denied = await client.next(ofType('denied'))
      expect(denied.code).toBe('auth')
      expect((await client.closed).code).toBe(4403)
    }
  })

  it('creates rooms only with the admin token unless rooms are open', async () => {
    rig = await startRelay({ RELAY_OPEN_ROOMS: '', RELAY_ADMIN_TOKEN: 'admin-token-0123456789' })
    const nobody = await connect(rig.url)
    nobody.send({ t: 'create' })
    expect(await nobody.next(ofType('denied'))).toMatchObject({ code: 'admin' })
    const wrong = await connect(rig.url)
    wrong.send({ t: 'create', admin: 'admin-token-wrong' })
    expect(await wrong.next(ofType('denied'))).toMatchObject({ code: 'admin' })
    const admin = await connect(rig.url)
    admin.send({ t: 'create', admin: 'admin-token-0123456789' })
    const created = await admin.next(ofType('created'))
    expect(created.room).toMatch(/^[0-9a-f]{32}$/)
    expect(created.tokens.owner).toMatch(/^[A-Za-z0-9_-]{43}$/)
    expect(new Set([created.tokens.owner, created.tokens.write, created.tokens.read]).size).toBe(3)
  })

  it('a room is not open to writers or readers until its owner uploaded the first snapshot', async () => {
    rig = await startRelay()
    const owner = await connect(rig.url)
    owner.send({ t: 'create' })
    const { room, tokens } = await owner.next(ofType('created'))
    const early = await connect(rig.url)
    early.send({ t: 'auth', room, token: tokens.write })
    await early.next(ofType('denied'))
    owner.send({ t: 'snapshot', seq: 0, ct: 'Zmlyc3Q' })
    await owner.next(ofType('snapshot-ok'))
    const later = await connect(rig.url)
    later.send({ t: 'auth', room, token: tokens.write })
    expect(await later.next(ofType('welcome'))).toMatchObject({ role: 'edit', head: 0, mode: 'full', snapshot: { seq: 0, ct: 'Zmlyc3Q' }, entries: [] })
  })

  it('orders changes: ack to the sender, op to the others, stale for an old base, dedupe by key', async () => {
    rig = await startRelay()
    const { room, tokens } = await makeRoom(rig)
    const a = await connect(rig.url)
    a.send({ t: 'auth', room, token: tokens.write })
    await a.next(ofType('welcome'))
    const b = await connect(rig.url)
    b.send({ t: 'auth', room, token: tokens.write })
    await b.next(ofType('welcome'))
    a.send({ t: 'submit', base: 0, dk: 'change-a1', ct: 'QUFBQQ' })
    expect(await a.next(ofType('ack'))).toEqual({ t: 'ack', dk: 'change-a1', seq: 1 })
    expect(await b.next(ofType('op'))).toEqual({ t: 'op', seq: 1, ct: 'QUFBQQ' })
    b.send({ t: 'submit', base: 0, dk: 'change-b1', ct: 'QkJCQg' })
    expect(await b.next(ofType('stale'))).toMatchObject({ head: 1 })
    a.send({ t: 'submit', base: 0, dk: 'change-a1', ct: 'QUFBQQ' })
    expect(await a.next(ofType('ack'))).toEqual({ t: 'ack', dk: 'change-a1', seq: 1 })
    b.send({ t: 'submit', base: 5, dk: 'change-b2', ct: 'QkJCQg' })
    expect(await b.next(ofType('reject'))).toMatchObject({ reason: 'bad-revision' })
    // A reconnect catches up from where it was.
    const c = await connect(rig.url)
    c.send({ t: 'auth', room, token: tokens.read, since: 0 })
    expect(await c.next(ofType('welcome'))).toMatchObject({ mode: 'catchup', head: 1, entries: [{ seq: 1, ct: 'QUFBQQ' }] })
  })

  it('a read-only token can neither write nor send snapshots', async () => {
    rig = await startRelay()
    const { room, tokens } = await makeRoom(rig)
    const reader = await connect(rig.url)
    reader.send({ t: 'auth', room, token: tokens.read })
    expect(await reader.next(ofType('welcome'))).toMatchObject({ role: 'view' })
    reader.send({ t: 'submit', base: 0, dk: 'reader-1', ct: 'QUFBQQ' })
    expect(await reader.next(ofType('reject'))).toMatchObject({ reason: 'view-only' })
    reader.send({ t: 'snapshot', seq: 0, ct: 'QUFBQQ' })
    expect(await reader.next(ofType('error'))).toMatchObject({ code: 'view-only' })
    reader.send({ t: 'delete' })
    expect(await reader.next(ofType('error'))).toMatchObject({ code: 'owner-only' })
    reader.send({ t: 'rotate' })
    expect(await reader.next(ofType('error'))).toMatchObject({ code: 'owner-only' })
    expect(rig.relay.store.log(room)).toEqual([])
  })

  it('forwards ephemeral messages with the sender id, to one peer or all, never storing them', async () => {
    rig = await startRelay()
    const { room, tokens } = await makeRoom(rig)
    const [a, b, c] = await Promise.all([connect(rig.url), connect(rig.url), connect(rig.url)])
    for (const client of [a, b, c]) client.send({ t: 'auth', room, token: tokens.read })
    const [wa, wb] = [await a.next(ofType('welcome')), await b.next(ofType('welcome'))]
    await c.next(ofType('welcome'))
    a.send({ t: 'eph', n: 1, ct: 'cHJlc2VuY2U' })
    expect(await b.next(ofType('eph'))).toEqual({ t: 'eph', from: wa.sid, n: 1, ct: 'cHJlc2VuY2U' })
    expect(await c.next(ofType('eph'))).toMatchObject({ from: wa.sid })
    a.send({ t: 'eph', n: 2, ct: 'dG8tYg', to: wb.sid })
    expect(await b.next(ofType('eph'))).toMatchObject({ n: 2, ct: 'dG8tYg' })
    await new Promise((r) => setTimeout(r, 100))
    expect(c.inbox.filter(ofType('eph'))).toEqual([])
    expect(allFiles(rig.dir)).not.toContain('cHJlc2VuY2U')
  })
})

describe('relay limits', () => {
  it('caps the size of one message', async () => {
    rig = await startRelay({ RELAY_MAX_MSG_BYTES: '2048' })
    const { room, tokens } = await makeRoom(rig)
    const client = await connect(rig.url)
    client.send({ t: 'auth', room, token: tokens.write })
    await client.next(ofType('welcome'))
    client.send({ t: 'submit', base: 0, dk: 'big-change', ct: 'A'.repeat(4096) })
    expect((await client.closed).code).toBe(1009)
    expect(rig.relay.store.log(room)).toEqual([])
  })

  it('caps the stored bytes per room and asks a writer for a snapshot; compaction drops the covered log', async () => {
    rig = await startRelay({ RELAY_MAX_ROOM_BYTES: '4096' })
    const { owner, room } = await makeRoom(rig, 'QQ')
    const chunk = 'B'.repeat(1500)
    owner.send({ t: 'submit', base: 0, dk: 'change-1', ct: chunk })
    await owner.next(ofType('ack'))
    owner.send({ t: 'submit', base: 1, dk: 'change-2', ct: chunk })
    await owner.next(ofType('ack'))
    // Over half the cap: compaction asked for.
    expect(await owner.next(ofType('compact'))).toMatchObject({ head: 2 })
    owner.send({ t: 'submit', base: 2, dk: 'change-3', ct: chunk })
    expect(await owner.next(ofType('reject'))).toMatchObject({ reason: 'room-full', dk: 'change-3' })
    expect(rig.relay.store.log(room).map((e) => e.seq)).toEqual([1, 2])
    // The writer uploads a snapshot at 2: the log it covers goes, and there is room again.
    owner.send({ t: 'snapshot', seq: 2, ct: 'U05BUA' })
    await owner.next(ofType('snapshot-ok'))
    expect(rig.relay.store.log(room)).toEqual([])
    expect(rig.relay.store.snapshot(room)).toEqual({ seq: 2, ct: 'U05BUA' })
    owner.send({ t: 'submit', base: 2, dk: 'change-3', ct: chunk })
    expect(await owner.next(ofType('ack'))).toMatchObject({ seq: 3 })
    // A snapshot must sit inside the log it replaces.
    owner.send({ t: 'snapshot', seq: 9, ct: 'U05BUA' })
    expect(await owner.next(ofType('error'))).toMatchObject({ code: 'snapshot-seq' })
  })

  it('caps the number of rooms', async () => {
    rig = await startRelay({ RELAY_MAX_ROOMS: '2' })
    await makeRoom(rig)
    await makeRoom(rig)
    const third = await connect(rig.url)
    third.send({ t: 'create' })
    expect(await third.next(ofType('denied'))).toMatchObject({ code: 'rooms' })
    expect(rig.relay.store.count()).toBe(2)
  })

  it('rate-limits messages per address (presence is dropped, other messages close the connection)', async () => {
    rig = await startRelay({ RELAY_IP_MSGS_PER_SEC: '5' })
    const { room, tokens } = await makeRoom(rig)
    const client = await connect(rig.url)
    client.send({ t: 'auth', room, token: tokens.write })
    await client.next(ofType('welcome'))
    for (let i = 0; i < 60; i++) client.send({ t: 'eph', n: i + 1, ct: 'QQ' })
    await new Promise((r) => setTimeout(r, 100))
    expect(client.ws.readyState).toBe(client.ws.OPEN)
    for (let i = 0; i < 60; i++) client.send({ t: 'resync' })
    expect((await client.closed).code).toBe(4429)
    expect(rig.logs.join('\n')).toMatch(/rate limit/)
  })

  it('rate-limits failed sign-ins per address', async () => {
    rig = await startRelay({}, { authFailLimit: 3 })
    const { room, tokens } = await makeRoom(rig)
    for (let i = 0; i < 3; i++) {
      const client = await connect(rig.url)
      client.send({ t: 'auth', room, token: 'y'.repeat(43) })
      await client.closed
    }
    // Even the right token is refused for a while from that address.
    const client = await connect(rig.url)
    client.send({ t: 'auth', room, token: tokens.write })
    expect((await client.closed).code).toBe(4429)
  })

  it('checks Origin only when RELAY_ALLOWED_ORIGINS is set; no Origin is fine', async () => {
    rig = await startRelay({ RELAY_ALLOWED_ORIGINS: 'https://app.example' })
    await expect(connect(rig.url, { origin: 'https://evil.example' })).rejects.toThrow(/403/)
    await (await connect(rig.url, { origin: 'https://app.example' })).close()
    await (await connect(rig.url)).close()
  })

  it('deletes rooms idle for longer than RELAY_IDLE_DAYS, never one in use', async () => {
    rig = await startRelay({ RELAY_IDLE_DAYS: '1' })
    const { owner, room } = await makeRoom(rig)
    const { owner: other, room: idle } = await makeRoom(rig)
    other.close()
    await other.closed
    await new Promise((r) => setTimeout(r, 50))
    rig.clock.now += 2 * 24 * 60 * 60 * 1000
    expect(rig.relay.sweep()).toBe(1)
    expect(rig.relay.store.meta(idle)).toBeNull()
    expect(rig.relay.store.meta(room)).not.toBeNull()
    owner.close()
  })
})

describe('revocation and privacy', () => {
  it('stop sharing: the owner deletes the room, everyone is disconnected, the files go, the links stop working', async () => {
    rig = await startRelay()
    const { owner, room, tokens } = await makeRoom(rig)
    const guest = await connect(rig.url)
    guest.send({ t: 'auth', room, token: tokens.write })
    await guest.next(ofType('welcome'))
    owner.send({ t: 'delete' })
    expect(await guest.next(ofType('closed'))).toMatchObject({ message: expect.stringMatching(/stopped sharing/) })
    expect((await guest.closed).code).toBe(4404)
    expect(rig.relay.store.meta(room)).toBeNull()
    const again = await connect(rig.url)
    again.send({ t: 'auth', room, token: tokens.write })
    await again.next(ofType('denied'))
  })

  it('rotate: the owner gets a fresh room with new tokens; the old one keeps working until deleted', async () => {
    rig = await startRelay()
    const { owner, room, tokens } = await makeRoom(rig)
    owner.send({ t: 'rotate' })
    const rotated = await owner.next(ofType('rotated'))
    expect(rotated.room).not.toBe(room)
    expect(rotated.tokens.write).not.toBe(tokens.write)
    expect(rig.relay.store.count()).toBe(2)
  })

  it('keeps tokens and payloads out of its logs and token values out of its files', async () => {
    rig = await startRelay({ RELAY_ADMIN_TOKEN: 'admin-secret-value-123456' }, { authFailLimit: 100 })
    const owner = await connect(rig.url)
    owner.send({ t: 'create', admin: 'admin-secret-value-123456' })
    const { room, tokens } = await owner.next(ofType('created'))
    const marker = 'U0VDUkVUX0NJUEhFUlRFWFQ'
    owner.send({ t: 'snapshot', seq: 0, ct: marker })
    await owner.next(ofType('snapshot-ok'))
    owner.send({ t: 'submit', base: 0, dk: 'dedupe-key-1', ct: `${marker}2` })
    await owner.next(ofType('ack'))
    owner.send({ t: 'eph', n: 1, ct: `${marker}3` })
    const bad = await connect(rig.url)
    bad.send({ t: 'auth', room, token: tokens.write.replace(/^./, (c: string) => (c === 'A' ? 'B' : 'A')) })
    await bad.closed
    owner.send({ t: 'delete' })
    await owner.closed
    expect(rig.logs.length).toBeGreaterThan(2)
    const logs = rig.logs.join('\n')
    for (const secret of [tokens.owner, tokens.write, tokens.read, 'admin-secret-value-123456', marker, room]) expect(logs).not.toContain(secret)
  })

  it('stores token hashes only', async () => {
    rig = await startRelay()
    const { room, tokens } = await makeRoom(rig)
    const files = allFiles(rig.dir)
    for (const token of Object.values(tokens)) expect(files).not.toContain(token)
    const meta = JSON.parse(readFileSync(join(rig.dir, 'rooms', room, 'meta.json'), 'utf8'))
    expect(Object.keys(meta).sort()).toEqual(['created', 'id', 'lastActive', 'ownerHash', 'readHash', 'snapshotSeq', 'writeHash'])
  })

  it('shuts down gracefully: clients hear 1001 and the server stops listening', async () => {
    rig = await startRelay()
    const { owner } = await makeRoom(rig)
    const closing = rig.close()
    expect((await owner.closed).code).toBe(1001)
    await closing
    rig = null
  })
})
