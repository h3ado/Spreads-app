/** The local server's pipe to the user's relay (server/collab/relay-proxy.mjs). */
import { mkdtempSync, rmSync } from 'node:fs'
import { createServer, type Server } from 'node:http'
import type { AddressInfo } from 'node:net'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { afterEach, beforeEach, describe, expect, it } from 'vitest'
import WebSocket from 'ws'
import { createCollabServer } from '../../server/collab/index.mjs'
import { makeRoom, ofType, type Rig, startRelay } from './helpers'

const PAGE = 'p'.repeat(43)

let dir = ''
let server: Server
let base = ''
let collab: ReturnType<typeof createCollabServer>
let rig: Rig
let address = '127.0.0.1'

beforeEach(async () => {
  dir = mkdtempSync(join(tmpdir(), 'relay-proxy-'))
  address = '127.0.0.1'
  collab = createCollabServer({ dataDir: dir, log: () => {}, clientAddress: () => address })
  server = createServer((req, res) => void collab.handle(req, res).then((handled) => handled || res.writeHead(404).end()))
  collab.attach(server)
  await new Promise<void>((resolve) => server.listen(0, '127.0.0.1', resolve))
  base = `http://localhost:${(server.address() as AddressInfo).port}`
  rig = await startRelay()
})

afterEach(async () => {
  collab.close()
  await new Promise((resolve) => server.close(resolve))
  await rig.close()
  rmSync(dir, { recursive: true, force: true })
})

const call = async (path: string, init: { method?: string; body?: unknown } = {}) => {
  const res = await fetch(base + path, { method: init.method ?? 'GET', headers: { 'content-type': 'application/json', origin: base }, body: init.body ? JSON.stringify(init.body) : undefined })
  return { status: res.status, body: await res.json().catch(() => null) }
}

/** Opens the page's socket to the relay through the local server; resolves with the socket or the HTTP status that refused it. */
const pipe = (relay: string, headers: Record<string, string> = { origin: base, cookie: `sa_page=${PAGE}` }, page = PAGE) => new Promise<WebSocket | number>((resolve) => {
  const ws = new WebSocket(`${base.replace('http', 'ws')}/api/collab/relay?page=${page}&relay=${encodeURIComponent(relay)}`, { headers })
  ws.once('open', () => resolve(ws))
  ws.once('unexpected-response', (_req, res) => resolve(res.statusCode ?? 0))
  ws.once('error', () => resolve(0))
})

describe('relay settings (this computer only)', () => {
  it('saves validated relay addresses, newest first; refuses bad ones', async () => {
    expect((await call('/api/collab/relay/settings')).body).toEqual({ relays: [] })
    expect((await call('/api/collab/relay/settings', { method: 'POST', body: { add: 'http://relay.example.com' } })).status).toBe(400)
    expect((await call('/api/collab/relay/settings', { method: 'POST', body: { add: 'https://relay.example.com/' } })).body).toEqual({ relays: ['wss://relay.example.com'] })
    expect((await call('/api/collab/relay/settings', { method: 'POST', body: { add: rig.url } })).body).toEqual({ relays: [rig.url, 'wss://relay.example.com'] })
    expect((await call('/api/collab/relay/settings', { method: 'POST', body: { remove: 'wss://relay.example.com' } })).body).toEqual({ relays: [rig.url] })
  })

  it('answers only this computer (not another device in LAN mode)', async () => {
    address = '192.168.1.40'
    expect((await call('/api/collab/relay/settings')).status).toBe(403)
    expect((await call('/api/collab/relay/settings', { method: 'POST', body: { add: 'wss://relay.example.com' } })).status).toBe(403)
  })
})

describe('the relay pipe', () => {
  it('pipes frames to a saved relay and back, close codes included', async () => {
    await call('/api/collab/relay/settings', { method: 'POST', body: { add: rig.url } })
    const { room, tokens } = await makeRoom(rig)
    const ws = await pipe(rig.url)
    expect(ws).toBeInstanceOf(WebSocket)
    const socket = ws as WebSocket
    const inbox: Array<Record<string, unknown>> = []
    socket.on('message', (data) => inbox.push(JSON.parse(data.toString())))
    const closed = new Promise<number>((resolve) => socket.on('close', (code) => resolve(code)))
    socket.send(JSON.stringify({ t: 'auth', room, token: tokens.read }))
    await expect.poll(() => inbox.find(ofType('welcome'))).toMatchObject({ role: 'view' })
    socket.send(JSON.stringify({ t: 'auth', room, token: 'z'.repeat(43) }))
    // The relay refuses a second sign-in on a connection with an error; a bad first one closes with 4403.
    const bad = (await pipe(rig.url)) as WebSocket
    const badClosed = new Promise<number>((resolve) => bad.on('close', (code) => resolve(code)))
    bad.send(JSON.stringify({ t: 'auth', room, token: 'z'.repeat(43) }))
    expect(await badClosed).toBe(4403)
    socket.close()
    expect(await closed).toBe(1005)
  })

  it('refuses relays the user did not save, other devices, other origins and requests without the page token', async () => {
    expect(await pipe(rig.url)).toBe(403)
    await call('/api/collab/relay/settings', { method: 'POST', body: { add: rig.url } })
    expect(await pipe(rig.url, { cookie: `sa_page=${PAGE}` })).toBe(403)
    expect(await pipe(rig.url, { origin: 'http://evil.example', cookie: `sa_page=${PAGE}` })).toBe(403)
    expect(await pipe(rig.url, { origin: base, cookie: `sa_page=${PAGE}` }, 'q'.repeat(43))).toBe(403)
    expect(await pipe('ws://127.0.0.1:1')).toBe(403)
    address = '192.168.1.40'
    expect(await pipe(rig.url)).toBe(403)
  })

  it('answers 502 when the relay cannot be reached', async () => {
    await call('/api/collab/relay/settings', { method: 'POST', body: { add: 'ws://127.0.0.1:9' } })
    expect(await pipe('ws://127.0.0.1:9')).toBe(502)
  })
})
