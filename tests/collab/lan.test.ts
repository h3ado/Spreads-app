/**
 * Collaboration across the local network (server/collab/lan.mjs): off by default,
 * what LAN mode lets in from other devices, and what stays on this machine.
 *
 * Nothing here listens beyond 127.0.0.1. "Other devices" are simulated: the test
 * server reads the peer address from an `x-test-peer` header (the `clientAddress`
 * hook; the real servers use the TCP peer address) and uses a LAN host name in the
 * Host header. The local-only endpoints are checked with request objects whose
 * socket has a LAN address.
 */
import { spawn } from 'node:child_process'
import { mkdtempSync, rmSync } from 'node:fs'
import { createServer, request as httpRequest, type IncomingMessage, type Server } from 'node:http'
import type { AddressInfo } from 'node:net'
import { tmpdir } from 'node:os'
import { join, resolve } from 'node:path'
import { afterEach, beforeEach, describe, expect, it } from 'vitest'
import WebSocket from 'ws'
import { createAiProxy } from '../../server/ai-proxy.mjs'
import { UserStore } from '../../server/collab/auth.mjs'
import { CollabHub, unitIdFor } from '../../server/collab/hub.mjs'
import { createCollabServer } from '../../server/collab/index.mjs'
import { classifyAddress, isPrivateIPv4, lanBanner, lanSettings, lanUrls, listenAddresses, localHostName, privateAddresses, RateLimiter } from '../../server/collab/lan.mjs'
import { DocStore } from '../../server/collab/store.mjs'
import { createConnectionsProxy } from '../../server/connections/proxy.mjs'
import { isLoopbackAddress } from '../../server/local-only.mjs'
import { createMarketProxy } from '../../server/market-proxy.mjs'
import { sandboxCsp } from '../../server/sandbox-csp.mjs'

type Json = Record<string, any> // eslint-disable-line @typescript-eslint/no-explicit-any

const LAN_IP = '192.168.1.23'
const PEER = '192.168.1.50'
const MAC = 'macbook.local'
const interfaces = {
  lo0: [{ address: '127.0.0.1', family: 'IPv4', internal: true }],
  utun3: [{ address: '10.8.0.2', family: 'IPv4', internal: false }],
  en0: [{ address: 'fe80::1', family: 'IPv6', internal: false }, { address: LAN_IP, family: 'IPv4', internal: false }],
  en5: [{ address: '203.0.113.9', family: 'IPv4', internal: false }],
}
const settings = (env: Record<string, string> = {}) => lanSettings({ env: { COLLAB_LAN: '1', ...env }, run: true, interfaces, hostname: 'MacBook.lan' }) as Extract<ReturnType<typeof lanSettings>, { enabled: true }>

describe('settings: off by default', () => {
  it('stays on 127.0.0.1 with no configuration, or with only one of the two switches', () => {
    expect(lanSettings({ env: {}, interfaces })).toEqual({ enabled: false, reason: 'off' })
    expect(listenAddresses(lanSettings({ env: {}, interfaces }))).toEqual(['127.0.0.1'])
    // COLLAB_LAN=1 alone (plain `npm run dev` / `npm run serve`): still local, with a hint.
    const flagOnly = lanSettings({ env: { COLLAB_LAN: '1' }, run: false, interfaces })
    expect(flagOnly.enabled).toBe(false)
    expect(listenAddresses(flagOnly)).toEqual(['127.0.0.1'])
    expect(lanBanner(flagOnly, 5173)[0]).toMatch(/dev:lan/)
    // `dev:lan` without COLLAB_LAN=1: still local.
    const runOnly = lanSettings({ env: {}, run: true, interfaces })
    expect(runOnly.enabled).toBe(false)
    expect(listenAddresses(runOnly)).toEqual(['127.0.0.1'])
    expect(lanSettings({ env: { COLLAB_LAN: 'yes' }, run: true, interfaces }).enabled).toBe(false)
    expect(lanSettings({ env: { COLLAB_LAN: '1', COLLAB: 'off' }, run: true, interfaces }).enabled).toBe(false)
  })

  it('with both: this Mac on 127.0.0.1 plus the primary private address, never 0.0.0.0 by default', () => {
    const lan = settings()
    expect(lan.bind).toBe(LAN_IP)
    expect(lan.listen).toEqual(['127.0.0.1', LAN_IP])
    expect(lan.allowedHosts).toEqual([LAN_IP, MAC, 'localhost'])
    expect(lan.open).toBe(false)
    expect(lan.tls).toBeNull()
    expect(lanUrls(lan, 5173)).toEqual([`http://${LAN_IP}:5173/`, `http://${MAC}:5173/`])
    expect(lanBanner(lan, 5173).join('\n')).toMatch(/Network access is ON[\s\S]*192\.168\.1\.23:5173[\s\S]*stay on this Mac/)
  })

  it('0.0.0.0 only when COLLAB_BIND says so; COLLAB_ALLOWED_HOSTS replaces the default names', () => {
    const any = settings({ COLLAB_BIND: '0.0.0.0' })
    expect(any.listen).toEqual(['0.0.0.0'])
    expect(lanBanner(any, 1).join('\n')).toMatch(/every interface/)
    expect(settings({ COLLAB_BIND: '10.0.0.4' }).listen).toEqual(['127.0.0.1', '10.0.0.4'])
    expect(settings({ COLLAB_ALLOWED_HOSTS: 'Sheets.home, 192.168.1.23' }).allowedHosts).toEqual(['sheets.home', LAN_IP, 'localhost'])
    expect(settings({ COLLAB_LAN_OPEN: '1' }).open).toBe(true)
    expect(settings({ COLLAB_TLS_CERT: 'c.pem', COLLAB_TLS_KEY: 'k.pem' }).tls).toEqual({ cert: resolve('c.pem'), key: resolve('k.pem') })
    expect(lanUrls(settings({ COLLAB_TLS_CERT: 'c.pem', COLLAB_TLS_KEY: 'k.pem' }), 4173)[0]).toBe(`https://${LAN_IP}:4173/`)
  })

  it('refuses public, loopback and malformed bind addresses, and half a TLS setting', () => {
    expect(() => settings({ COLLAB_BIND: '8.8.8.8' })).toThrow(/public address/)
    expect(() => settings({ COLLAB_BIND: '203.0.113.9' })).toThrow(/public address/)
    expect(() => settings({ COLLAB_BIND: '127.0.0.1' })).toThrow(/loopback/)
    expect(() => settings({ COLLAB_BIND: 'en0' })).toThrow(/not an IPv4/)
    expect(() => settings({ COLLAB_BIND: '192.168.1.300' })).toThrow(/not an IPv4/)
    expect(() => settings({ COLLAB_TLS_CERT: 'c.pem' })).toThrow(/both/)
    // Only a public address on the machine: nothing safe to bind to.
    expect(() => lanSettings({ env: { COLLAB_LAN: '1' }, run: true, interfaces: { en0: [{ address: '203.0.113.9', family: 'IPv4', internal: false }] } })).toThrow(/No private network address/)
  })

  it('classifies addresses and finds the primary private one', () => {
    expect(['10.1.2.3', '172.16.0.1', '172.31.255.255', '192.168.0.1', '169.254.1.1'].every(isPrivateIPv4)).toBe(true)
    expect(['172.32.0.1', '8.8.8.8', '100.64.0.1', '192.169.0.1', 'x'].some(isPrivateIPv4)).toBe(false)
    expect(classifyAddress('0.0.0.0')).toBe('any')
    expect(classifyAddress('127.0.0.5')).toBe('loopback')
    expect(classifyAddress('1.1.1.1')).toBe('public')
    expect(classifyAddress('::')).toBe('invalid')
    expect(privateAddresses(interfaces)).toEqual([LAN_IP, '10.8.0.2'])
    expect(localHostName('Heados-MacBook-Pro.local')).toBe('heados-macbook-pro.local')
    expect(isLoopbackAddress('::ffff:127.0.0.1')).toBe(true)
    expect(isLoopbackAddress('::1')).toBe(true)
    expect(isLoopbackAddress(PEER)).toBe(false)
    expect(isLoopbackAddress(undefined)).toBe(false)
  })

  it('a rate limiter counts per address in a fixed window', () => {
    let now = 0
    const limiter = new RateLimiter({ limit: 2, windowMs: 1000, now: () => now })
    expect(limiter.hit('a').ok).toBe(true)
    expect(limiter.hit('a').ok).toBe(true)
    expect(limiter.hit('a')).toEqual({ ok: false, retryAfter: 1 })
    expect(limiter.hit('b').ok).toBe(true)
    now = 1000
    expect(limiter.hit('a').ok).toBe(true)
  })

  it('the production server started with --lan but without COLLAB_LAN=1 stays on localhost', async () => {
    const dir = mkdtempSync(join(tmpdir(), 'lan-serve-'))
    const env: Record<string, string | undefined> = { ...process.env, COLLAB_LAN: '0', PORT: '0', COLLAB_DATA_DIR: dir }
    delete env.HOST
    const child = spawn(process.execPath, ['server/index.mjs', '--lan'], {
      cwd: resolve(__dirname, '../..'),
      env,
      stdio: ['ignore', 'pipe', 'pipe'],
    })
    let out = ''
    child.stdout.on('data', (chunk) => (out += chunk))
    child.stderr.on('data', (chunk) => (out += chunk))
    try {
      await waitFor(() => /Spreadsheet app on/.test(out), 10_000)
      expect(out).toMatch(/Spreadsheet app on http:\/\/localhost:/)
      expect(out).not.toMatch(/Network access is ON/)
    } finally {
      child.kill()
      rmSync(dir, { recursive: true, force: true })
    }
  })
})

describe('local-only endpoints refuse other devices', () => {
  const fakeReq = (url: string, remoteAddress: string, method = 'GET') => ({ url, method, headers: { host: 'localhost:5173', origin: 'http://localhost:5173' }, socket: { remoteAddress, localPort: 5173 }, on() {} }) as unknown as IncomingMessage
  const fakeRes = () => {
    const res = { status: 0, body: '', headersSent: false, writeHead(status: number) { res.status = status; return res }, setHeader() {}, end(body?: string) { res.body = body ?? ''; return res } }
    return res
  }
  const run = async (proxy: { handle: (req: any, res: any) => Promise<boolean> }, url: string, address: string) => { // eslint-disable-line @typescript-eslint/no-explicit-any
    const res = fakeRes()
    expect(await proxy.handle(fakeReq(url, address), res)).toBe(true)
    return res
  }

  it('AI proxy', async () => {
    const proxy = createAiProxy({ hasCredentials: async () => true })
    const lan = await run(proxy, '/api/ai/status', PEER)
    expect(lan.status).toBe(403)
    expect(lan.body).toMatch(/only on the computer running the app/)
    expect((await run(proxy, '/api/ai/messages', PEER)).status).toBe(403)
    expect((await run(proxy, '/api/ai/status', '127.0.0.1')).status).toBe(200)
  })

  it('market data', async () => {
    const proxy = createMarketProxy({ provider: Promise.resolve({ name: 'none' }) as never })
    expect((await run(proxy, '/api/market/status', PEER)).status).toBe(403)
    expect((await run(proxy, '/api/market/quote', PEER)).status).toBe(403)
    expect((await run(proxy, '/api/market/status', '::1')).status).toBe(200)
  })

  it('data connections', async () => {
    const proxy = createConnectionsProxy({ env: {} })
    expect((await run(proxy, '/api/connections/sources', PEER)).status).toBe(403)
    expect((await run(proxy, '/api/connections/fetch', PEER)).status).toBe(403)
    expect((await run(proxy, '/api/connections/sources', '127.0.0.1')).status).toBe(200)
  })

  it('the script sandbox gets no network for another device, even when the workbook allows it', () => {
    const url = '/assets/script-sandbox.worker-abc.js?network=1'
    expect(sandboxCsp(url, { local: false })).toContain("connect-src 'none'")
    expect(sandboxCsp(url, { local: true })).toContain('connect-src *')
    expect(sandboxCsp(url)).toContain('connect-src *')
  })

  it('a change from another device cannot switch on script network access', () => {
    const dir = mkdtempSync(join(tmpdir(), 'lan-hub-'))
    try {
      const store = new DocStore(dir)
      const users = new UserStore(dir)
      const hub = new CollabHub({ store, users, compactEvery: 1000 })
      const owner = users.guest({ name: 'Owner' })
      const meta = store.create({ name: 'Book', ownerId: owner.id, workbook: { sheetOrder: [], sheets: {} } })
      const unitId = unitIdFor(meta.id)
      const join = (local: boolean) => {
        const inbox: Json[] = []
        const session = hub.connect({ send: (m) => inbox.push(m as Json), close: () => {} }, users.get(owner.id)!, { local, address: local ? '127.0.0.1' : PEER })
        session.message({ t: 'hello', docId: meta.id, clientId: local ? 'local-tab' : 'lan-tab1' })
        return { inbox, send: (m: Json) => session.message(m) }
      }
      const scripts = (allowNetwork: boolean) => [{ id: 'scripts.mutation.set-state', params: { unitId, state: { scripts: [], allowNetwork } } }]
      const remote = join(false)
      remote.send({ t: 'submit', changeId: 'r1', baseRev: 0, muts: scripts(true) })
      expect(remote.inbox.at(-1)).toMatchObject({ t: 'reject', reason: 'local-only' })
      remote.send({ t: 'submit', changeId: 'r2', baseRev: 0, muts: scripts(false) })
      expect(remote.inbox.at(-1)).toEqual({ t: 'ack', changeId: 'r2', rev: 1 })
      const local = join(true)
      local.send({ t: 'submit', changeId: 'l1', baseRev: 1, muts: scripts(true) })
      expect(local.inbox.at(-1)).toEqual({ t: 'ack', changeId: 'l1', rev: 2 })
      // A snapshot from another device that turns it on is ignored.
      remote.send({ t: 'snapshot', rev: 2, workbook: { resources: [{ name: 'SHEET_SCRIPTS_PLUGIN', data: JSON.stringify({ scripts: [], allowNetwork: true }) }] } })
      expect(store.snapshot(meta.id).rev).toBe(0)
      local.send({ t: 'snapshot', rev: 2, workbook: { resources: [{ name: 'SHEET_SCRIPTS_PLUGIN', data: JSON.stringify({ scripts: [], allowNetwork: true }) }] } })
      expect(store.snapshot(meta.id).rev).toBe(2)
    } finally {
      rmSync(dir, { recursive: true, force: true })
    }
  })
})

describe('HTTP and WebSocket in LAN mode', () => {
  let dir = ''
  let server: Server
  let port = 0
  let collab: ReturnType<typeof createCollabServer>

  async function start(lanEnv: Record<string, string> | null, extra: Partial<Parameters<typeof createCollabServer>[0]> = {}) {
    collab = createCollabServer({
      dataDir: dir,
      log: () => {},
      lan: lanEnv ? settings(lanEnv) : undefined,
      clientAddress: (req) => (req.headers['x-test-peer'] as string | undefined) ?? req.socket.remoteAddress,
      ...extra,
    })
    server = createServer((req, res) => {
      if (!req.url!.startsWith('/api/collab') && collab.gate(req, res)) return
      void collab.handle(req, res).then((handled) => handled || res.writeHead(200, { 'content-type': 'text/html' }).end('APP'))
    })
    collab.attach(server)
    await new Promise<void>((done) => server.listen(0, '127.0.0.1', done))
    port = (server.address() as AddressInfo).port
  }

  beforeEach(() => {
    dir = mkdtempSync(join(tmpdir(), 'lan-http-'))
  })
  afterEach(async () => {
    collab?.close()
    if (server?.listening) await new Promise((done) => server.close(done))
    rmSync(dir, { recursive: true, force: true })
  })

  interface Call { method?: string; body?: unknown; cookie?: string; peer?: string | null; host?: string; origin?: string | null; accept?: string }
  /** One request. `peer` (default: a LAN device) is the simulated client address; null = really local. */
  const call = (path: string, init: Call = {}) => new Promise<{ status: number; body: any; text: string; cookies: string[]; headers: IncomingMessage['headers'] }>((done, fail) => { // eslint-disable-line @typescript-eslint/no-explicit-any
    const peer = init.peer === undefined ? PEER : init.peer
    const host = init.host ?? (peer ? `${LAN_IP}:${port}` : `localhost:${port}`)
    const headers: Record<string, string> = { host, accept: init.accept ?? 'application/json' }
    if (peer) headers['x-test-peer'] = peer
    const method = init.method ?? 'GET'
    if (init.origin !== null && (init.origin || method !== 'GET')) headers.origin = init.origin ?? `http://${host}`
    if (init.cookie) headers.cookie = init.cookie
    if (init.body !== undefined) headers['content-type'] = 'application/json'
    const req = httpRequest({ host: '127.0.0.1', port, path, method, headers }, (res) => {
      let text = ''
      res.on('data', (chunk) => (text += chunk))
      res.on('end', () => {
        let body = null
        try { body = JSON.parse(text) } catch { /* not JSON */ }
        const cookies = ([] as string[]).concat(res.headers['set-cookie'] ?? [])
        done({ status: res.statusCode ?? 0, body, text, cookies, headers: res.headers })
      })
    })
    req.on('error', fail)
    req.end(init.body === undefined ? undefined : JSON.stringify(init.body))
  })
  const cookieOf = (r: { cookies: string[] }, name: string) => r.cookies.find((c) => c.startsWith(`${name}=`))!.split(';')[0]
  const both = (...cookies: Array<string | undefined>) => cookies.filter(Boolean).join('; ')

  /** The owner on this Mac: an account, a shared workbook and a link. */
  async function ownerWithLink(linkBody: Json = { role: 'edit' }) {
    const reg = await call('/api/collab/auth/register', { method: 'POST', peer: null, body: { name: 'Owner', password: 'password1' } })
    const owner = cookieOf(reg, 'sa_collab')
    const doc = await call('/api/collab/docs', { method: 'POST', peer: null, cookie: owner, body: { name: 'Budget', workbook: { sheetOrder: [], sheets: {} } } })
    const link = await call(`/api/collab/docs/${doc.body.id}/links`, { method: 'POST', peer: null, cookie: owner, body: linkBody })
    return { owner, docId: doc.body.id as string, token: link.body.token as string, linkId: link.body.link.id as string }
  }

  /** A device on the network following a link: pass, guest, redeem. */
  async function lanGuest(token: string, name = 'Pat', peer = PEER) {
    const enter = await call('/api/collab/lan/enter', { method: 'POST', peer, body: { token } })
    const pass = cookieOf(enter, 'sa_lan')
    const guest = await call('/api/collab/auth/guest', { method: 'POST', peer, cookie: pass, body: { name } })
    const session = cookieOf(guest, 'sa_collab')
    await call('/api/collab/links/redeem', { method: 'POST', peer, cookie: both(pass, session), body: { token } })
    return { pass, session, cookie: both(pass, session) }
  }

  const socket = (cookie: string, opts: { peer?: string | null; host?: string; origin?: string } = {}) => {
    const peer = opts.peer === undefined ? PEER : opts.peer
    const host = opts.host ?? (peer ? `${LAN_IP}:${port}` : `localhost:${port}`)
    const page = 'p'.repeat(43)
    const headers: Record<string, string> = { host, origin: opts.origin ?? `http://${host}`, cookie: cookie ? `${cookie}; sa_page=${page}` : `sa_page=${page}` }
    if (peer) headers['x-test-peer'] = peer
    const ws = new WebSocket(`ws://127.0.0.1:${port}/api/collab?page=${page}`, { headers })
    const inbox: Json[] = []
    let closed = false
    ws.on('message', (data) => inbox.push(JSON.parse(data.toString())))
    ws.on('close', () => (closed = true))
    const opened = new Promise<number>((done) => {
      ws.on('open', () => done(101))
      ws.on('unexpected-response', (_req, res) => done(res.statusCode ?? 0))
      ws.on('error', () => done(-1))
    })
    return { ws, inbox, opened, isClosed: () => closed }
  }

  it('default config: no LAN mode, nothing to switch on through the API', async () => {
    await start(null)
    expect((await call('/api/collab/network', { peer: null })).body).toEqual({ lan: false, bind: null, open: false, tls: false, you: { local: true, admin: true } })
    expect((await call('/api/collab/network', { method: 'POST', peer: null, body: { lan: true } })).status).toBe(404)
    expect((await call('/api/collab/network/enable', { method: 'POST', peer: null })).status).toBe(404)
    expect((await call('/api/collab/lan/enter', { method: 'POST', peer: null, body: { token: 'x' } })).body).toEqual({ ok: true, needed: false })
    expect((await call('/api/collab/network', { peer: null })).body.lan).toBe(false)
    // Names other than localhost are still refused.
    expect((await call('/api/collab/status', { peer: null, host: `${LAN_IP}:${port}` })).status).toBe(403)
    expect((await call('/', { peer: null, accept: 'text/html' })).text).toBe('APP')
  })

  it('enforces the allowed host names on Host and Origin, for HTTP and the socket', async () => {
    await start({})
    const { token } = await ownerWithLink()
    expect((await call('/api/collab/status', { host: `evil.example:${port}` })).status).toBe(403)
    expect((await call('/api/collab/status', { host: `${MAC}:${port}` })).status).toBe(200)
    expect((await call('/api/collab/status')).status).toBe(200)
    expect((await call('/', { host: `evil.example:${port}`, accept: 'text/html' })).status).toBe(403)
    expect((await call('/api/collab/lan/enter', { method: 'POST', origin: 'http://evil.example', body: { token } })).status).toBe(403)
    expect((await call('/api/collab/lan/enter', { method: 'POST', host: `${MAC}:${port}`, body: { token } })).status).toBe(200)

    const { cookie } = await lanGuest(token)
    expect(await socket(cookie).opened).toBe(101)
    expect(await socket(cookie, { origin: 'http://evil.example' }).opened).toBe(403)
    expect(await socket(cookie, { host: `evil.example:${port}` }).opened).toBe(403)
    expect(await socket(cookie, { host: `${MAC}:${port}` }).opened).toBe(101)
  })

  it('the page and the API need a pass from a share link; guests only through links that allow them', async () => {
    await start({})
    const { owner, docId, token, linkId } = await ownerWithLink()
    // Without a pass: the invitation page, no files, no API beyond status.
    const page = await call('/', { accept: 'text/html' })
    expect(page.status).toBe(200)
    expect(page.text).toMatch(/shared by invitation/)
    expect(page.text).not.toBe('APP')
    expect((await call('/assets/index.js', { accept: '*/*' })).status).toBe(403)
    expect((await call('/api/collab/auth/guest', { method: 'POST', body: { name: 'Pat' } })).status).toBe(403)
    expect((await call('/api/collab/auth/login', { method: 'POST', body: { name: 'Owner', password: 'password1' } })).status).toBe(403)
    expect((await call('/api/collab/lan/enter', { method: 'POST', body: { token: 'not-a-real-token-123' } })).status).toBe(404)

    const enter = await call('/api/collab/lan/enter', { method: 'POST', body: { token } })
    expect(enter.body).toEqual({ ok: true, needed: true, guests: true })
    const passCookie = enter.cookies.find((c) => c.startsWith('sa_lan='))!
    expect(passCookie).toMatch(/; Path=\/; HttpOnly; SameSite=Strict; Max-Age=\d+$/)
    expect(passCookie).not.toMatch(/Secure/)
    const pass = cookieOf(enter, 'sa_lan')
    expect((await call('/', { accept: 'text/html', cookie: pass })).text).toBe('APP')
    expect((await call('/assets/index.js', { accept: '*/*', cookie: pass })).text).toBe('APP')

    const guest = await call('/api/collab/auth/guest', { method: 'POST', cookie: pass, body: { name: 'Pat' } })
    expect(guest.status).toBe(200)
    const sessionCookie = guest.cookies.find((c) => c.startsWith('sa_collab='))!
    expect(sessionCookie).toMatch(/HttpOnly; SameSite=Strict/)
    expect(sessionCookie).not.toMatch(/Secure/)
    const cookie = both(pass, cookieOf(guest, 'sa_collab'))
    expect((await call('/api/collab/links/redeem', { method: 'POST', cookie, body: { token } })).body).toMatchObject({ docId, role: 'edit' })
    // Sharing a new workbook from another device is for the owner only.
    expect((await call('/api/collab/docs', { method: 'POST', cookie, body: { name: 'Mine', workbook: {} } })).status).toBe(403)

    // Revoking the link ends the pass: the device is back at the invitation page.
    await call(`/api/collab/docs/${docId}/links/${linkId}/revoke`, { method: 'POST', peer: null, cookie: owner })
    expect((await call('/', { accept: 'text/html', cookie: pass })).text).toMatch(/shared by invitation/)
    expect((await call('/api/collab/docs', { cookie })).status).toBe(403)

    // A link that does not allow guests: a pass, but no new guest or account; an existing account can sign in.
    const closed = await call(`/api/collab/docs/${docId}/links`, { method: 'POST', peer: null, cookie: owner, body: { role: 'view', guests: false } })
    expect(closed.body.link.guests).toBe(false)
    const enter2 = await call('/api/collab/lan/enter', { method: 'POST', peer: '192.168.1.51', body: { token: closed.body.token } })
    expect(enter2.body.guests).toBe(false)
    const pass2 = cookieOf(enter2, 'sa_lan')
    expect((await call('/api/collab/auth/guest', { method: 'POST', peer: '192.168.1.51', cookie: pass2, body: { name: 'Sam' } })).status).toBe(403)
    expect((await call('/api/collab/auth/register', { method: 'POST', peer: '192.168.1.51', cookie: pass2, body: { name: 'Sam', password: 'password1' } })).status).toBe(403)
    expect((await call('/api/collab/auth/login', { method: 'POST', peer: '192.168.1.51', cookie: pass2, body: { name: 'Owner', password: 'password1' } })).status).toBe(200)
  })

  it('COLLAB_LAN_OPEN=1: the page loads for anyone, but guests still need a link and the socket a session', async () => {
    await start({ COLLAB_LAN_OPEN: '1' })
    const { token } = await ownerWithLink()
    expect((await call('/', { accept: 'text/html' })).text).toBe('APP')
    expect((await call('/api/collab/auth/guest', { method: 'POST', body: { name: 'Pat' } })).status).toBe(403)
    expect((await call('/api/collab/auth/login', { method: 'POST', body: { name: 'Owner', password: 'password1' } })).status).toBe(200)
    expect(await socket('').opened).toBe(401)
    const { cookie } = await lanGuest(token)
    expect(await socket(cookie).opened).toBe(101)
  })

  it('the socket from another device needs a pass and a session', async () => {
    await start({})
    const { token } = await ownerWithLink()
    const { pass, session } = await lanGuest(token)
    expect(await socket(session).opened).toBe(403)
    expect(await socket(pass).opened).toBe(401)
    expect(await socket(both(pass, session)).opened).toBe(101)
  })

  it('rate limits sign-in and link redemption per device (not this Mac)', async () => {
    await start({ COLLAB_LAN_OPEN: '1' }, { limits: { signIn: 3, links: 2, windowMs: 60_000 } })
    const { token } = await ownerWithLink()
    const login = (peer: string | null) => call('/api/collab/auth/login', { method: 'POST', peer, body: { name: 'Owner', password: 'wrong-password' } })
    for (let i = 0; i < 3; i++) expect((await login(PEER)).status).toBe(401)
    const limited = await login(PEER)
    expect(limited.status).toBe(429)
    expect(Number(limited.headers['retry-after'])).toBeGreaterThan(0)
    expect((await login('192.168.1.77')).status).toBe(401)
    for (let i = 0; i < 5; i++) expect((await login(null)).status).toBe(401)

    const enter = () => call('/api/collab/lan/enter', { method: 'POST', peer: '192.168.1.60', body: { token } })
    expect((await enter()).status).toBe(200)
    expect((await enter()).status).toBe(200)
    expect((await enter()).status).toBe(429)
  })

  it('owner controls: network status, device addresses, kick; only for this Mac or an owner account', async () => {
    await start({}, { owners: ['Boss'] })
    const { owner, docId, token } = await ownerWithLink()
    const local = (await call('/api/collab/network', { peer: null, cookie: owner })).body
    expect(local).toMatchObject({ lan: true, bind: LAN_IP, open: false, tls: false, you: { local: true, admin: true } })
    expect(local.urls).toEqual([`http://${LAN_IP}:${port}/`, `http://${MAC}:${port}/`])

    const pat = await lanGuest(token)
    const lanView = (await call('/api/collab/network', { cookie: pat.cookie })).body
    expect(lanView).toMatchObject({ lan: true, bind: LAN_IP, you: { local: false, admin: false } })
    expect(lanView.urls).toBeUndefined()
    expect((await call('/api/collab/sessions', { cookie: pat.cookie })).status).toBe(403)

    const ws = socket(pat.cookie)
    expect(await ws.opened).toBe(101)
    ws.ws.send(JSON.stringify({ t: 'hello', docId, clientId: 'pat-tab-1' }))
    await waitFor(() => ws.inbox.some((m) => m.t === 'welcome'))

    const sessions = (await call(`/api/collab/sessions?doc=${docId}`, { peer: null, cookie: owner })).body.sessions
    expect(sessions).toEqual([expect.objectContaining({ user: expect.objectContaining({ name: 'Pat', guest: true }), docId, docName: 'Budget', role: 'edit', address: PEER, local: false })])
    const connected = (await call(`/api/collab/docs/${docId}/connected`, { peer: null, cookie: owner })).body.connected
    expect(connected[0]).toMatchObject({ address: PEER, local: false })

    // A name in COLLAB_OWNERS cannot be claimed from another device, by registering or renaming.
    const claim = await call('/api/collab/auth/register', { method: 'POST', cookie: pat.pass, body: { name: ' boss ', password: 'password1' } })
    expect(claim.status).toBe(403)
    expect(claim.body.error).toMatch(/reserved/)
    const other = await call('/api/collab/auth/register', { method: 'POST', cookie: pat.pass, body: { name: 'Mallory', password: 'password1' } })
    expect(other.status).toBe(200)
    const mallory = both(pat.pass, cookieOf(other, 'sa_collab'))
    expect((await call('/api/collab/auth/me', { method: 'PATCH', cookie: mallory, body: { name: 'BOSS' } })).status).toBe(403)
    expect((await call('/api/collab/network', { cookie: mallory })).body.you).toEqual({ local: false, admin: false })
    expect((await call('/api/collab/auth/me', { method: 'PATCH', cookie: mallory, body: { name: 'Mallory B' } })).status).toBe(200)

    // An account named in COLLAB_OWNERS, created on this Mac, is an owner from another device too.
    await call('/api/collab/auth/register', { method: 'POST', peer: null, body: { name: 'Boss', password: 'password1' } })
    const enterBoss = await call('/api/collab/lan/enter', { method: 'POST', peer: '192.168.1.80', body: { token } })
    const bossLogin = await call('/api/collab/auth/login', { method: 'POST', peer: '192.168.1.80', cookie: cookieOf(enterBoss, 'sa_lan'), body: { name: 'Boss', password: 'password1' } })
    const boss = both(cookieOf(enterBoss, 'sa_lan'), cookieOf(bossLogin, 'sa_collab'))
    expect((await call('/api/collab/network', { peer: '192.168.1.80', cookie: boss })).body.you).toEqual({ local: false, admin: true })
    expect((await call('/api/collab/sessions', { peer: '192.168.1.80', cookie: boss })).status).toBe(200)

    // Kick: the socket closes with a message, the sign-in and the pass on that device end.
    const kick = await call(`/api/collab/sessions/${sessions[0].sessionId}/kick`, { method: 'POST', peer: null, cookie: owner })
    expect(kick.body).toEqual({ ok: true, closed: 1 })
    await waitFor(() => ws.isClosed())
    expect(ws.inbox.at(-1)).toMatchObject({ t: 'revoked', message: expect.stringMatching(/ended your session/) })
    expect((await call('/api/collab/status', { cookie: pat.cookie })).body.user).toBeNull()
    expect((await call('/', { accept: 'text/html', cookie: pat.cookie })).text).toMatch(/shared by invitation/)
    expect((await call('/api/collab/sessions/nope/kick', { method: 'POST', peer: null, cookie: owner })).status).toBe(404)
  })

  it('HTTPS settings make both cookies Secure', async () => {
    await start({ COLLAB_TLS_CERT: 'cert.pem', COLLAB_TLS_KEY: 'key.pem' })
    const { token } = await ownerWithLink()
    const enter = await call('/api/collab/lan/enter', { method: 'POST', body: { token } })
    expect(enter.cookies.find((c) => c.startsWith('sa_lan='))).toMatch(/; Secure$/)
    const guest = await call('/api/collab/auth/guest', { method: 'POST', cookie: cookieOf(enter, 'sa_lan'), body: { name: 'Pat' } })
    expect(guest.cookies.find((c) => c.startsWith('sa_collab='))).toMatch(/HttpOnly; SameSite=Strict; Max-Age=\d+; Secure$/)
  })
})

async function waitFor(check: () => boolean, timeout = 3000) {
  const start = Date.now()
  while (!check()) {
    if (Date.now() - start > timeout) throw new Error('timed out')
    await new Promise((r) => setTimeout(r, 10))
  }
}
