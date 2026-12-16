import { createServer, type IncomingMessage, type Server, type ServerResponse } from 'node:http'
import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import { guardPageToken, hasPageToken, readPageCookie } from '../../server/page-token.mjs'
import { sandboxCsp } from '../../server/sandbox-csp.mjs'
import { isOwnApi, readPageToken } from '../../src/app/page-token'

const TOKEN = 'A'.repeat(43)

describe('page token (server side)', () => {
  let server: Server
  let base = ''
  beforeAll(async () => {
    // The guard in front of a stand-in for the app's API and its files, as both servers mount it.
    server = createServer((req: IncomingMessage, res: ServerResponse) => {
      if (guardPageToken(req, res)) return
      if (req.url?.startsWith('/api/')) res.writeHead(200, { 'content-type': 'application/json' }).end('{"secret":"owner"}')
      else res.writeHead(200, { 'content-type': 'text/html' }).end('<!doctype html>')
    })
    await new Promise<void>((resolve) => server.listen(0, '127.0.0.1', resolve))
    const address = server.address()
    base = `http://127.0.0.1:${typeof address === 'object' && address ? address.port : 0}`
  })
  afterAll(() => new Promise<void>((resolve) => server.close(() => resolve())))

  it('gives the page a token cookie that scripts on the page can read and send back', async () => {
    const page = await fetch(`${base}/`)
    const cookie = page.headers.get('set-cookie') ?? ''
    expect(cookie).toMatch(/^sa_page=[A-Za-z0-9_-]{43}; Path=\/; SameSite=Strict$/)
    expect(cookie).not.toMatch(/HttpOnly/)
    // A browser that already has one keeps it.
    expect((await fetch(`${base}/`, { headers: { cookie: `sa_page=${TOKEN}` } })).headers.get('set-cookie')).toBeNull()
  })

  it('refuses /api/* without the header the page adds, as the script sandbox would send it', async () => {
    // Same origin, same cookies (the sandbox worker sends them too), but no header: refused.
    const sandbox = await fetch(`${base}/api/connections/fetch`, { method: 'POST', headers: { cookie: `sa_page=${TOKEN}` } })
    expect(sandbox.status).toBe(403)
    expect(await sandbox.text()).not.toContain('owner')
    expect((await fetch(`${base}/api/ai/status`)).status).toBe(403)
    expect((await fetch(`${base}/api/collab/status`, { headers: { cookie: `sa_page=${TOKEN}`, 'x-sa-page': 'B'.repeat(43) } })).status).toBe(403)
    expect((await fetch(`${base}/api/collab/status`, { headers: { 'x-sa-page': TOKEN } })).status).toBe(403)
    expect((await fetch(`${base}/api`, { headers: { cookie: `sa_page=${TOKEN}` } })).status).toBe(403)
    const page = await fetch(`${base}/api/collab/status`, { headers: { cookie: `sa_page=${TOKEN}`, 'x-sa-page': TOKEN } })
    expect(page.status).toBe(200)
  })

  it('hands a new cookie to a page without one, never the value in a body, and never replaces one', async () => {
    const fresh = await fetch(`${base}/api/page-token`)
    expect(fresh.status).toBe(204)
    expect(fresh.headers.get('set-cookie')).toMatch(/^sa_page=/)
    expect(await fresh.text()).toBe('')
    const again = await fetch(`${base}/api/page-token`, { headers: { cookie: `sa_page=${TOKEN}` } })
    expect(again.status).toBe(204)
    expect(again.headers.get('set-cookie')).toBeNull()
    expect((await fetch(`${base}/api/page-token`, { method: 'POST' })).status).toBe(405)
  })

  it('reads the WebSocket form (query parameter) and only well-formed values', () => {
    expect(hasPageToken({ url: `/api/collab?page=${TOKEN}`, headers: { cookie: `x=1; sa_page=${TOKEN}`, upgrade: 'websocket' } })).toBe(true)
    expect(hasPageToken({ url: '/api/collab', headers: { cookie: `sa_page=${TOKEN}` } })).toBe(false)
    expect(hasPageToken({ url: '/api/collab?page=short', headers: { cookie: 'sa_page=short' } })).toBe(false)
    expect(readPageCookie('sa_page=bad value')).toBeNull()
  })
})

describe('page token (page side)', () => {
  it('reads the cookie and recognises the app\'s own API only', () => {
    expect(readPageToken(`a=1; sa_page=${TOKEN}; b=2`)).toBe(TOKEN)
    expect(readPageToken('sa_page=x')).toBeNull()
    expect(isOwnApi('/api/ai/status', 'http://localhost:5173/')).toBe(true)
    expect(isOwnApi('./api/collab/docs', 'http://localhost:5173/')).toBe(true)
    expect(isOwnApi('https://example.com/api/x', 'http://localhost:5173/')).toBe(false)
    expect(isOwnApi('/apix', 'http://localhost:5173/')).toBe(false)
  })
})

describe('the Vite dev server mounts the guard before the API', () => {
  it('refuses /api/* without the page token and gives the page its cookie', async () => {
    const before = process.env.COLLAB
    process.env.COLLAB = 'off'
    try {
      const { aiProxyPlugin } = await import('../../server/vite-plugin.mjs')
      const stack: Array<(req: unknown, res: unknown, next: () => void) => void> = []
      const plugin = aiProxyPlugin()
      await (plugin.configureServer as (server: unknown) => Promise<void>)({ middlewares: { use: (fn: (typeof stack)[number]) => stack.push(fn) }, httpServer: null })
      const run = async (url: string, headers: Record<string, string> = {}) => {
        const sent: { status?: number; headers: Record<string, unknown> } = { headers: {} }
        const res = {
          statusCode: 200,
          headersSent: false,
          setHeader: (k: string, v: unknown) => (sent.headers[k.toLowerCase()] = v),
          writeHead(status: number, h: Record<string, unknown> = {}) {
            sent.status = status
            for (const [k, v] of Object.entries(h)) sent.headers[k.toLowerCase()] = v
            return res
          },
          end: () => {},
        }
        const req = { url, method: 'GET', headers, socket: { remoteAddress: '127.0.0.1' } }
        // The first middleware is the guard: it answers or passes the request on.
        let reachedVite = false
        stack[0](req, res, () => (reachedVite = true))
        return { ...sent, reachedVite }
      }
      expect((await run('/api/ai/status')).status).toBe(403)
      const page = await run('/')
      expect(page.reachedVite).toBe(true)
      expect(String(page.headers['set-cookie'])).toMatch(/^sa_page=/)
      // The dev server's page gets the production policy (plus hot reload); scripts and API calls do not.
      let csp = ''
      const req = { url: '/', method: 'GET', headers: { 'sec-fetch-dest': 'document' }, socket: { remoteAddress: '127.0.0.1' } }
      stack[2](req, { setHeader: (k: string, v: string) => { if (k.toLowerCase() === 'content-security-policy') csp = v } }, () => {})
      expect(csp).toContain("img-src 'self' data: blob:")
      expect(csp).toContain("script-src 'self' 'unsafe-inline' 'wasm-unsafe-eval'")
      let scriptCsp = ''
      stack[2]({ ...req, url: '/src/main.tsx', headers: { 'sec-fetch-dest': 'script' } }, { setHeader: (_k: string, v: string) => (scriptCsp = v) }, () => {})
      expect(scriptCsp).toBe('')
    } finally {
      if (before === undefined) delete process.env.COLLAB
      else process.env.COLLAB = before
    }
  })
})

describe('sandbox worker policy', () => {
  it('still sends no connections to the sandbox unless the page asked for network', () => {
    expect(sandboxCsp('/assets/script-sandbox.worker-abc.js')).toContain("connect-src 'none'")
  })
})
