// @ts-check
/**
 * Production server: serves the built app from dist/, the AI proxy, the market-data
 * proxy, the data-connections endpoint and live collaboration on the same origin (`npm run build && npm run serve`). Listens on 127.0.0.1 only unless HOST
 * is set, because the proxy spends the signed-in user's API credits.
 *
 * `npm run serve:lan` (`--lan`) together with COLLAB_LAN=1 in .env.local also listens on
 * one private network address for collaboration from other devices (server/collab/lan.mjs).
 */
import { createReadStream, existsSync, statSync } from 'node:fs'
import { createServer } from 'node:http'
import { createServer as createHttpsServer } from 'node:https'
import { extname, join, normalize, resolve, sep } from 'node:path'
import { fileURLToPath } from 'node:url'
import { createAiProxy } from './ai-proxy.mjs'
import { collabOptionsFromEnv, createCollabServer } from './collab/index.mjs'
import { lanBanner, LanConfigError, lanSettings, readTls } from './collab/lan.mjs'
import { isLoopbackRequest } from './local-only.mjs'
import { createConnectionsProxy } from './connections/proxy.mjs'
import { loadServerEnv } from './env.mjs'
import { createMarketProxy, providerFromEnv } from './market-proxy.mjs'
import { createEdgarProxy, edgarClientFromEnv } from './edgar/proxy.mjs'
import { guardPageToken } from './page-token.mjs'
import { sandboxCsp } from './sandbox-csp.mjs'

const root = resolve(fileURLToPath(new URL('..', import.meta.url)))
const dist = join(root, 'dist')
const port = Number(process.env.PORT ?? 4173)

/** @type {Record<string, string>} */
const TYPES = {
  '.html': 'text/html; charset=utf-8',
  '.js': 'text/javascript; charset=utf-8',
  '.mjs': 'text/javascript; charset=utf-8',
  '.css': 'text/css; charset=utf-8',
  '.json': 'application/json',
  '.wasm': 'application/wasm',
  '.svg': 'image/svg+xml',
  '.png': 'image/png',
  '.ico': 'image/x-icon',
  '.woff2': 'font/woff2',
  '.map': 'application/json',
  '.webmanifest': 'application/manifest+json',
}

loadServerEnv(root)
/** @type {import('./collab/lan.mjs').LanSettings} */
let lan
try {
  lan = lanSettings({ env: process.env, run: process.argv.includes('--lan'), root })
} catch (error) {
  console.error(`[collab] LAN mode not started: ${error instanceof LanConfigError ? error.message : error}`)
  process.exit(1)
}
if (lan.enabled && process.env.HOST) console.warn('[collab] HOST is ignored in LAN mode; COLLAB_BIND chooses the network address.')
const hosts = lan.enabled ? lan.listen : [process.env.HOST || '127.0.0.1']
if (process.env.AI_FAKE) console.warn('[ai] AI_FAKE is ignored by the production server.')
const extraHosts = process.env.AI_ALLOWED_HOSTS?.split(',').map((h) => h.trim()).filter(Boolean)
const proxy = createAiProxy({ extraHosts })
const market = createMarketProxy({ provider: providerFromEnv({ dev: false }), extraHosts })
const connections = createConnectionsProxy({ extraHosts })
const edgar = createEdgarProxy({ client: edgarClientFromEnv({ dev: false }), extraHosts })
// Live collaboration: REST under /api/collab/* and the WebSocket at /api/collab (server/collab/).
const collab = process.env.COLLAB === 'off' ? null : createCollabServer({ ...collabOptionsFromEnv(root), lan, port })

/** Maps a URL path to a file inside dist/ (the app shell for unknown paths), or null when it would leave dist/. @param {string} pathname */
function fileFor(pathname) {
  let decoded
  try {
    decoded = decodeURIComponent(pathname)
  } catch {
    return null
  }
  const path = normalize(join(dist, decoded))
  if (path !== dist && !path.startsWith(dist + sep)) return null
  if (existsSync(path) && statSync(path).isFile()) return path
  return join(dist, 'index.html')
}

/** @param {import('node:http').IncomingMessage} req @param {import('node:http').ServerResponse} res */
const app = (req, res) => {
  // /api/* only from the app's own page, not from a worker on its origin (server/page-token.mjs).
  if (guardPageToken(req, res)) return
  // LAN mode: requests from other devices need an allowed host and a pass first (server/collab/lan.mjs).
  if (collab && !new URL(req.url ?? '/', 'http://localhost').pathname.startsWith('/api/collab') && collab.gate(req, res)) return
  proxy.handle(req, res).then((handled) => handled || market.handle(req, res)).then((handled) => handled || edgar.handle(req, res)).then((handled) => handled || connections.handle(req, res)).then((handled) => handled || (collab ? collab.handle(req, res) : false)).then((handled) => {
    if (handled) return
    if (req.method !== 'GET' && req.method !== 'HEAD') {
      res.writeHead(405).end()
      return
    }
    const file = fileFor(new URL(req.url ?? '/', 'http://localhost').pathname)
    if (!file || !existsSync(file)) {
      res.writeHead(404).end('Not found. Run `npm run build` first.')
      return
    }
    /** @type {Record<string, string>} */
    const headers = { 'content-type': TYPES[extname(file)] ?? 'application/octet-stream', 'x-content-type-options': 'nosniff' }
    // The script sandbox worker gets its own Content-Security-Policy (server/sandbox-csp.mjs).
    const csp = sandboxCsp(req.url, { local: isLoopbackRequest(req) })
    if (csp) headers['content-security-policy'] = csp
    res.writeHead(200, headers)
    if (req.method === 'HEAD') res.end()
    else createReadStream(file).pipe(res)
  }, (error) => {
    console.error('[server]', error instanceof Error ? error.message : error)
    if (!res.headersSent) res.writeHead(500)
    res.end()
  })
}

const tls = lan.enabled && lan.tls ? readTls(lan.tls) : null
const scheme = tls ? 'https' : 'http'
// One server per address: 127.0.0.1 for this Mac and, in LAN mode, the private address.
for (const address of hosts) {
  const server = tls ? createHttpsServer(tls, app) : createServer(app)
  collab?.attach(/** @type {import('node:http').Server} */ (server))
  server.listen(port, address, () => {
    if (address === hosts[0]) console.log(`Spreadsheet app on ${scheme}://${address === '127.0.0.1' ? 'localhost' : address}:${port}/`)
  })
}
for (const line of lanBanner(lan, port)) console.log(line)
