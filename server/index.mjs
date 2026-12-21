// @ts-check
/**
 * Production server: serves the built app from dist/, the AI proxy, the market-data
 * proxy, the data-connections endpoint and live collaboration on the same origin (`npm run build && npm run serve`). Listens on 127.0.0.1 only unless HOST
 * is set, because the proxy spends the signed-in user's API credits.
 *
 * `npm run serve:lan` (`--lan`) together with COLLAB_LAN=1 in .env.local also listens on
 * one private network address for collaboration from other devices (server/collab/lan.mjs).
 */
import { createReadStream, existsSync } from 'node:fs'
import { createServer } from 'node:http'
import { createServer as createHttpsServer } from 'node:https'
import { join, resolve } from 'node:path'
import { fileURLToPath } from 'node:url'
import { createAiProxy } from './ai-proxy.mjs'
import { collabOptionsFromEnv, createCollabServer } from './collab/index.mjs'
import { lanBanner, LanConfigError, lanSettings, readTls } from './collab/lan.mjs'
import { isLoopbackAddress, isLoopbackRequest } from './local-only.mjs'
import { createConnectionsProxy } from './connections/proxy.mjs'
import { loadServerEnv } from './env.mjs'
import { createMarketProxy, providerFromEnv } from './market-proxy.mjs'
import { createEdgarProxy, edgarClientFromEnv } from './edgar/proxy.mjs'
import { guardPageToken, isApiPath } from './page-token.mjs'
import { createKeysEndpoint } from './settings-keys.mjs'
import { API_NOT_FOUND_HEADERS, fileIn, staticHeaders } from './static.mjs'

const root = resolve(fileURLToPath(new URL('..', import.meta.url)))
const dist = join(root, 'dist')
const port = Number(process.env.PORT ?? 4173)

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
if (!lan.enabled && !isLoopbackAddress(hosts[0]) && hosts[0] !== 'localhost') console.warn(`[server] HOST=${hosts[0]}: the app's files are served beyond this computer. The API still answers only this computer's own pages (Host/Origin checks), and LAN collaboration needs COLLAB_LAN=1 with --lan instead.`)
if (process.env.AI_FAKE) console.warn('[ai] AI_FAKE is ignored by the production server.')
const extraHosts = process.env.AI_ALLOWED_HOSTS?.split(',').map((h) => h.trim()).filter(Boolean)
const proxy = createAiProxy({ extraHosts })
const market = createMarketProxy({ provider: providerFromEnv({ dev: false }), extraHosts })
const connections = createConnectionsProxy({ extraHosts })
const edgar = createEdgarProxy({ client: edgarClientFromEnv({ dev: false }), extraHosts })
// Live collaboration: REST under /api/collab/* and the WebSocket at /api/collab (server/collab/).
const collab = process.env.COLLAB === 'off' ? null : createCollabServer({ ...collabOptionsFromEnv(root), lan, port })
// Settings › API keys (browser version): write-only into .env.local, then the proxies above start over.
const keys = createKeysEndpoint({
  root,
  dev: false,
  lanEnabled: () => lan.enabled,
  relayActive: () => !!collab?.relayActive(),
  onChange: () => {
    proxy.reset()
    market.setProvider(providerFromEnv({ dev: false }))
    edgar.setClient(edgarClientFromEnv({ dev: false }))
  },
})

/** @param {import('node:http').IncomingMessage} req @param {import('node:http').ServerResponse} res */
const app = (req, res) => {
  // /api/* only from the app's own page, not from a worker on its origin (server/page-token.mjs).
  if (guardPageToken(req, res)) return
  // LAN mode: requests from other devices need an allowed host and a pass first (server/collab/lan.mjs).
  if (collab && !new URL(req.url ?? '/', 'http://localhost').pathname.startsWith('/api/collab') && collab.gate(req, res)) return
  keys.handle(req, res).then((handled) => handled || proxy.handle(req, res)).then((handled) => handled || market.handle(req, res)).then((handled) => handled || edgar.handle(req, res)).then((handled) => handled || connections.handle(req, res)).then((handled) => handled || (collab ? collab.handle(req, res) : false)).then((handled) => {
    if (handled) return
    // An /api/ path no endpoint answered is not a page: never the app shell with a 200.
    if (isApiPath(req.url)) {
      res.writeHead(404, API_NOT_FOUND_HEADERS).end('{"error":"Not found."}')
      return
    }
    if (req.method !== 'GET' && req.method !== 'HEAD') {
      res.writeHead(405).end()
      return
    }
    const file = fileIn(dist, new URL(req.url ?? '/', 'http://localhost').pathname)
    if (!file || !existsSync(file)) {
      res.writeHead(404).end('Not found. Run `npm run build` first.')
      return
    }
    const headers = staticHeaders(file, req.url, { local: isLoopbackRequest(req) }, dist)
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
