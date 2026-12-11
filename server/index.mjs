// @ts-check
/**
 * Production server: serves the built app from dist/, the AI proxy, the market-data
 * proxy, the data-connections endpoint and live collaboration on the same origin (`npm run build && npm run serve`). Listens on 127.0.0.1 only unless HOST
 * is set, because the proxy spends the signed-in user's API credits.
 */
import { createReadStream, existsSync, statSync } from 'node:fs'
import { createServer } from 'node:http'
import { extname, join, normalize, resolve, sep } from 'node:path'
import { fileURLToPath } from 'node:url'
import { createAiProxy } from './ai-proxy.mjs'
import { collabOptionsFromEnv, createCollabServer } from './collab/index.mjs'
import { createConnectionsProxy } from './connections/proxy.mjs'
import { loadServerEnv } from './env.mjs'
import { createMarketProxy, providerFromEnv } from './market-proxy.mjs'
import { sandboxCsp } from './sandbox-csp.mjs'

const root = resolve(fileURLToPath(new URL('..', import.meta.url)))
const dist = join(root, 'dist')
const host = process.env.HOST ?? '127.0.0.1'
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
if (process.env.AI_FAKE) console.warn('[ai] AI_FAKE is ignored by the production server.')
const extraHosts = process.env.AI_ALLOWED_HOSTS?.split(',').map((h) => h.trim()).filter(Boolean)
const proxy = createAiProxy({ extraHosts })
const market = createMarketProxy({ provider: providerFromEnv({ dev: false }), extraHosts })
const connections = createConnectionsProxy({ extraHosts })
// Live collaboration: REST under /api/collab/* and the WebSocket at /api/collab (server/collab/).
const collab = process.env.COLLAB === 'off' ? null : createCollabServer(collabOptionsFromEnv(root))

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

const server = createServer((req, res) => {
  proxy.handle(req, res).then((handled) => handled || market.handle(req, res)).then((handled) => handled || connections.handle(req, res)).then((handled) => handled || (collab ? collab.handle(req, res) : false)).then((handled) => {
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
    const csp = sandboxCsp(req.url)
    if (csp) headers['content-security-policy'] = csp
    res.writeHead(200, headers)
    if (req.method === 'HEAD') res.end()
    else createReadStream(file).pipe(res)
  }, (error) => {
    console.error('[server]', error instanceof Error ? error.message : error)
    if (!res.headersSent) res.writeHead(500)
    res.end()
  })
})

collab?.attach(server)
server.listen(port, host, () => console.log(`Spreadsheet app on http://${host === '127.0.0.1' ? 'localhost' : host}:${port}/`))
