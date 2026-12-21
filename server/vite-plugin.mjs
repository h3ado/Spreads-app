// @ts-check
import { createServer as createHttpServer } from 'node:http'
import { createServer as createHttpsServer } from 'node:https'
import { createAiProxy } from './ai-proxy.mjs'
import { collabOptionsFromEnv, createCollabServer } from './collab/index.mjs'
import { lanBanner, lanSettings, readTls } from './collab/lan.mjs'
import { isLoopbackRequest } from './local-only.mjs'
import { createConnectionsProxy } from './connections/proxy.mjs'
import { loadServerEnv } from './env.mjs'
import { createMarketProxy, providerFromEnv } from './market-proxy.mjs'
import { createEdgarProxy, edgarClientFromEnv } from './edgar/proxy.mjs'
import { DEV_CSP, isDocumentRequest } from './csp.mjs'
import { guardPageToken, isApiPath } from './page-token.mjs'
import { API_NOT_FOUND_HEADERS } from './static.mjs'
import { sandboxCsp } from './sandbox-csp.mjs'
import { createKeysEndpoint } from './settings-keys.mjs'

/**
 * Mounts the AI proxy, the market-data proxy, the data-connections endpoint and live collaboration on the Vite dev and preview servers. Runs in the Vite (Node)
 * process only; nothing here is bundled into the page.
 *
 * AI_FAKE=1 replaces the Claude API with a scripted stream (server/fake.mjs) so the
 * assistant can be tried without credentials. It is honoured by the dev server only,
 * never by `vite preview` or the production server. MARKET_FAKE=1 does the same for
 * market data (server/market/providers/fake.mjs), and EDGAR_FAKE=1 for SEC EDGAR
 * (server/edgar/fake.mjs).
 *
 * LAN mode (server/collab/lan.mjs) needs `vite --mode lan` (`npm run dev:lan`) and
 * COLLAB_LAN=1: Vite itself stays on localhost, and a second listener on the private
 * address hands its requests and upgrades to the same server.
 *
 * @returns {import('vite').Plugin}
 */
export function aiProxyPlugin() {
  /** @type {import('./collab/lan.mjs').LanSettings} */
  let lan = { enabled: false, reason: 'off' }
  /** @param {{ middlewares: { use: (fn: (req: any, res: any, next: () => void) => void) => void }, httpServer?: import('node:http').Server | import('node:http2').Http2SecureServer | null }} server @param {boolean} dev */
  const mount = async (server, dev) => {
    loadServerEnv(process.cwd())
    const fake = dev && process.env.AI_FAKE === '1' ? await import('./fake.mjs') : null
    if (fake) console.warn('[ai] AI_FAKE=1: the assistant answers with a scripted stand-in, not Claude.')
    const extraHosts = process.env.AI_ALLOWED_HOSTS?.split(',').map((h) => h.trim()).filter(Boolean)
    const proxy = createAiProxy({
      fake: fake ? { reply: fake.fakeReply, events: fake.scriptEvents } : null,
      extraHosts,
    })
    const market = createMarketProxy({ provider: providerFromEnv({ dev }), extraHosts })
    const connections = createConnectionsProxy({ extraHosts })
    // SEC EDGAR company financials (server/edgar/); EDGAR_FAKE=1 serves a made-up company on the dev server only.
    const edgar = createEdgarProxy({ client: edgarClientFromEnv({ dev }), extraHosts })
    // Live collaboration (server/collab/): REST under /api/collab/*, WebSocket upgrades at /api/collab.
    const collab = process.env.COLLAB === 'off' ? null : createCollabServer({ ...collabOptionsFromEnv(process.cwd()), lan })
    // Settings › API keys (browser version): write-only into .env.local, then the proxies above start over.
    const keys = createKeysEndpoint({
      root: process.cwd(),
      dev,
      lanEnabled: () => lan.enabled,
      relayActive: () => !!collab?.relayActive(),
      onChange: () => {
        proxy.reset()
        market.setProvider(providerFromEnv({ dev }))
        edgar.setClient(edgarClientFromEnv({ dev }))
      },
      // Vite restarts itself (and reloads the page) when .env.local changes; this change is already
      // applied, so the watcher skips the file while it is written and picks it up again after.
      aroundWrite: (path, write) => {
        const watcher = /** @type {{ watcher?: { unwatch(path: string): unknown, add(path: string): unknown } }} */ (server).watcher
        watcher?.unwatch(path)
        try {
          write()
        } finally {
          if (watcher) setTimeout(() => watcher.add(path), 1500).unref()
        }
      },
    })
    if (collab && server.httpServer) collab.attach(/** @type {import('node:http').Server} */ (server.httpServer))
    if (collab && lan.enabled && server.httpServer) listenOnLan(/** @type {import('node:http').Server} */ (server.httpServer), lan, collab)
    else for (const line of lanBanner(lan, 0)) console.log(line)
    // /api/* only from the app's own page, not from a worker on its origin such as the script sandbox (server/page-token.mjs).
    server.middlewares.use((req, res, next) => {
      if (!guardPageToken(req, res)) next()
    })
    // LAN mode: requests from other devices need an allowed host and a pass before anything else (server/collab/lan.mjs).
    server.middlewares.use((req, res, next) => {
      if (collab && !String(req.url ?? '').startsWith('/api/collab') && collab.gate(req, res)) return
      next()
    })
    // The script sandbox worker gets its own Content-Security-Policy (server/sandbox-csp.mjs); the dev
    // server's pages get the production policy plus what hot reload needs (server/csp.mjs).
    server.middlewares.use((req, res, next) => {
      const csp = sandboxCsp(req.url, { local: isLoopbackRequest(req) })
      if (csp) res.setHeader('Content-Security-Policy', csp)
      else if (dev && isDocumentRequest(req)) res.setHeader('Content-Security-Policy', DEV_CSP)
      next()
    })
    server.middlewares.use((req, res, next) => {
      keys.handle(req, res).then((handled) => handled || proxy.handle(req, res)).then((handled) => handled || market.handle(req, res)).then((handled) => handled || edgar.handle(req, res)).then((handled) => handled || connections.handle(req, res)).then((handled) => handled || (collab ? collab.handle(req, res) : false)).then((handled) => {
        if (handled) return
        // An /api/ path no endpoint answered: a 404, not Vite's page fallback.
        if (isApiPath(req.url)) res.writeHead(404, API_NOT_FOUND_HEADERS).end('{"error":"Not found."}')
        else next()
      }, (error) => {
        console.error('[ai]', error instanceof Error ? error.message : error)
        if (!res.headersSent) res.statusCode = 500
        res.end()
      })
    })
  }
  return {
    name: 'ai-proxy',
    config: (_config, env) => {
      loadServerEnv(process.cwd())
      lan = lanSettings({ env: process.env, run: env.mode === 'lan', root: process.cwd() })
      // The dev server serves any file under the project; never the collaboration store or local settings.
      const fs = { deny: devServerDeny(process.cwd(), collabOptionsFromEnv(process.cwd()).dataDir) }
      if (!lan.enabled) return { server: { fs }, preview: {} }
      // Vite refuses Host names it does not know (IP addresses are always allowed).
      const https = lan.tls ? readTls(lan.tls) : undefined
      // COLLAB_BIND=0.0.0.0 (asked for explicitly): Vite itself listens everywhere; otherwise it stays on localhost.
      const host = lan.bind === '0.0.0.0' ? '0.0.0.0' : undefined
      return { server: { allowedHosts: lan.allowedHosts, https, host, fs }, preview: { allowedHosts: lan.allowedHosts, https, host } }
    },
    configureServer: (server) => mount(server, true),
    configurePreviewServer: (server) => mount(server, false),
  }
}

/** Vite's own list of files it never serves (server.fs.deny replaces it, so it is repeated here). */
const VITE_DENY = ['.env', '.env.*', '*.{crt,pem,key,p12,pfx,cer,der}', '.npmrc', '.yarnrc.yml', '**/.git/**']

/**
 * Files the dev server must never serve, even to a device invited in LAN mode: the
 * collaboration store (accounts, password and session hashes, every shared workbook),
 * wherever COLLAB_DATA_DIR puts it, and the project's local Claude settings.
 * Patterns with a slash are matched against absolute paths.
 * @param {string} root @param {string} dataDir
 */
export function devServerDeny(root, dataDir) {
  const abs = (/** @type {string} */ path) => path.replace(/\\/g, '/').replace(/\/+$/, '')
  return [...new Set([...VITE_DENY, '**/.collab-data/**', '**/.relay-data/**', `${abs(dataDir)}/**`, `${abs(root)}/.claude/**`])]
}

/**
 * Listens on the LAN address on the same port as Vite, once Vite listens, passing
 * requests and upgrades (the collaboration socket, hot reload) to Vite's own server.
 * @param {import('node:http').Server} vite
 * @param {import('./collab/lan.mjs').LanOn} lan
 * @param {ReturnType<typeof createCollabServer>} collab
 */
function listenOnLan(vite, lan, collab) {
  vite.once('listening', () => {
    const address = vite.address()
    const port = typeof address === 'object' && address ? address.port : 5173
    /** @type {import('node:http').RequestListener} */
    const forward = (req, res) => void vite.emit('request', req, res)
    const extra = lan.tls ? createHttpsServer(readTls(lan.tls), forward) : createHttpServer(forward)
    extra.on('upgrade', (req, socket, head) => {
      // The collaboration socket checks itself; others (hot reload) need what the page needs.
      if (!String(req.url ?? '').startsWith('/api/collab') && !collab.allowUpgrade(req)) return socket.destroy()
      vite.emit('upgrade', req, socket, head)
    })
    const hosts = lan.listen.filter((host) => host !== '127.0.0.1' && host !== '0.0.0.0')
    if (!hosts.length) for (const line of lanBanner(lan, port)) console.log(line)
    for (const host of hosts) {
      extra.listen(port, host, () => {
        for (const line of lanBanner(lan, port)) console.log(line)
      })
    }
    vite.once('close', () => extra.close())
  })
}
