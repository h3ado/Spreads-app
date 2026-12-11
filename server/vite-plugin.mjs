// @ts-check
import { createAiProxy } from './ai-proxy.mjs'
import { collabOptionsFromEnv, createCollabServer } from './collab/index.mjs'
import { createConnectionsProxy } from './connections/proxy.mjs'
import { loadServerEnv } from './env.mjs'
import { createMarketProxy, providerFromEnv } from './market-proxy.mjs'
import { sandboxCsp } from './sandbox-csp.mjs'

/**
 * Mounts the AI proxy, the market-data proxy, the data-connections endpoint and live collaboration on the Vite dev and preview servers. Runs in the Vite (Node)
 * process only; nothing here is bundled into the page.
 *
 * AI_FAKE=1 replaces the Claude API with a scripted stream (server/fake.mjs) so the
 * assistant can be tried without credentials. It is honoured by the dev server only,
 * never by `vite preview` or the production server. MARKET_FAKE=1 does the same for
 * market data (server/market/providers/fake.mjs).
 *
 * @returns {import('vite').Plugin}
 */
export function aiProxyPlugin() {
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
    // Live collaboration (server/collab/): REST under /api/collab/*, WebSocket upgrades at /api/collab.
    const collab = process.env.COLLAB === 'off' ? null : createCollabServer(collabOptionsFromEnv(process.cwd()))
    if (collab && server.httpServer) collab.attach(/** @type {import('node:http').Server} */ (server.httpServer))
    // The script sandbox worker gets its own Content-Security-Policy (server/sandbox-csp.mjs).
    server.middlewares.use((req, res, next) => {
      const csp = sandboxCsp(req.url)
      if (csp) res.setHeader('Content-Security-Policy', csp)
      next()
    })
    server.middlewares.use((req, res, next) => {
      proxy.handle(req, res).then((handled) => handled || market.handle(req, res)).then((handled) => handled || connections.handle(req, res)).then((handled) => handled || (collab ? collab.handle(req, res) : false)).then((handled) => {
        if (!handled) next()
      }, (error) => {
        console.error('[ai]', error instanceof Error ? error.message : error)
        if (!res.headersSent) res.statusCode = 500
        res.end()
      })
    })
  }
  return {
    name: 'ai-proxy',
    configureServer: (server) => mount(server, true),
    configurePreviewServer: (server) => mount(server, false),
  }
}
