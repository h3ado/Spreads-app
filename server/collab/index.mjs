// @ts-check
/**
 * Live collaboration server: REST endpoints for accounts, shared workbooks and
 * share links under /api/collab/*, and the WebSocket at /api/collab that carries
 * the mutation sync and presence (hub.mjs).
 *
 * By default hosting is this machine only: the servers that mount this bind to
 * 127.0.0.1, every request must carry a Host (and, for writes and the socket, an
 * Origin) naming localhost on the server's port, and access to a document needs a
 * session (HttpOnly cookie) plus ownership or a share-link grant. Nothing trusts
 * the network. LAN mode (lan.mjs; opt-in, off by default) adds a private address,
 * and for requests from other devices: allowed host names, a LAN pass from a share
 * link before anything else is served, guests only through links that allow them,
 * rate limits, and owner controls (device addresses, kick) for this Mac's own
 * sessions and accounts named in COLLAB_OWNERS.
 *
 *   GET    /api/collab/status                    { enabled, user }
 *   POST   /api/collab/auth/register             { name, password, color? }
 *   POST   /api/collab/auth/login                { name, password }
 *   POST   /api/collab/auth/guest                { name, color? }
 *   POST   /api/collab/auth/logout
 *   PATCH  /api/collab/auth/me                   { name?, color? }
 *   GET    /api/collab/docs                      documents this user can open
 *   POST   /api/collab/docs                      { name, workbook } -> { id }
 *   GET    /api/collab/docs/:id                  { id, name, role, ... }
 *   DELETE /api/collab/docs/:id                  owner only
 *   GET    /api/collab/docs/:id/links            owner only
 *   POST   /api/collab/docs/:id/links            { role, expiresInHours? } -> { link, token } (token shown once)
 *   POST   /api/collab/docs/:id/links/:link/revoke
 *   GET    /api/collab/docs/:id/connected        owner only
 *   GET    /api/collab/docs/:id/history?sheet=&row=&col=[&rev=]   changes to one cell, newest first (any member)
 *   GET    /api/collab/docs/:id/changes?since=<ms> | ?rev= [&snapshot=1]   journal since then (+ the cells at that revision when the journal does not cover it) (any member)
 *   POST   /api/collab/links/redeem              { token } -> { docId, role, name }
 *   POST   /api/collab/lan/enter                 { token } -> sets the LAN pass cookie (other devices, LAN mode)
 *   GET    /api/collab/network                   { lan, bind?, urls?, open, tls, you: { local, admin } }
 *   GET    /api/collab/sessions[?doc=]           every live connection with its device address (owner controls)
 *   POST   /api/collab/sessions/:id/kick         closes it, ends its sign-in and LAN pass (owner controls)
 *   GET    /api/collab/relay/settings            internet relays the user entered (this computer only; relay-proxy.mjs)
 *   POST   /api/collab/relay/settings            { add?, remove? }
 *   WS     /api/collab/relay?relay=<url>         a pipe to one of those relays (this computer only)
 */
import { resolve } from 'node:path'
import { WebSocketServer } from 'ws'
import { isLoopbackAddress } from '../local-only.mjs'
import { hasPageToken } from '../page-token.mjs'
import { checkOrigin } from '../validate.mjs'
import { AuthError, cleanName, clearedSessionCookie, publicUser, readSessionCookie, sessionCookie, sha256, UserStore } from './auth.mjs'
import { lanPassCookie, LanPasses, lanUrls, RateLimiter, readLanPassCookie, GATE_PAGE } from './lan.mjs'
import { CollabHub } from './hub.mjs'
import { createRelayProxy, RELAY_SOCKET_PATH } from './relay-proxy.mjs'
import { DocStore, isDocId, isLinkRole, roleFor } from './store.mjs'

export const MAX_UPLOAD_BYTES = 64 * 1024 * 1024
const SOCKET_PATH = '/api/collab'

/**
 * @typedef {import('node:http').IncomingMessage} Request
 * @typedef {import('node:http').ServerResponse} Response
 * @typedef {{
 *   dataDir?: string,
 *   compactEvery?: number,
 *   historyDays?: number,
 *   extraHosts?: string[],
 *   secureCookies?: boolean,
 *   log?: (message: string) => void,
 *   lan?: import('./lan.mjs').LanSettings,
 *   port?: number,
 *   owners?: string[],
 *   clientAddress?: (req: Request) => string | undefined,
 *   limits?: { signIn?: number, links?: number, windowMs?: number },
 *   pageToken?: boolean,
 * }} CollabOptions
 */

/** Options from the environment (COLLAB_* in .env.local or the shell). @param {string} root */
export function collabOptionsFromEnv(root) {
  const list = (/** @type {string | undefined} */ value) => value?.split(',').map((item) => item.trim()).filter(Boolean)
  return {
    dataDir: resolve(root, process.env.COLLAB_DATA_DIR || '.collab-data'),
    compactEvery: Number(process.env.COLLAB_COMPACT_EVERY) || 200,
    historyDays: process.env.COLLAB_HISTORY_DAYS ? Number(process.env.COLLAB_HISTORY_DAYS) : undefined,
    extraHosts: list(process.env.COLLAB_ALLOWED_HOSTS),
    secureCookies: process.env.COLLAB_SECURE_COOKIES === '1',
    owners: list(process.env.COLLAB_OWNERS),
  }
}

/** @param {Response} res @param {number} status @param {unknown} body @param {Record<string, string>} [headers] */
function sendJson(res, status, body, headers = {}) {
  res.writeHead(status, { 'content-type': 'application/json; charset=utf-8', 'cache-control': 'no-store', ...headers })
  res.end(JSON.stringify(body))
}

/** @param {Request} req @param {number} limit @returns {Promise<unknown>} */
function readJsonBody(req, limit) {
  return new Promise((resolvePromise, reject) => {
    let size = 0
    /** @type {Buffer[]} */
    const chunks = []
    req.on('data', (chunk) => {
      size += chunk.length
      if (size > limit) {
        reject(new AuthError(413, 'Too large.'))
        req.destroy()
      } else chunks.push(chunk)
    })
    req.on('end', () => {
      if (!chunks.length) return resolvePromise({})
      try {
        resolvePromise(JSON.parse(Buffer.concat(chunks).toString('utf8')))
      } catch {
        reject(new AuthError(400, 'The body is not JSON.'))
      }
    })
    req.on('error', reject)
  })
}

/** @param {CollabOptions} [options] */
export function createCollabServer(options = {}) {
  const dataDir = options.dataDir ?? resolve('.collab-data')
  const users = new UserStore(dataDir)
  const store = new DocStore(dataDir)
  const log = options.log ?? ((message) => console.log(message))
  const hub = new CollabHub({ store, users, compactEvery: options.compactEvery, historyDays: options.historyDays, log })
  // LAN mode (lan.mjs): only when the caller passes enabled settings; nothing here can turn it on.
  const lan = options.lan?.enabled ? options.lan : null
  const extraHosts = lan ? [...new Set([...lan.allowedHosts, ...(options.extraHosts ?? [])])] : options.extraHosts
  // Secure only over HTTPS: browsers drop a Secure cookie set over plain HTTP on a LAN address.
  const cookieOptions = { secure: !!options.secureCookies || !!lan?.tls }
  const passes = lan ? new LanPasses(dataDir) : null
  const owners = new Set((options.owners ?? []).map((name) => name.toLowerCase()))
  const windowMs = options.limits?.windowMs ?? 60_000
  const signInLimit = new RateLimiter({ limit: options.limits?.signIn ?? 10, windowMs })
  const linkLimit = new RateLimiter({ limit: options.limits?.links ?? 20, windowMs })
  // Internet collaboration: a pipe to the user's own relay (relay-proxy.mjs), this computer only.
  const relayProxy = createRelayProxy({ dataDir, log })
  const sweep = setInterval(() => hub.sweepExpired(), 30_000)
  sweep.unref?.()

  /** @param {Request} req */
  const userOf = (req) => users.userForToken(readSessionCookie(req.headers.cookie))

  /** The TCP peer address (never a header). @param {Request} req */
  const addressOf = (req) => (options.clientAddress ? options.clientAddress(req) : req.socket.remoteAddress) ?? ''
  /** Whether a request comes from this machine. @param {Request} req */
  const isLocal = (req) => isLoopbackAddress(addressOf(req))

  /** @param {string} docId @param {string} linkId */
  const linkActive = (docId, linkId) => {
    const link = store.meta(docId)?.links.find((candidate) => candidate.id === linkId)
    return !!link && !link.revoked && (!link.expires || Date.parse(link.expires) > Date.now())
  }
  /** The device's LAN pass, if it has a good one. @param {Request} req */
  const passOf = (req) => (passes ? passes.check(readLanPassCookie(req.headers.cookie), linkActive) : null)

  /**
   * Owner controls (device addresses, kick, the network addresses): a session on
   * this machine, or a signed-in account named in COLLAB_OWNERS.
   * @param {Request} req @param {import('./auth.mjs').StoredUser | null} user
   */
  const isAdmin = (req, user) => isLocal(req) || (!!user && !user.guest && owners.has(user.name.toLowerCase()))

  /**
   * Account names listed in COLLAB_OWNERS carry owner controls from any device, so such an
   * account can be created (or an account renamed to one) only on this machine: otherwise
   * whoever registers a listed name first from the network would become an owner.
   * @param {Request} req @param {unknown} name
   */
  const reservedName = (req, name) => {
    const clean = cleanName(name)
    if (clean && owners.has(clean.toLowerCase()) && !isLocal(req)) throw new AuthError(403, 'That name is reserved for an owner of this computer. Create it on the computer running the app, or choose another name.')
  }

  /** @param {RateLimiter} limiter @param {Request} req */
  const limit = (limiter, req) => {
    if (!lan || isLocal(req)) return
    const verdict = limiter.hit(addressOf(req))
    if (!verdict.ok) throw Object.assign(new AuthError(429, 'Too many attempts from this device. Wait a minute and try again.'), { retryAfter: verdict.retryAfter })
  }

  /** @param {Request} req */
  const origin = (req) => checkOrigin({
    method: req.method,
    host: req.headers.host,
    origin: /** @type {string | undefined} */ (req.headers.origin),
    secFetchSite: /** @type {string | undefined} */ (req.headers['sec-fetch-site']),
  }, { port: req.socket.localPort ?? 0, extraHosts })

  /**
   * LAN mode: gates everything that is not the collaboration API (the page, its
   * files, other endpoints) for requests from other devices. Returns true when it
   * answered the request itself.
   * @param {Request} req @param {Response} res
   */
  function gate(req, res) {
    if (!lan || isLocal(req)) return false
    const verdict = origin(req)
    if (!verdict.ok) {
      res.writeHead(403, { 'content-type': 'text/plain; charset=utf-8', 'cache-control': 'no-store' }).end(verdict.message)
      return true
    }
    if (lan.open || passOf(req)) return false
    const accept = String(req.headers.accept ?? '')
    if ((req.method === 'GET' || req.method === 'HEAD') && accept.includes('text/html')) {
      res.writeHead(200, { 'content-type': 'text/html; charset=utf-8', 'cache-control': 'no-store', 'x-frame-options': 'DENY', 'referrer-policy': 'no-referrer' })
      res.end(req.method === 'HEAD' ? undefined : GATE_PAGE)
    } else {
      res.writeHead(403, { 'content-type': 'text/plain; charset=utf-8', 'cache-control': 'no-store' }).end('Open the share link you were sent first.')
    }
    return true
  }

  /**
   * LAN mode: whether a WebSocket upgrade that is not the collaboration socket (Vite's
   * hot reload) may go ahead. From other devices: an allowed Host/Origin and a pass.
   * @param {Request} req
   */
  function allowUpgrade(req) {
    if (!lan || isLocal(req)) return true
    if (!checkOrigin({ method: 'GET', host: req.headers.host, origin: /** @type {string | undefined} */ (req.headers.origin) }, { port: req.socket.localPort ?? 0, extraHosts }).ok) return false
    return lan.open || !!passOf(req)
  }

  /** @param {import('./store.mjs').DocMeta} meta @param {string} userId */
  const docSummary = (meta, userId) => {
    const owner = users.get(meta.ownerId)
    return { id: meta.id, name: meta.name, role: roleFor(meta, userId), owner: owner ? publicUser(owner) : null, created: meta.created, updated: meta.updated, connected: hub.connected(meta.id).length }
  }

  /**
   * @param {Request} req
   * @param {Response} res
   * @returns {Promise<boolean>} whether the request was for this API
   */
  async function handle(req, res) {
    const url = new URL(req.url ?? '/', 'http://localhost')
    if (url.pathname !== SOCKET_PATH && !url.pathname.startsWith(`${SOCKET_PATH}/`)) return false
    const verdict = origin(req)
    if (!verdict.ok) {
      sendJson(res, 403, { error: verdict.message })
      return true
    }
    const method = req.method ?? 'GET'
    const parts = url.pathname.slice(SOCKET_PATH.length).split('/').filter(Boolean)
    // From another device in LAN mode, only the status and the link check work before a pass (or COLLAB_LAN_OPEN=1).
    if (lan && !isLocal(req) && !lan.open && !passOf(req)) {
      const before = (method === 'GET' && (parts[0] === 'status' || parts[0] === 'network')) || (method === 'POST' && parts[0] === 'lan' && parts[1] === 'enter')
      if (!before) {
        sendJson(res, 403, { error: 'This spreadsheet is shared on the network by invitation: open the share link you were sent.' })
        return true
      }
    }
    try {
      await route(req, res, method, parts)
    } catch (error) {
      const status = error instanceof AuthError ? error.status : 500
      if (status === 500) log(`[collab] ${error instanceof Error ? error.message : String(error)}`)
      const retryAfter = /** @type {{ retryAfter?: number }} */ (error).retryAfter
      if (!res.headersSent) sendJson(res, status, { error: status === 500 ? 'The collaboration server failed.' : /** @type {Error} */ (error).message }, retryAfter ? { 'retry-after': String(retryAfter) } : {})
      else res.end()
    }
    return true
  }

  /** @param {Request} req @param {Response} res @param {string} method @param {string[]} parts */
  async function route(req, res, method, parts) {
    const [head, id, sub, linkId, action] = parts
    if (head === 'relay') {
      const answer = await relayProxy.route(req, method, parts.slice(1), isLocal(req), readJsonBody)
      return sendJson(res, answer.status, answer.body)
    }
    if (head === 'status' && method === 'GET') {
      const user = userOf(req)
      return sendJson(res, 200, { enabled: true, user: user ? publicUser(user) : null })
    }
    if (head === 'network' && method === 'GET') {
      const user = userOf(req)
      const admin = isAdmin(req, user)
      const port = options.port ?? req.socket.localPort ?? 0
      return sendJson(res, 200, {
        lan: !!lan,
        bind: lan ? lan.bind : null,
        open: !!lan?.open,
        tls: !!lan?.tls,
        ...(lan && admin ? { urls: lanUrls(lan, port) } : {}),
        you: { local: isLocal(req), admin },
      })
    }
    if (head === 'lan' && id === 'enter' && method === 'POST') {
      // Not needed on this machine or when LAN mode is off; answered the same so the page can always ask.
      if (!lan || !passes || isLocal(req)) return sendJson(res, 200, { ok: true, needed: false })
      limit(linkLimit, req)
      const body = /** @type {Record<string, unknown>} */ (await readJsonBody(req, 4 * 1024))
      const { link, meta } = activeLink(body.token)
      const token = passes.issue({ docId: meta.id, linkId: link.id, guests: link.guests !== false })
      return sendJson(res, 200, { ok: true, needed: true, guests: link.guests !== false }, { 'set-cookie': lanPassCookie(token, { secure: cookieOptions.secure }) })
    }
    if (head === 'sessions') {
      const user = userOf(req)
      if (!isAdmin(req, user)) throw new AuthError(403, 'Only the owner of this server sees and ends sessions.')
      if (!id && method === 'GET') {
        const docId = new URL(req.url ?? '/', 'http://localhost').searchParams.get('doc')
        return sendJson(res, 200, { sessions: hub.sessions(docId || null) })
      }
      if (id && sub === 'kick' && method === 'POST') {
        const kicked = hub.kick(id)
        if (!kicked) throw new AuthError(404, 'That session is not connected.')
        users.endSessionHash(kicked.sessionHash)
        if (kicked.passHash) passes?.revoke(kicked.passHash)
        return sendJson(res, 200, { ok: true, closed: kicked.count })
      }
    }
    if (head === 'auth') {
      if (method === 'POST' && (id === 'register' || id === 'login' || id === 'guest')) {
        if (lan && !isLocal(req)) {
          limit(signInLimit, req)
          // New people from another device only through a link that allows them.
          if (id !== 'login' && !passOf(req)?.guests) throw new AuthError(403, 'Joining from another device needs a share link that allows guests. Ask the owner for one.')
        }
        const body = /** @type {Record<string, unknown>} */ (await readJsonBody(req, 16 * 1024))
        if (id === 'register') reservedName(req, body.name)
        const user = id === 'register' ? await users.register(body) : id === 'login' ? await users.login(body) : users.guest(body)
        users.endSession(readSessionCookie(req.headers.cookie))
        const token = users.createSession(user.id)
        return sendJson(res, 200, { user: publicUser(user) }, { 'set-cookie': sessionCookie(token, cookieOptions) })
      }
      if (method === 'POST' && id === 'logout') {
        users.endSession(readSessionCookie(req.headers.cookie))
        return sendJson(res, 200, { ok: true }, { 'set-cookie': clearedSessionCookie(cookieOptions) })
      }
      if (method === 'PATCH' && id === 'me') {
        const user = requireUser(req)
        const change = /** @type {Record<string, unknown>} */ (await readJsonBody(req, 16 * 1024))
        if (change.name !== undefined && !user.guest && cleanName(change.name)?.toLowerCase() !== user.name.toLowerCase()) reservedName(req, change.name)
        const updated = users.update(user.id, change)
        return sendJson(res, 200, { user: publicUser(updated) })
      }
    }
    if (head === 'docs') {
      const user = requireUser(req)
      if (!id) {
        if (method === 'GET') return sendJson(res, 200, { docs: store.list().filter((meta) => roleFor(meta, user.id)).map((meta) => docSummary(meta, user.id)).sort((a, b) => b.updated.localeCompare(a.updated)) })
        if (method === 'POST') {
          if (lan && !isAdmin(req, user)) throw new AuthError(403, 'Only the owner of this server shares new workbooks from another device.')
          const body = /** @type {Record<string, unknown>} */ (await readJsonBody(req, MAX_UPLOAD_BYTES))
          const name = typeof body.name === 'string' && body.name.trim() ? body.name.trim().slice(0, 120) : 'Shared workbook'
          if (!body.workbook || typeof body.workbook !== 'object' || Array.isArray(body.workbook)) throw new AuthError(400, 'Send the workbook to share.')
          const meta = store.create({ name, ownerId: user.id, workbook: /** @type {Record<string, unknown>} */ (body.workbook) })
          return sendJson(res, 200, docSummary(meta, user.id))
        }
      }
      if (!isDocId(id)) throw new AuthError(404, 'No such document.')
      const meta = store.meta(id)
      const role = meta ? roleFor(meta, user.id) : null
      if (!meta || !role) throw new AuthError(404, 'No such document, or no access to it.')
      if (!sub) {
        if (method === 'GET') return sendJson(res, 200, docSummary(meta, user.id))
        if (method === 'DELETE') {
          if (role !== 'owner') throw new AuthError(403, 'Only the owner can delete a shared workbook.')
          hub.removed(id)
          store.remove(id)
          return sendJson(res, 200, { ok: true })
        }
      }
      // Cell history: every member may read it (viewers too); it never names another document.
      if ((sub === 'history' || sub === 'changes') && method === 'GET') {
        const query = new URL(req.url ?? '/', 'http://localhost').searchParams
        return sendJson(res, 200, sub === 'history' ? cellHistory(id, query) : changesSince(id, query))
      }
      if (role !== 'owner') throw new AuthError(403, 'Only the owner manages sharing.')
      if (sub === 'connected' && method === 'GET') return sendJson(res, 200, { connected: hub.connected(id, { devices: isAdmin(req, user) }) })
      if (sub === 'links') {
        if (!linkId && method === 'GET') return sendJson(res, 200, { links: meta.links.map(publicLink) })
        if (!linkId && method === 'POST') {
          const body = /** @type {Record<string, unknown>} */ (await readJsonBody(req, 16 * 1024))
          const linkRole = /** @type {import('./store.mjs').LinkRole} */ (body.role)
          if (!isLinkRole(linkRole)) throw new AuthError(400, 'A link gives view or edit access.')
          const hours = body.expiresInHours == null ? null : Number(body.expiresInHours)
          if (hours !== null && (!Number.isFinite(hours) || hours <= 0 || hours > 24 * 366)) throw new AuthError(400, 'Expiry is 1 hour to a year.')
          const { link, token } = store.addLink(meta, { role: linkRole, expiresInHours: hours, createdBy: user.id, guests: body.guests !== false })
          return sendJson(res, 200, { link: publicLink(link), token })
        }
        if (linkId && action === 'revoke' && method === 'POST') {
          const link = meta.links.find((candidate) => candidate.id === linkId)
          if (!link) throw new AuthError(404, 'No such link.')
          link.revoked = true
          store.saveMeta(meta)
          hub.reauthorize(id)
          return sendJson(res, 200, { link: publicLink(link) })
        }
      }
    }
    if (head === 'links' && id === 'redeem' && method === 'POST') {
      const user = requireUser(req)
      limit(linkLimit, req)
      const body = /** @type {Record<string, unknown>} */ (await readJsonBody(req, 4 * 1024))
      const { meta, link } = activeLink(body.token)
      if (meta.ownerId !== user.id && !meta.grants.some((grant) => grant.userId === user.id && grant.linkId === link.id)) {
        meta.grants.push({ userId: user.id, linkId: link.id, at: new Date().toISOString() })
        store.saveMeta(meta)
        hub.reauthorize(meta.id)
      }
      return sendJson(res, 200, { docId: meta.id, name: meta.name, role: roleFor(meta, user.id) })
    }
    throw new AuthError(404, 'Not found.')
  }

  /** The document and link a share token names, if the link is still good. @param {unknown} token */
  function activeLink(token) {
    const found = store.findLink(typeof token === 'string' ? token : '')
    if (!found) throw new AuthError(404, 'That share link is not valid.')
    if (found.link.revoked) throw new AuthError(410, 'That share link was revoked.')
    if (found.link.expires && Date.parse(found.link.expires) <= Date.now()) throw new AuthError(410, 'That share link has expired.')
    return found
  }

  /** Author ids to { id, name, color } (null for accounts that no longer exist). @param {Iterable<string>} ids */
  const authorsOf = (ids) => {
    /** @type {Record<string, { id: string, name: string, color: string } | null>} */
    const out = {}
    for (const authorId of ids) {
      if (authorId in out) continue
      const author = users.get(authorId)
      out[authorId] = author ? { id: author.id, name: author.name, color: author.color } : null
    }
    return out
  }

  /** @param {URLSearchParams} query @param {string} key */
  const intParam = (query, key) => {
    const text = query.get(key)
    const value = text === null || text === '' ? NaN : Number(text)
    return Number.isInteger(value) && value >= 0 ? value : null
  }

  /** @param {string} docId @param {URLSearchParams} query */
  function cellHistory(docId, query) {
    const sheetId = query.get('sheet') ?? ''
    const row = intParam(query, 'row')
    const col = intParam(query, 'col')
    if (!sheetId || sheetId.length > 100 || row === null || col === null) throw new AuthError(400, 'Name the cell: sheet, row and col.')
    const doc = hub.load(docId)
    if (!doc) throw new AuthError(404, 'No such document.')
    const { journal } = hub.history(doc)
    const rev = intParam(query, 'rev')
    const result = journal.cellHistory({ sheetId, row, col, rev: rev ?? undefined })
    const records = journal.records()
    const authors = authorsOf([...result.changes.map((change) => change.author), ...(result.born ? [result.born.author] : [])])
    return {
      head: doc.rev,
      rev: rev ?? doc.rev,
      changes: result.changes.map((change) => ({ ...change, author: authors[change.author] ?? null })),
      born: result.born ? { ...result.born, author: authors[result.born.author] ?? null } : null,
      truncated: result.truncated,
      journalStart: records.length ? records[0].time : null,
    }
  }

  /** @param {string} docId @param {URLSearchParams} query */
  function changesSince(docId, query) {
    const doc = hub.load(docId)
    if (!doc) throw new AuthError(404, 'No such document.')
    const { journal } = hub.history(doc)
    const since = intParam(query, 'since')
    let baseRev = intParam(query, 'rev')
    let covered = true
    if (baseRev === null) {
      if (since === null) throw new AuthError(400, 'Say since when: since (ms) or rev.')
      const found = journal.revisionAt(since)
      baseRev = found.rev
      covered = found.covered
    }
    baseRev = Math.min(baseRev, doc.rev)
    const records = journal.after(baseRev)
    // When the journal holds every change since then, it is the answer; the rebuilt cells are sent only when asked for (snapshot=1) or needed.
    const state = !covered || query.get('snapshot') === '1' ? hub.stateAt(doc, baseRev) : null
    return {
      head: doc.rev,
      baseRev,
      covered,
      snapshot: state ? { rev: state.rev, exact: state.exact, workbook: state.workbook } : null,
      records,
      authors: authorsOf(records.map((record) => record.author)),
    }
  }

  /** @param {Request} req */
  function requireUser(req) {
    const user = userOf(req)
    if (!user) throw new AuthError(401, 'Sign in first.')
    return user
  }

  const wss = new WebSocketServer({ noServer: true, maxPayload: MAX_UPLOAD_BYTES })

  /**
   * Takes WebSocket upgrades for /api/collab on an HTTP server; other upgrades
   * (Vite's hot reload) are left alone.
   * @param {import('node:http').Server} httpServer
   */
  function attach(httpServer) {
    httpServer.on('upgrade', (req, socket, head) => {
      const url = new URL(req.url ?? '/', 'http://localhost')
      if (url.pathname !== SOCKET_PATH && url.pathname !== RELAY_SOCKET_PATH) return
      const refuse = (/** @type {number} */ status, /** @type {string} */ text) => {
        socket.write(`HTTP/1.1 ${status} ${text}\r\nConnection: close\r\nContent-Length: 0\r\n\r\n`)
        socket.destroy()
      }
      // A WebSocket handshake always carries Origin in browsers; require it so other sites cannot connect.
      if (!req.headers.origin) return refuse(403, 'Forbidden')
      const verdict = checkOrigin({ method: 'POST', host: req.headers.host, origin: req.headers.origin, secFetchSite: undefined }, { port: req.socket.localPort ?? 0, extraHosts })
      if (!verdict.ok) return refuse(403, 'Forbidden')
      // Only the app's own page, not a worker on its origin such as the script sandbox (server/page-token.mjs).
      // REST calls are checked by the servers that mount this; the socket is checked here. `pageToken: false` only in tests.
      if (options.pageToken !== false && !hasPageToken(req)) return refuse(403, 'Forbidden')
      const local = isLocal(req)
      // The relay pipe serves this computer's page only (no sign-in: internet names are self-declared).
      if (url.pathname === RELAY_SOCKET_PATH) return local ? relayProxy.upgrade(req, socket, head, wss) : refuse(403, 'Forbidden')
      const passToken = readLanPassCookie(req.headers.cookie)
      if (lan && !local && !lan.open && !passOf(req)) return refuse(403, 'Forbidden')
      const token = readSessionCookie(req.headers.cookie)
      const user = users.userForToken(token)
      if (!user) return refuse(401, 'Unauthorized')
      wss.handleUpgrade(req, socket, head, (ws) => {
        const session = hub.connect({
          send: (message) => {
            if (ws.readyState === ws.OPEN) ws.send(JSON.stringify(message))
          },
          close: (code, reason) => ws.close(code, reason),
        }, user, { address: addressOf(req) || null, local, sessionHash: token ? sha256(token) : null, passHash: passToken ? LanPasses.hashOf(passToken) : null })
        ws.on('message', (data) => {
          let message
          try {
            message = JSON.parse(data.toString())
          } catch {
            return
          }
          session.message(message)
        })
        ws.on('close', () => session.close())
        ws.on('error', () => session.close())
      })
    })
  }

  return {
    handle,
    attach,
    /** Whether a workbook is shared over an internet relay right now. */
    relayActive: () => relayProxy.active(),
    gate,
    allowUpgrade,
    lan,
    hub,
    users,
    store,
    relayProxy,
    close() {
      clearInterval(sweep)
      relayProxy.close()
      for (const client of wss.clients) client.terminate()
      wss.close()
    },
  }
}

/** A link as the owner sees it: never the token or its hash. @param {import('./store.mjs').ShareLink} link */
function publicLink(link) {
  return { id: link.id, role: link.role, hint: link.hint, created: link.created, expires: link.expires, revoked: link.revoked, guests: link.guests !== false, active: !link.revoked && (!link.expires || Date.parse(link.expires) > Date.now()) }
}

