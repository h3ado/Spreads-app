// @ts-check
/**
 * Live collaboration server: REST endpoints for accounts, shared workbooks and
 * share links under /api/collab/*, and the WebSocket at /api/collab that carries
 * the mutation sync and presence (hub.mjs).
 *
 * Hosting is this machine only for now: the servers that mount this bind to
 * 127.0.0.1, every request must carry a Host (and, for writes and the socket, an
 * Origin) naming localhost on the server's port, and access to a document needs a
 * session (HttpOnly cookie) plus ownership or a share-link grant. Nothing trusts
 * the network. Later LAN or internet hosting would set COLLAB_ALLOWED_HOSTS (the
 * names the page is served under), bind HOST to an interface, put TLS in front and
 * turn on COLLAB_SECURE_COOKIES; none of that is on by default.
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
 */
import { resolve } from 'node:path'
import { WebSocketServer } from 'ws'
import { checkOrigin } from '../validate.mjs'
import { AuthError, clearedSessionCookie, publicUser, readSessionCookie, sessionCookie, UserStore } from './auth.mjs'
import { CollabHub } from './hub.mjs'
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
  const cookieOptions = { secure: !!options.secureCookies }
  const sweep = setInterval(() => hub.sweepExpired(), 30_000)
  sweep.unref?.()

  /** @param {Request} req */
  const userOf = (req) => users.userForToken(readSessionCookie(req.headers.cookie))

  /** @param {Request} req */
  const origin = (req) => checkOrigin({
    method: req.method,
    host: req.headers.host,
    origin: /** @type {string | undefined} */ (req.headers.origin),
    secFetchSite: /** @type {string | undefined} */ (req.headers['sec-fetch-site']),
  }, { port: req.socket.localPort ?? 0, extraHosts: options.extraHosts })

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
    try {
      await route(req, res, method, parts)
    } catch (error) {
      const status = error instanceof AuthError ? error.status : 500
      if (status === 500) log(`[collab] ${error instanceof Error ? error.message : String(error)}`)
      if (!res.headersSent) sendJson(res, status, { error: status === 500 ? 'The collaboration server failed.' : /** @type {Error} */ (error).message })
      else res.end()
    }
    return true
  }

  /** @param {Request} req @param {Response} res @param {string} method @param {string[]} parts */
  async function route(req, res, method, parts) {
    const [head, id, sub, linkId, action] = parts
    if (head === 'status' && method === 'GET') {
      const user = userOf(req)
      return sendJson(res, 200, { enabled: true, user: user ? publicUser(user) : null })
    }
    if (head === 'auth') {
      if (method === 'POST' && (id === 'register' || id === 'login' || id === 'guest')) {
        const body = /** @type {Record<string, unknown>} */ (await readJsonBody(req, 16 * 1024))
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
        const updated = users.update(user.id, /** @type {Record<string, unknown>} */ (await readJsonBody(req, 16 * 1024)))
        return sendJson(res, 200, { user: publicUser(updated) })
      }
    }
    if (head === 'docs') {
      const user = requireUser(req)
      if (!id) {
        if (method === 'GET') return sendJson(res, 200, { docs: store.list().filter((meta) => roleFor(meta, user.id)).map((meta) => docSummary(meta, user.id)).sort((a, b) => b.updated.localeCompare(a.updated)) })
        if (method === 'POST') {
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
      if (sub === 'connected' && method === 'GET') return sendJson(res, 200, { connected: hub.connected(id) })
      if (sub === 'links') {
        if (!linkId && method === 'GET') return sendJson(res, 200, { links: meta.links.map(publicLink) })
        if (!linkId && method === 'POST') {
          const body = /** @type {Record<string, unknown>} */ (await readJsonBody(req, 16 * 1024))
          const linkRole = /** @type {import('./store.mjs').LinkRole} */ (body.role)
          if (!isLinkRole(linkRole)) throw new AuthError(400, 'A link gives view or edit access.')
          const hours = body.expiresInHours == null ? null : Number(body.expiresInHours)
          if (hours !== null && (!Number.isFinite(hours) || hours <= 0 || hours > 24 * 366)) throw new AuthError(400, 'Expiry is 1 hour to a year.')
          const { link, token } = store.addLink(meta, { role: linkRole, expiresInHours: hours, createdBy: user.id })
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
      const body = /** @type {Record<string, unknown>} */ (await readJsonBody(req, 4 * 1024))
      const found = store.findLink(typeof body.token === 'string' ? body.token : '')
      if (!found) throw new AuthError(404, 'That share link is not valid.')
      const { meta, link } = found
      if (link.revoked) throw new AuthError(410, 'That share link was revoked.')
      if (link.expires && Date.parse(link.expires) <= Date.now()) throw new AuthError(410, 'That share link has expired.')
      if (meta.ownerId !== user.id && !meta.grants.some((grant) => grant.userId === user.id && grant.linkId === link.id)) {
        meta.grants.push({ userId: user.id, linkId: link.id, at: new Date().toISOString() })
        store.saveMeta(meta)
        hub.reauthorize(meta.id)
      }
      return sendJson(res, 200, { docId: meta.id, name: meta.name, role: roleFor(meta, user.id) })
    }
    throw new AuthError(404, 'Not found.')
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
      if (url.pathname !== SOCKET_PATH) return
      const refuse = (/** @type {number} */ status, /** @type {string} */ text) => {
        socket.write(`HTTP/1.1 ${status} ${text}\r\nConnection: close\r\nContent-Length: 0\r\n\r\n`)
        socket.destroy()
      }
      // A WebSocket handshake always carries Origin in browsers; require it so other sites cannot connect.
      if (!req.headers.origin) return refuse(403, 'Forbidden')
      const verdict = checkOrigin({ method: 'POST', host: req.headers.host, origin: req.headers.origin, secFetchSite: undefined }, { port: req.socket.localPort ?? 0, extraHosts: options.extraHosts })
      if (!verdict.ok) return refuse(403, 'Forbidden')
      const user = userOf(req)
      if (!user) return refuse(401, 'Unauthorized')
      wss.handleUpgrade(req, socket, head, (ws) => {
        const session = hub.connect({
          send: (message) => {
            if (ws.readyState === ws.OPEN) ws.send(JSON.stringify(message))
          },
          close: (code, reason) => ws.close(code, reason),
        }, user)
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
    hub,
    users,
    store,
    close() {
      clearInterval(sweep)
      for (const client of wss.clients) client.terminate()
      wss.close()
    },
  }
}

/** A link as the owner sees it: never the token or its hash. @param {import('./store.mjs').ShareLink} link */
function publicLink(link) {
  return { id: link.id, role: link.role, hint: link.hint, created: link.created, expires: link.expires, revoked: link.revoked, active: !link.revoked && (!link.expires || Date.parse(link.expires) > Date.now()) }
}

