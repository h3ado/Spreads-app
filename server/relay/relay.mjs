// @ts-check
/**
 * The internet relay for live collaboration: a small standalone server that people run
 * themselves (a small VPS) so a shared workbook can be edited from anywhere. Deliberately
 * dumb: it orders, forwards and stores opaque ciphertext per room. Workbook contents,
 * names, presence and comments are end-to-end encrypted by the clients
 * (src/collab/relay/crypto.ts); the relay sees sequence numbers, sizes and timing only.
 *
 * Rooms: a random 128-bit id, an owner token (stop sharing, rotate), a write token and a
 * read-only token, each 256 random bits, stored only as SHA-256 hashes. A room is created
 * with RELAY_ADMIN_TOKEN (or by anyone with RELAY_OPEN_ROOMS=1).
 *
 * Authentication is the first message on the WebSocket, never the URL (URLs end up in
 * logs): { t: 'auth', room, token, since? } or { t: 'create', admin? }. Origin is checked
 * only when RELAY_ALLOWED_ORIGINS is set (the app connects through its own local server and
 * the desktop app sends none), so the tokens plus end-to-end encryption carry the security.
 *
 * Ordering is the collaboration server's (server/collab/hub.mjs) without its spreadsheet
 * knowledge: a change names the sequence number it was made on (`base`); it is accepted only
 * at the head, gets the next number, is acknowledged to its sender and broadcast to the
 * others; otherwise the sender hears `stale` and transforms it on its side.
 *
 *   client → relay   create, auth, submit {base, dk, ct}, resync, snapshot {seq, ct},
 *                    eph {n, ct, to?}, hash {seq, h}, rotate, delete, ping
 *   relay → client   created, welcome, ack {dk, seq}, op {seq, ct}, stale, reject, state,
 *                    snapshot-ok, eph {from, n, ct}, peers, compact, diverged, rotated,
 *                    closed, denied, error, pong
 *
 * Limits: per-address and per-room message rates, a per-address cap on failed sign-ins and
 * on new connections, message size (RELAY_MAX_MSG_BYTES), stored bytes per room
 * (RELAY_MAX_ROOM_BYTES; a writer is asked for an encrypted snapshot well before, which
 * replaces the log), number of rooms (RELAY_MAX_ROOMS), idle rooms deleted after
 * RELAY_IDLE_DAYS. Logs carry event names and shortened room ids only: never tokens or
 * payloads. GET /health answers { ok: true } and nothing else.
 */
import { randomBytes, timingSafeEqual, createHash } from 'node:crypto'
import { createServer } from 'node:http'
import { createServer as createHttpsServer } from 'node:https'
import { WebSocketServer } from 'ws'
import { DEDUPE_KEY, ROOM_ID, RoomStore, tokenMatches } from './store.mjs'

/**
 * @typedef {import('./config.mjs').RelayConfig} RelayConfig
 * @typedef {import('./store.mjs').Entry} Entry
 * @typedef {import('./store.mjs').RoomMeta} RoomMeta
 * @typedef {'owner' | 'edit' | 'view'} Role
 * @typedef {{ sid: string, ws: import('ws').WebSocket, ip: string, room: Room | null, role: Role | null, timer: ReturnType<typeof setTimeout> | null }} Conn
 * @typedef {{
 *   id: string,
 *   meta: RoomMeta,
 *   snapshot: { seq: number, ct: string } | null,
 *   log: Entry[],
 *   dedupe: Map<string, number>,
 *   clients: Set<Conn>,
 *   logBytes: number,
 *   compactAskedAt: number,
 *   hashes: Map<number, Map<string, Set<string>>>,
 *   bucket: Bucket,
 *   touchedAt: number,
 * }} Room
 */

const AUTH_TIMEOUT_MS = 10_000
const EPH_MAX_BYTES = 64 * 1024
const COMPACT_EVERY = 200
const COMPACT_RETRY_MS = 30_000
const TOUCH_EVERY_MS = 60_000
const DEDUPE_MEMORY = 5000

/** Token bucket: `rate` per second, `burst` at most. */
export class Bucket {
  /** @param {number} rate @param {number} burst @param {() => number} now */
  constructor(rate, burst, now) {
    this.rate = rate
    this.burst = burst
    this.now = now
    this.tokens = burst
    this.at = now()
  }

  take() {
    const now = this.now()
    this.tokens = Math.min(this.burst, this.tokens + ((now - this.at) / 1000) * this.rate)
    this.at = now
    if (this.tokens < 1) return false
    this.tokens -= 1
    return true
  }
}

/** Fixed-window counter per key. */
export class Window {
  /** @param {number} limit @param {number} windowMs @param {() => number} now */
  constructor(limit, windowMs, now) {
    this.limit = limit
    this.windowMs = windowMs
    this.now = now
    /** @type {Map<string, { start: number, count: number }>} */
    this.map = new Map()
  }

  /** Counts one; false when over the limit. @param {string} key */
  hit(key) {
    const now = this.now()
    let w = this.map.get(key)
    if (!w || now - w.start >= this.windowMs) {
      w = { start: now, count: 0 }
      this.map.set(key, w)
      if (this.map.size > 10_000) for (const [k, v] of this.map) if (now - v.start >= this.windowMs) this.map.delete(k)
    }
    w.count++
    return w.count <= this.limit
  }

  /** Whether the key is over the limit, without counting. @param {string} key */
  blocked(key) {
    const w = this.map.get(key)
    return !!w && this.now() - w.start < this.windowMs && w.count >= this.limit
  }
}

/** @param {unknown} value @returns {value is Record<string, unknown>} */
const isObject = (value) => typeof value === 'object' && value !== null && !Array.isArray(value)
/** A shortened room id for logs. @param {string} id */
const short = (id) => `${id.slice(0, 8)}…`
const BASE64 = /^[A-Za-z0-9+/_-]+={0,2}$/

/**
 * @param {RelayConfig} config
 * @param {{ log?: (line: string) => void, now?: () => number, sweepMs?: number, authTimeoutMs?: number, connectLimit?: number, authFailLimit?: number, createLimit?: number }} [options]
 */
export function createRelay(config, options = {}) {
  const now = options.now ?? Date.now
  const log = options.log ?? ((line) => console.log(line))
  const store = new RoomStore(config.dataDir)
  /** @type {Map<string, Room>} */
  const live = new Map()
  /** @type {Set<Conn>} */
  const conns = new Set()
  /** @type {Map<string, Bucket>} */
  const ipBuckets = new Map()
  const connectWindow = new Window(options.connectLimit ?? 60, 60_000, now)
  const authFails = new Window(options.authFailLimit ?? 10, 60_000, now)
  const creates = new Window(options.createLimit ?? 20, 60 * 60_000, now)
  let closing = false

  const handler = (/** @type {import('node:http').IncomingMessage} */ req, /** @type {import('node:http').ServerResponse} */ res) => {
    const headers = { 'content-type': 'application/json; charset=utf-8', 'cache-control': 'no-store', 'x-content-type-options': 'nosniff' }
    const path = (req.url ?? '/').split('?')[0]
    if ((req.method === 'GET' || req.method === 'HEAD') && path === '/health') {
      res.writeHead(closing ? 503 : 200, headers).end(req.method === 'HEAD' ? undefined : JSON.stringify({ ok: !closing }))
      return
    }
    res.writeHead(404, headers).end('{"error":"Not found."}')
  }
  const server = config.tls ? createHttpsServer({ cert: config.tls.cert, key: config.tls.key }, handler) : createServer(handler)
  // perMessageDeflate off: ciphertext does not compress, and compression of attacker-influenced data is a known side channel.
  const wss = new WebSocketServer({ noServer: true, maxPayload: config.maxMsgBytes, perMessageDeflate: false })

  /** The client's address for rate limits: the TCP peer, or behind a trusted proxy the last X-Forwarded-For hop. @param {import('node:http').IncomingMessage} req */
  const addressOf = (req) => {
    if (config.trustProxy) {
      const forwarded = String(req.headers['x-forwarded-for'] ?? '').split(',').map((s) => s.trim()).filter(Boolean)
      if (forwarded.length) return forwarded[forwarded.length - 1]
    }
    return (req.socket.remoteAddress ?? '').replace(/^::ffff:/, '')
  }

  server.on('upgrade', (req, socket, head) => {
    const refuse = (/** @type {number} */ status, /** @type {string} */ text) => {
      socket.write(`HTTP/1.1 ${status} ${text}\r\nConnection: close\r\nContent-Length: 0\r\n\r\n`)
      socket.destroy()
    }
    if (closing) return refuse(503, 'Service Unavailable')
    const origin = req.headers.origin
    if (origin && config.allowedOrigins.length && !config.allowedOrigins.includes(origin)) return refuse(403, 'Forbidden')
    const ip = addressOf(req)
    if (!connectWindow.hit(ip)) return refuse(429, 'Too Many Requests')
    wss.handleUpgrade(req, socket, head, (ws) => accept(ws, ip))
  })

  /** @param {import('ws').WebSocket} ws @param {string} ip */
  function accept(ws, ip) {
    /** @type {Conn} */
    const conn = { sid: randomBytes(8).toString('hex'), ws, ip, room: null, role: null, timer: null }
    conns.add(conn)
    conn.timer = setTimeout(() => close(conn, 4401, 'auth timeout'), options.authTimeoutMs ?? AUTH_TIMEOUT_MS)
    ws.on('message', (data, isBinary) => {
      if (isBinary) return close(conn, 1003, 'text only')
      /** @type {unknown} */
      let message
      try {
        message = JSON.parse(data.toString())
      } catch {
        return send(conn, { t: 'error', code: 'malformed', message: 'Malformed message.' })
      }
      try {
        handle(conn, message)
      } catch (error) {
        log(`[relay] error handling a message: ${error instanceof Error ? error.name : 'Error'}`)
        send(conn, { t: 'error', code: 'internal', message: 'The relay could not handle that message.' })
      }
    })
    ws.on('close', () => leave(conn))
    ws.on('error', () => leave(conn))
  }

  /** @param {Conn} conn @param {Record<string, unknown>} message */
  function send(conn, message) {
    if (conn.ws.readyState === conn.ws.OPEN) conn.ws.send(JSON.stringify(message))
  }

  /** @param {Conn} conn @param {number} code @param {string} reason */
  function close(conn, code, reason) {
    try {
      conn.ws.close(code, reason)
    } catch {
      conn.ws.terminate()
    }
    leave(conn)
  }

  /** @param {Conn} conn */
  function leave(conn) {
    if (conn.timer) clearTimeout(conn.timer)
    conn.timer = null
    conns.delete(conn)
    const room = conn.room
    conn.room = null
    if (!room) return
    room.clients.delete(conn)
    broadcastPeers(room)
    if (!room.clients.size) {
      persistTouch(room, true)
      live.delete(room.id)
    }
  }

  /** @param {string} id @returns {Room | null} */
  function load(id) {
    const existing = live.get(id)
    if (existing) return existing
    const meta = store.meta(id)
    if (!meta) return null
    const snapshot = store.snapshot(id)
    const log = store.log(id).filter((entry) => entry.seq > meta.snapshotSeq)
    /** @type {Room} */
    const room = {
      id,
      meta,
      snapshot,
      log,
      dedupe: new Map(log.filter((e) => e.dk).map((e) => [e.dk, e.seq])),
      clients: new Set(),
      logBytes: log.reduce((sum, e) => sum + e.ct.length, 0),
      compactAskedAt: 0,
      hashes: new Map(),
      bucket: new Bucket(config.roomMsgsPerSec, config.roomMsgsPerSec * 4, now),
      touchedAt: meta.lastActive,
    }
    live.set(id, room)
    return room
  }

  /** @param {Room} room */
  const headOf = (room) => (room.log.length ? room.log[room.log.length - 1].seq : room.meta.snapshotSeq)
  /** @param {Room} room */
  const bytesOf = (room) => (room.snapshot?.ct.length ?? 0) + room.logBytes

  /** @param {Room} room @param {boolean} [force] */
  function persistTouch(room, force = false) {
    room.meta.lastActive = now()
    if (!force && now() - room.touchedAt < TOUCH_EVERY_MS) return
    room.touchedAt = now()
    if (store.meta(room.id)) store.saveMeta(room.meta)
  }

  /** @param {Room} room */
  function broadcastPeers(room) {
    const peers = [...room.clients].map((c) => ({ sid: c.sid, role: c.role }))
    for (const c of room.clients) send(c, { t: 'peers', peers })
  }

  /** @param {string} ip */
  function ipBucket(ip) {
    let bucket = ipBuckets.get(ip)
    if (!bucket) {
      bucket = new Bucket(config.ipMsgsPerSec, config.ipMsgsPerSec * 4, now)
      ipBuckets.set(ip, bucket)
      if (ipBuckets.size > 10_000) ipBuckets.delete(ipBuckets.keys().next().value ?? '')
    }
    return bucket
  }

  /** @param {Conn} conn @param {unknown} raw */
  function handle(conn, raw) {
    if (!isObject(raw) || typeof raw.t !== 'string') return send(conn, { t: 'error', code: 'malformed', message: 'Malformed message.' })
    const message = raw
    const ephemeral = message.t === 'eph' || message.t === 'ping' || message.t === 'hash'
    if (!ipBucket(conn.ip).take() || (conn.room && !conn.room.bucket.take())) {
      // Presence and pings are dropped quietly; anything else closes the connection (the client reconnects with backoff).
      if (ephemeral) return
      log(`[relay] rate limit: connection closed`)
      return close(conn, 4429, 'rate limited')
    }
    if (message.t === 'ping') return send(conn, { t: 'pong', at: typeof message.at === 'number' ? message.at : 0 })
    if (!conn.room) {
      if (message.t === 'create') return create(conn, message)
      if (message.t === 'auth') return auth(conn, message)
      return send(conn, { t: 'error', code: 'auth-first', message: 'Authenticate first.' })
    }
    const room = conn.room
    switch (message.t) {
      case 'submit': return submit(conn, room, message)
      case 'resync': return send(conn, { t: 'state', ...state(room) })
      case 'snapshot': return snapshot(conn, room, message)
      case 'eph': return eph(conn, room, message)
      case 'hash': return hash(conn, room, message)
      case 'rotate': return rotate(conn, room)
      case 'delete': return remove(conn, room)
      default: return send(conn, { t: 'error', code: 'unknown', message: 'Unknown message.' })
    }
  }

  /** @param {string} given */
  function adminOk(given) {
    if (!config.adminToken || typeof given !== 'string') return false
    const a = createHash('sha256').update(given).digest()
    const b = createHash('sha256').update(config.adminToken).digest()
    return timingSafeEqual(a, b)
  }

  /** @param {Conn} conn */
  function newRoom(conn) {
    if (store.count() >= config.maxRooms) return null
    if (!creates.hit(conn.ip)) return null
    return store.create()
  }

  /** @param {Conn} conn @param {Record<string, unknown>} message */
  function create(conn, message) {
    if (authFails.blocked(conn.ip)) return close(conn, 4429, 'too many attempts')
    if (!config.openRooms && !adminOk(/** @type {string} */ (message.admin))) {
      authFails.hit(conn.ip)
      send(conn, { t: 'denied', code: 'admin', message: config.adminToken ? 'This relay needs its room-creation token to create a room.' : 'This relay does not allow new rooms.' })
      log('[relay] room creation refused')
      return close(conn, 4403, 'denied')
    }
    const made = newRoom(conn)
    if (!made) {
      send(conn, { t: 'denied', code: 'rooms', message: 'The relay has no room for another shared workbook right now.' })
      log('[relay] room creation refused: room limit')
      return close(conn, 4403, 'denied')
    }
    const room = /** @type {Room} */ (load(made.meta.id))
    join(conn, room, 'owner')
    log(`[relay] room ${short(room.id)} created`)
    send(conn, { t: 'created', room: room.id, sid: conn.sid, tokens: made.tokens })
  }

  /** @param {Conn} conn @param {Room} room @param {Role} role */
  function join(conn, room, role) {
    if (conn.timer) clearTimeout(conn.timer)
    conn.timer = null
    conn.room = room
    conn.role = role
    room.clients.add(conn)
    persistTouch(room)
  }

  /** @param {Conn} conn @param {Record<string, unknown>} message */
  function auth(conn, message) {
    if (authFails.blocked(conn.ip)) return close(conn, 4429, 'too many attempts')
    const id = typeof message.room === 'string' && ROOM_ID.test(message.room) ? message.room : ''
    const token = typeof message.token === 'string' ? message.token : ''
    const meta = id ? store.meta(id) : null
    /** @type {Role | null} */
    let role = null
    if (meta) {
      if (tokenMatches(token, meta.ownerHash)) role = 'owner'
      else if (tokenMatches(token, meta.writeHash)) role = 'edit'
      else if (tokenMatches(token, meta.readHash)) role = 'view'
    }
    if (!meta || !role || (meta.snapshotSeq < 0 && role !== 'owner')) {
      authFails.hit(conn.ip)
      // The same answer whether the room is missing or the token wrong: nothing to learn by probing.
      send(conn, { t: 'denied', code: 'auth', message: 'This link no longer works: the room was closed, rotated or never existed, or the token is wrong.' })
      log('[relay] sign-in refused')
      return close(conn, 4403, 'denied')
    }
    const room = /** @type {Room} */ (load(id))
    join(conn, room, role)
    const head = headOf(room)
    const since = message.since
    const catchUp = typeof since === 'number' && Number.isInteger(since) && since >= room.meta.snapshotSeq && since <= head && room.meta.snapshotSeq >= 0
    send(conn, {
      t: 'welcome',
      sid: conn.sid,
      role,
      head,
      ...(catchUp ? { mode: 'catchup', entries: room.log.filter((e) => e.seq > /** @type {number} */ (since)).map(({ seq, ct }) => ({ seq, ct })) } : { mode: 'full', ...state(room) }),
      peers: [...room.clients].map((c) => ({ sid: c.sid, role: c.role })),
    })
    broadcastPeers(room)
  }

  /** @param {Room} room */
  function state(room) {
    return { head: headOf(room), snapshot: room.snapshot ? { seq: room.snapshot.seq, ct: room.snapshot.ct } : null, entries: room.log.map(({ seq, ct }) => ({ seq, ct })) }
  }

  /** @param {Conn} conn */
  const canWrite = (conn) => conn.role === 'owner' || conn.role === 'edit'

  /** @param {Conn} conn @param {Room} room @param {Record<string, unknown>} message */
  function submit(conn, room, message) {
    const dk = typeof message.dk === 'string' && DEDUPE_KEY.test(message.dk) ? message.dk : ''
    if (!dk) return send(conn, { t: 'error', code: 'malformed', message: 'Bad change key.' })
    if (!canWrite(conn)) return send(conn, { t: 'reject', dk, reason: 'view-only', message: 'This link can view the workbook but not edit it.' })
    const already = room.dedupe.get(dk)
    if (already !== undefined) return send(conn, { t: 'ack', dk, seq: already })
    const ct = message.ct
    if (typeof ct !== 'string' || !ct || !BASE64.test(ct)) return send(conn, { t: 'reject', dk, reason: 'invalid', message: 'Malformed ciphertext.' })
    const head = headOf(room)
    const base = message.base
    if (typeof base !== 'number' || !Number.isInteger(base) || base > head || base < 0) return send(conn, { t: 'reject', dk, reason: 'bad-revision', message: 'That revision does not exist.' })
    if (base < head) return send(conn, { t: 'stale', dk, head })
    if (bytesOf(room) + ct.length > config.maxRoomBytes) {
      requestCompaction(room, conn, true)
      log(`[relay] room ${short(room.id)} full`)
      return send(conn, { t: 'reject', dk, reason: 'room-full', message: 'The relay\'s storage for this workbook is full until it is compacted.' })
    }
    /** @type {Entry} */
    const entry = { seq: head + 1, dk, ct }
    store.append(room.id, entry)
    room.log.push(entry)
    room.logBytes += ct.length
    room.dedupe.set(dk, entry.seq)
    if (room.dedupe.size > DEDUPE_MEMORY) room.dedupe.delete(room.dedupe.keys().next().value ?? '')
    persistTouch(room)
    send(conn, { t: 'ack', dk, seq: entry.seq })
    for (const other of room.clients) if (other !== conn) send(other, { t: 'op', seq: entry.seq, ct })
    requestCompaction(room, conn)
  }

  /** Asks a writer for an encrypted snapshot once the log is long. @param {Room} room @param {Conn} [prefer] @param {boolean} [urgent] */
  function requestCompaction(room, prefer, urgent = false) {
    if (!urgent && room.log.length < COMPACT_EVERY && room.logBytes < config.maxRoomBytes / 2) return
    if (now() - room.compactAskedAt < COMPACT_RETRY_MS) return
    const writers = [...room.clients].filter(canWrite)
    const target = prefer && canWrite(prefer) ? prefer : writers[0]
    if (!target) return
    room.compactAskedAt = now()
    send(target, { t: 'compact', head: headOf(room) })
  }

  /** @param {Conn} conn @param {Room} room @param {Record<string, unknown>} message */
  function snapshot(conn, room, message) {
    if (!canWrite(conn)) return send(conn, { t: 'error', code: 'view-only', message: 'Only editors send snapshots.' })
    const seq = message.seq
    const ct = message.ct
    if (typeof seq !== 'number' || !Number.isInteger(seq) || typeof ct !== 'string' || !ct || !BASE64.test(ct)) return send(conn, { t: 'error', code: 'malformed', message: 'Malformed snapshot.' })
    const initial = room.meta.snapshotSeq < 0
    if (initial ? !(seq === 0 && conn.role === 'owner') : !(seq > room.meta.snapshotSeq && seq <= headOf(room))) return send(conn, { t: 'error', code: 'snapshot-seq', message: 'That snapshot does not match the log.' })
    if (ct.length > config.maxRoomBytes) return send(conn, { t: 'error', code: 'too-large', message: 'The workbook is larger than this relay keeps per room.' })
    const rest = room.log.filter((entry) => entry.seq > seq)
    store.compact(room.id, { seq, ct }, rest)
    room.snapshot = { seq, ct }
    room.log = rest
    room.logBytes = rest.reduce((sum, e) => sum + e.ct.length, 0)
    room.meta.snapshotSeq = seq
    room.compactAskedAt = 0
    store.saveMeta(room.meta)
    log(`[relay] room ${short(room.id)} ${initial ? 'opened' : 'compacted'}`)
    send(conn, { t: 'snapshot-ok', seq })
  }

  /** @param {Conn} conn @param {Room} room @param {Record<string, unknown>} message */
  function eph(conn, room, message) {
    const ct = message.ct
    const n = message.n
    if (typeof ct !== 'string' || ct.length > EPH_MAX_BYTES || !BASE64.test(ct) || typeof n !== 'number' || !Number.isInteger(n) || n < 0) return
    const out = { t: 'eph', from: conn.sid, n, ct }
    if (typeof message.to === 'string') {
      for (const other of room.clients) if (other.sid === message.to && other !== conn) send(other, out)
      return
    }
    for (const other of room.clients) if (other !== conn) send(other, out)
  }

  /** Replicas report a keyed hash of their content per sequence number; two different ones mean a client diverged. @param {Conn} conn @param {Room} room @param {Record<string, unknown>} message */
  function hash(conn, room, message) {
    const seq = message.seq
    const h = message.h
    if (typeof seq !== 'number' || typeof h !== 'string' || h.length > 128) return
    let byHash = room.hashes.get(seq)
    if (!byHash) {
      byHash = new Map()
      room.hashes.set(seq, byHash)
      for (const old of room.hashes.keys()) if (old < seq - 50) room.hashes.delete(old)
    }
    const sids = byHash.get(h) ?? new Set()
    sids.add(conn.sid)
    byHash.set(h, sids)
    if (byHash.size > 1) {
      room.hashes.delete(seq)
      log(`[relay] room ${short(room.id)}: replicas differ`)
      for (const other of room.clients) send(other, { t: 'diverged', seq })
    }
  }

  /** The owner asks for a fresh room (new id, new tokens) to move the workbook to. @param {Conn} conn @param {Room} room */
  function rotate(conn, room) {
    if (conn.role !== 'owner') return send(conn, { t: 'error', code: 'owner-only', message: 'Only the owner rotates the link.' })
    const made = newRoom(conn)
    if (!made) return send(conn, { t: 'error', code: 'rooms', message: 'The relay has no room for another shared workbook right now.' })
    log(`[relay] room ${short(room.id)} rotated to ${short(made.meta.id)}`)
    send(conn, { t: 'rotated', room: made.meta.id, tokens: made.tokens })
  }

  /** Stop sharing: the owner deletes the room; everyone is disconnected and its files removed. @param {Conn} conn @param {Room} room */
  function remove(conn, room) {
    if (conn.role !== 'owner') return send(conn, { t: 'error', code: 'owner-only', message: 'Only the owner stops sharing.' })
    deleteRoom(room, 'The owner stopped sharing this workbook.')
    log(`[relay] room ${short(room.id)} deleted by its owner`)
  }

  /** @param {Room} room @param {string} reason */
  function deleteRoom(room, reason) {
    for (const client of [...room.clients]) {
      send(client, { t: 'closed', message: reason })
      client.room = null
      close(client, 4404, 'room closed')
    }
    room.clients.clear()
    live.delete(room.id)
    store.remove(room.id)
  }

  /** Deletes rooms nobody used for RELAY_IDLE_DAYS (and rooms never opened with a snapshot). */
  function sweep() {
    const cutoff = now() - config.idleMs
    let removed = 0
    for (const id of store.ids()) {
      const room = live.get(id)
      if (room?.clients.size) continue
      const meta = store.meta(id)
      if (meta && meta.lastActive >= cutoff) continue
      if (room) live.delete(id)
      store.remove(id)
      removed++
    }
    if (removed) log(`[relay] ${removed} idle room${removed === 1 ? '' : 's'} deleted`)
    return removed
  }
  const sweeper = setInterval(sweep, options.sweepMs ?? 60 * 60_000)
  sweeper.unref?.()

  return {
    server,
    store,
    sweep,
    /** Live rooms (tests). */
    live,
    /** @returns {Promise<import('node:net').AddressInfo>} */
    listen() {
      return new Promise((resolvePromise, reject) => {
        server.once('error', reject)
        server.listen(config.port, config.host, () => {
          server.off('error', reject)
          resolvePromise(/** @type {import('node:net').AddressInfo} */ (server.address()))
        })
      })
    },
    /** Graceful shutdown: refuse new connections, tell clients the relay is going away, close. */
    close() {
      closing = true
      clearInterval(sweeper)
      for (const conn of [...conns]) {
        if (conn.room) persistTouch(conn.room, true)
        try {
          conn.ws.close(1001, 'relay shutting down')
        } catch {
          conn.ws.terminate()
        }
      }
      return new Promise((resolvePromise) => {
        const done = () => resolvePromise(undefined)
        const timer = setTimeout(() => {
          for (const conn of conns) conn.ws.terminate()
          server.closeAllConnections?.()
        }, 2000)
        timer.unref?.()
        wss.close()
        server.close(() => {
          clearTimeout(timer)
          done()
        })
        server.closeIdleConnections?.()
      })
    },
  }
}
