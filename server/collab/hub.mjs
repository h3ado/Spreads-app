// @ts-check
/**
 * The collaboration protocol, independent of the transport: the WebSocket server
 * (socket.mjs) and the in-process tests both drive it through `connect()`.
 *
 * Ordering. Every change a client sends names the revision it was made on
 * (`baseRev`). The server accepts it only when that is the current head, gives it
 * the next revision, appends it to the log, acknowledges it to the sender and
 * broadcasts it to everyone else in the same order. A change made on an older
 * revision is answered `stale`: the client has, by then, already received the
 * newer changes on the same socket, transforms its change past them and sends it
 * again. So the log is one linear history and the transforms run only in the
 * clients (src/collab/ot), which keeps this server free of spreadsheet logic.
 *
 * A change is identified by (clientId, changeId); a change sent again after a
 * reconnect is acknowledged with its first revision instead of being applied twice.
 *
 * Roles: `view` connections get the document and presence but every `submit` is
 * refused here, whatever the page does.
 */
import { randomUUID } from 'node:crypto'
import { publicUser } from './auth.mjs'
import { CellShadow, HistoryJournal } from './history.mjs'
import { canEdit, roleFor } from './store.mjs'

/**
 * @typedef {import('./store.mjs').DocStore} DocStore
 * @typedef {import('./store.mjs').LogEntry} LogEntry
 * @typedef {import('./store.mjs').Mutation} Mutation
 * @typedef {import('./store.mjs').Role} Role
 * @typedef {import('./auth.mjs').StoredUser} StoredUser
 * @typedef {import('./auth.mjs').UserStore} UserStore
 * @typedef {{ send(message: unknown): void, close(code?: number, reason?: string): void }} Connection
 * @typedef {{ sheetId?: string, ranges?: Array<{ startRow: number, endRow: number, startColumn: number, endColumn: number }>, cell?: { row: number, column: number } | null }} Presence
 * @typedef {{ address?: string | null, local?: boolean, sessionHash?: string | null, passHash?: string | null }} ClientInfo
 * @typedef {{ id: string, conn: Connection, user: StoredUser, docId: string | null, role: Role | null, clientId: string, presence: Presence, lastPresence: number, joinedAt: number, address: string | null, local: boolean, sessionHash: string | null, passHash: string | null }} Client
 * @typedef {{ id: string, docId: string, docName: string, from: { id: string, name: string, color: string }, commentId: string, sheetId: string, ref: string, text: string, at: number }} Notification
 * @typedef {{
 *   id: string,
 *   snapshotRev: number,
 *   rev: number,
 *   log: LogEntry[],
 *   committed: Map<string, number>,
 *   clients: Set<Client>,
 *   compactRequestedAt: number,
 *   hashes: Map<number, Map<string, Set<string>>>,
 *   history?: { shadow: CellShadow, journal: HistoryJournal } | null,
 * }} LiveDoc
 */

export const MAX_MUTATIONS_PER_CHANGE = 20000
const COMMITTED_MEMORY = 5000
const PRESENCE_MIN_MS = 40
const COMPACT_RETRY_MS = 30_000
const MENTION_TEXT_MAX = 200

/** @param {unknown} value @returns {value is Record<string, unknown>} */
const isObject = (value) => typeof value === 'object' && value !== null && !Array.isArray(value)

/** Unit id every client gives a shared workbook, so mutations name the same unit everywhere. @param {string} docId */
export const unitIdFor = (docId) => `shared-${docId}`

/**
 * @param {unknown} muts
 * @param {string} unitId
 * @returns {string | null} why the list is not acceptable, or null
 */
export function checkMutations(muts, unitId) {
  if (!Array.isArray(muts) || muts.length === 0) return 'A change needs at least one mutation.'
  if (muts.length > MAX_MUTATIONS_PER_CHANGE) return 'Too many mutations in one change.'
  for (const mut of muts) {
    if (!isObject(mut) || typeof mut.id !== 'string' || !/^[\w.-]{1,120}$/.test(mut.id) || !isObject(mut.params)) return 'Malformed mutation.'
    if (!/\.mutation\./.test(mut.id)) return `${mut.id} is not a mutation.`
    if ('unitId' in mut.params && mut.params.unitId !== unitId) return 'Mutation for another workbook.'
  }
  return null
}

export const SCRIPTS_MUTATION = 'scripts.mutation.set-state'
export const SCRIPTS_RESOURCE = 'SHEET_SCRIPTS_PLUGIN'

/**
 * Whether a change would let the workbook's scripts use the network
 * (src/scripts/store.ts). Only a client on this machine may send that: scripts and
 * custom functions run in every replica, so one from another device would reach the
 * owner's network from the owner's browser.
 * @param {unknown} muts
 */
export function enablesScriptNetwork(muts) {
  return Array.isArray(muts) && muts.some((mut) => isObject(mut) && mut.id === SCRIPTS_MUTATION && isObject(mut.params) && isObject(mut.params.state) && mut.params.state.allowNetwork === true)
}

/** Whether a workbook snapshot has scripts with network access switched on. @param {Record<string, unknown>} workbook */
export function snapshotAllowsScriptNetwork(workbook) {
  const resources = Array.isArray(workbook.resources) ? workbook.resources : []
  return resources.some((resource) => {
    if (!isObject(resource) || resource.name !== SCRIPTS_RESOURCE || typeof resource.data !== 'string') return false
    try {
      const state = JSON.parse(resource.data)
      return isObject(state) && state.allowNetwork === true
    } catch {
      return false
    }
  })
}

/** Plain text of a comment body (Univer IDocumentBody), for notifications. @param {unknown} text */
function plainText(text) {
  const stream = isObject(text) && typeof text.dataStream === 'string' ? text.dataStream : ''
  return stream.replace(/[\r\n\u0000-\u001f]+/g, ' ').trim().slice(0, MENTION_TEXT_MAX)
}

export class CollabHub {
  /**
   * @param {{ store: DocStore, users: UserStore, compactEvery?: number, historyDays?: number, log?: (message: string) => void }} options
   */
  constructor(options) {
    this.store = options.store
    /** Cell history kept this many days (server/collab/history.mjs). */
    this.historyDays = options.historyDays
    this.users = options.users
    this.compactEvery = Math.max(2, options.compactEvery ?? 200)
    this.logMessage = options.log ?? (() => {})
    /** @type {Map<string, LiveDoc>} */
    this.docs = new Map()
    /** @type {Set<Client>} */
    this.clients = new Set()
    /** Unread mentions per user, kept until read (in memory: a restart forgets them). @type {Map<string, Notification[]>} */
    this.notifications = new Map()
    /** When each document's "updated" time was last written. @type {Map<string, number>} */
    this.touched = new Map()
  }

  /** @param {string} docId @returns {LiveDoc | null} */
  load(docId) {
    const existing = this.docs.get(docId)
    if (existing) return existing
    if (!this.store.meta(docId)) return null
    const snapshot = this.store.snapshot(docId)
    const log = this.store.log(docId).filter((entry) => entry.rev > snapshot.rev)
    /** @type {LiveDoc} */
    const doc = {
      id: docId,
      snapshotRev: snapshot.rev,
      rev: log.length ? log[log.length - 1].rev : snapshot.rev,
      log,
      committed: new Map(log.map((entry) => [`${entry.clientId}:${entry.changeId}`, entry.rev])),
      clients: new Set(),
      compactRequestedAt: 0,
      hashes: new Map(),
    }
    this.docs.set(docId, doc)
    return doc
  }

  /**
   * A new connection by a signed-in user. Returns the handlers the transport calls.
   * @param {Connection} conn
   * @param {StoredUser} user
   * @param {ClientInfo} [info] where it comes from (device address, whether it is this machine) and the sign-in session and LAN pass it used
   */
  connect(conn, user, info = {}) {
    /** @type {Client} */
    const client = { id: randomUUID(), conn, user, docId: null, role: null, clientId: '', presence: {}, lastPresence: 0, joinedAt: Date.now(), address: info.address ?? null, local: info.local !== false, sessionHash: info.sessionHash ?? null, passHash: info.passHash ?? null }
    this.clients.add(client)
    return {
      /** @param {unknown} message */
      message: (message) => {
        try {
          this.handle(client, message)
        } catch (error) {
          this.logMessage(`[collab] ${error instanceof Error ? error.message : String(error)}`)
          this.send(client, { t: 'error', message: 'The server could not handle that message.' })
        }
      },
      close: () => this.leave(client),
      client,
    }
  }

  /** @param {Client} client @param {Record<string, unknown>} message */
  send(client, message) {
    try {
      client.conn.send(message)
    } catch {
      // The transport is gone; its close handler removes the client.
    }
  }

  /** @param {Client} client @param {unknown} raw */
  handle(client, raw) {
    if (!isObject(raw) || typeof raw.t !== 'string') return this.send(client, { t: 'error', message: 'Malformed message.' })
    const message = raw
    if (message.t === 'ping') return this.send(client, { t: 'pong', at: message.at })
    if (message.t === 'hello') return this.hello(client, message)
    if (!client.docId) return this.send(client, { t: 'error', message: 'Say hello first.' })
    const doc = this.docs.get(client.docId)
    if (!doc) return this.send(client, { t: 'error', message: 'The document is gone.' })
    switch (message.t) {
      case 'submit': return this.submit(client, doc, message)
      case 'presence': return this.presence(client, doc, message)
      case 'resync': return this.send(client, { t: 'state', ...this.fullState(doc) })
      case 'snapshot': return this.compact(client, doc, message)
      case 'hash': return this.hash(client, doc, message)
      case 'notify-read': return this.markRead(client, message)
      default: return this.send(client, { t: 'error', message: `Unknown message ${message.t}.` })
    }
  }

  /** @param {Client} client @param {Record<string, unknown>} message */
  hello(client, message) {
    const docId = typeof message.docId === 'string' ? message.docId : ''
    const meta = this.store.meta(docId)
    const role = meta ? roleFor(meta, client.user.id) : null
    if (!meta || !role) {
      this.send(client, { t: 'denied', message: meta ? 'You do not have access to this workbook (the link may have been revoked or expired).' : 'This shared workbook does not exist.' })
      client.conn.close(4403, 'denied')
      return
    }
    if (client.docId) this.leave(client, false)
    const doc = /** @type {LiveDoc} */ (this.load(docId))
    client.docId = docId
    client.role = role
    client.clientId = typeof message.clientId === 'string' && /^[\w-]{6,64}$/.test(message.clientId) ? message.clientId : randomUUID()
    doc.clients.add(client)
    this.clients.add(client)
    const since = typeof message.rev === 'number' ? message.rev : -1
    const catchUp = since >= doc.snapshotRev && since <= doc.rev
    this.send(client, {
      t: 'welcome',
      docId,
      name: meta.name,
      unitId: unitIdFor(docId),
      sessionId: client.id,
      clientId: client.clientId,
      role,
      user: publicUser(client.user),
      rev: doc.rev,
      ...(catchUp ? { mode: 'catchup', ops: doc.log.filter((entry) => entry.rev > since) } : { mode: 'full', ...this.fullState(doc) }),
      peers: this.peers(doc),
      members: this.members(meta),
      notifications: (this.notifications.get(client.user.id) ?? []).filter((note) => note.docId === docId),
    })
    this.broadcastPeers(doc)
  }

  /** @param {LiveDoc} doc */
  fullState(doc) {
    const snapshot = this.store.snapshot(doc.id)
    return { snapshot: { rev: snapshot.rev, workbook: snapshot.workbook }, ops: doc.log.filter((entry) => entry.rev > snapshot.rev), rev: doc.rev }
  }

  /** @param {Client} client @param {LiveDoc} doc @param {Record<string, unknown>} message */
  submit(client, doc, message) {
    const changeId = typeof message.changeId === 'string' ? message.changeId : ''
    if (!/^[\w-]{1,64}$/.test(changeId)) return this.send(client, { t: 'error', message: 'Bad change id.' })
    // Links can expire or be revoked between messages: check the role as of now.
    const meta = this.store.meta(doc.id)
    if ((meta ? roleFor(meta, client.user.id) : null) !== client.role) {
      this.reauthorize(doc.id)
      if (!client.docId) return
    }
    if (!canEdit(client.role)) return this.send(client, { t: 'reject', changeId, reason: 'view-only', message: 'You can view this workbook but not edit it.' })
    const key = `${client.clientId}:${changeId}`
    const already = doc.committed.get(key)
    if (already !== undefined) return this.send(client, { t: 'ack', changeId, rev: already })
    const baseRev = message.baseRev
    if (typeof baseRev !== 'number' || !Number.isInteger(baseRev) || baseRev > doc.rev || baseRev < 0) {
      return this.send(client, { t: 'reject', changeId, reason: 'bad-revision', message: 'That revision does not exist.' })
    }
    if (baseRev < doc.rev) return this.send(client, { t: 'stale', changeId, head: doc.rev })
    const problem = checkMutations(message.muts, unitIdFor(doc.id))
    if (problem) return this.send(client, { t: 'reject', changeId, reason: 'invalid', message: problem })
    if (!client.local && enablesScriptNetwork(message.muts)) {
      return this.send(client, { t: 'reject', changeId, reason: 'local-only', message: 'Scripts with network access can be set up only on the computer running the app.' })
    }

    /** @type {LogEntry} */
    const entry = { rev: doc.rev + 1, clientId: client.clientId, changeId, userId: client.user.id, time: Date.now(), muts: /** @type {Mutation[]} */ (message.muts) }
    this.store.append(doc.id, entry)
    doc.rev = entry.rev
    doc.log.push(entry)
    doc.committed.set(key, entry.rev)
    if (doc.committed.size > COMMITTED_MEMORY) doc.committed.delete(doc.committed.keys().next().value ?? '')
    this.recordHistory(doc, entry)
    this.send(client, { t: 'ack', changeId, rev: entry.rev })
    for (const other of doc.clients) if (other !== client) this.send(other, { t: 'op', ...entry })
    this.notifyMentions(client, doc, entry)
    this.maybeRequestCompaction(doc, client)
    this.touch(doc.id)
  }

  /**
   * The document's cell shadow and change journal, built on first use: the shadow
   * from the snapshot plus the log; log entries the journal does not have yet
   * (documents shared before the journal existed, or a crash between the two
   * appends) are journaled on the way.
   * @param {LiveDoc} doc
   */
  history(doc) {
    if (doc.history) return doc.history
    const journal = new HistoryJournal(this.store.historyPath(doc.id), { maxAgeDays: this.historyDays })
    journal.thin()
    const snapshot = this.store.snapshot(doc.id)
    const shadow = new CellShadow(snapshot.workbook)
    const known = journal.lastRev()
    for (const entry of doc.log) {
      const records = shadow.apply(entry.muts)
      if (entry.rev > known) journal.append(records.map((record) => ({ rev: entry.rev, time: entry.time, author: entry.userId, ...record })))
    }
    doc.history = { shadow, journal }
    return doc.history
  }

  /** Journals one accepted change. History must never stop a change, so failures are only logged. @param {LiveDoc} doc @param {LogEntry} entry */
  recordHistory(doc, entry) {
    try {
      if (!doc.history) {
        // Building replays the log, which already holds this entry.
        this.history(doc)
        return
      }
      const records = doc.history.shadow.apply(entry.muts)
      doc.history.journal.append(records.map((record) => ({ rev: entry.rev, time: entry.time, author: entry.userId, ...record })))
    } catch (error) {
      doc.history = null
      this.logMessage(`[collab] ${doc.id}: cell history: ${error instanceof Error ? error.message : String(error)}`)
    }
  }

  /**
   * The workbook's cells at revision `rev`, rebuilt from the compaction snapshot and
   * the log. When `rev` was compacted away, the snapshot (the nearest revision
   * still known) is returned with `exact: false`.
   * @param {LiveDoc} doc @param {number} rev
   */
  stateAt(doc, rev) {
    const snapshot = this.store.snapshot(doc.id)
    if (rev < snapshot.rev) return { rev: snapshot.rev, exact: false, workbook: snapshot.workbook }
    const shadow = new CellShadow(snapshot.workbook)
    for (const entry of doc.log) {
      if (entry.rev > rev) break
      shadow.apply(entry.muts)
    }
    return { rev: Math.min(rev, doc.rev), exact: true, workbook: shadow.workbook() }
  }

  /** @param {string} docId */
  touch(docId) {
    const now = Date.now()
    if (now - (this.touched.get(docId) ?? 0) < 10_000) return
    this.touched.set(docId, now)
    const meta = this.store.meta(docId)
    if (!meta) return
    meta.updated = new Date().toISOString()
    this.store.saveMeta(meta)
  }

  /**
   * Asks an editing client for a snapshot once the log is long. The client answers
   * only when it holds exactly the server's state (nothing of its own pending).
   * @param {LiveDoc} doc
   * @param {Client} [prefer]
   */
  maybeRequestCompaction(doc, prefer) {
    if (doc.log.length < this.compactEvery) return
    if (Date.now() - doc.compactRequestedAt < COMPACT_RETRY_MS) return
    // Prefer an editor on this machine: a snapshot from another device is checked more strictly (compact()).
    const editors = [...doc.clients].filter((c) => canEdit(c.role)).sort((a, b) => Number(b.local) - Number(a.local))
    const target = prefer && canEdit(prefer.role) && (prefer.local || !editors[0]?.local) ? prefer : editors[0]
    if (!target) return
    doc.compactRequestedAt = Date.now()
    this.send(target, { t: 'compact', rev: doc.rev })
  }

  /** @param {Client} client @param {LiveDoc} doc @param {Record<string, unknown>} message */
  compact(client, doc, message) {
    if (!canEdit(client.role)) return this.send(client, { t: 'error', message: 'Only editors send snapshots.' })
    const rev = message.rev
    if (typeof rev !== 'number' || rev <= doc.snapshotRev || rev > doc.rev || !isObject(message.workbook)) return
    // A snapshot from another device must not switch on script network access (see enablesScriptNetwork).
    if (!client.local && snapshotAllowsScriptNetwork(message.workbook)) return
    this.store.saveSnapshot(doc.id, { rev, workbook: message.workbook })
    doc.snapshotRev = rev
    doc.log = doc.log.filter((entry) => entry.rev > rev)
    this.store.rewriteLog(doc.id, doc.log)
    doc.compactRequestedAt = 0
    this.logMessage(`[collab] ${doc.id}: compacted to revision ${rev}`)
  }

  /**
   * Replicas report a hash of their state at a revision. Two different hashes for
   * the same revision mean a transform went wrong somewhere: every client then
   * reloads the server's state (snapshot + log), which is the reference.
   * @param {Client} client @param {LiveDoc} doc @param {Record<string, unknown>} message
   */
  hash(client, doc, message) {
    const rev = message.rev
    const hash = message.hash
    if (typeof rev !== 'number' || typeof hash !== 'string' || hash.length > 128) return
    let byHash = doc.hashes.get(rev)
    if (!byHash) {
      byHash = new Map()
      doc.hashes.set(rev, byHash)
      for (const old of doc.hashes.keys()) if (old < rev - 50) doc.hashes.delete(old)
    }
    const sessions = byHash.get(hash) ?? new Set()
    sessions.add(client.id)
    byHash.set(hash, sessions)
    if (byHash.size > 1) {
      this.logMessage(`[collab] ${doc.id}: replicas differ at revision ${rev}; asking everyone to reload`)
      doc.hashes.delete(rev)
      for (const other of doc.clients) this.send(other, { t: 'diverged', rev })
    }
  }

  /** @param {Client} client @param {LiveDoc} doc @param {Record<string, unknown>} message */
  presence(client, doc, message) {
    const now = Date.now()
    if (now - client.lastPresence < PRESENCE_MIN_MS) return
    client.lastPresence = now
    const ranges = Array.isArray(message.ranges) ? message.ranges.slice(0, 20).filter(validRange) : []
    const cell = isObject(message.cell) && Number.isInteger(message.cell.row) && Number.isInteger(message.cell.column) ? { row: Number(message.cell.row), column: Number(message.cell.column) } : null
    client.presence = { sheetId: typeof message.sheetId === 'string' ? message.sheetId.slice(0, 100) : undefined, ranges, cell }
    for (const other of doc.clients) if (other !== client) this.send(other, { t: 'presence', peer: this.peer(client) })
  }

  /** @param {Client} client */
  peer(client) {
    return { sessionId: client.id, user: publicUser(client.user), role: client.role, ...client.presence }
  }

  /** @param {LiveDoc} doc */
  peers(doc) {
    return [...doc.clients].map((client) => this.peer(client))
  }

  /** Everyone who can open the document (owner and link holders), for @mentions. @param {import('./store.mjs').DocMeta} meta */
  members(meta) {
    const ids = new Set([meta.ownerId, ...meta.grants.map((grant) => grant.userId)])
    return [...ids].filter((id) => roleFor(meta, id)).map((id) => this.users.get(id)).filter((user) => user !== null).map((user) => publicUser(/** @type {StoredUser} */ (user)))
  }

  /** @param {LiveDoc} doc */
  broadcastPeers(doc) {
    const meta = this.store.meta(doc.id)
    const message = { t: 'peers', peers: this.peers(doc), members: meta ? this.members(meta) : [] }
    for (const client of doc.clients) this.send(client, message)
  }

  /**
   * Comments that @mention someone produce a notification for that person, sent at
   * once to their open connections and kept until they read it.
   * @param {Client} author @param {LiveDoc} doc @param {LogEntry} entry
   */
  notifyMentions(author, doc, entry) {
    const meta = this.store.meta(doc.id)
    if (!meta) return
    for (const mut of entry.muts) {
      if (mut.id !== 'thread-comment.mutation.add-comment' && mut.id !== 'thread-comment.mutation.update-comment') continue
      const params = mut.params
      const comment = isObject(params.comment) ? params.comment : isObject(params.payload) ? params.payload : null
      if (!comment) continue
      const mentions = Array.isArray(comment.mentions) ? comment.mentions.filter((id) => typeof id === 'string') : []
      for (const userId of new Set(mentions)) {
        if (userId === author.user.id || !roleFor(meta, userId)) continue
        /** @type {Notification} */
        const note = {
          id: randomUUID(),
          docId: doc.id,
          docName: meta.name,
          from: { id: author.user.id, name: author.user.name, color: author.user.color },
          commentId: String(comment.id ?? comment.commentId ?? ''),
          sheetId: String(params.subUnitId ?? ''),
          ref: String(comment.ref ?? ''),
          text: plainText(comment.text),
          at: entry.time,
        }
        const queue = this.notifications.get(userId) ?? []
        queue.push(note)
        this.notifications.set(userId, queue.slice(-100))
        for (const client of this.clients) if (client.user.id === userId) this.send(client, { t: 'notify', notification: note })
      }
    }
  }

  /** @param {Client} client @param {Record<string, unknown>} message */
  markRead(client, message) {
    const ids = new Set(Array.isArray(message.ids) ? message.ids.filter((id) => typeof id === 'string') : [])
    const queue = this.notifications.get(client.user.id) ?? []
    this.notifications.set(client.user.id, queue.filter((note) => !ids.has(note.id)))
  }

  /** @param {Client} client @param {boolean} [forget] */
  leave(client, forget = true) {
    if (forget) this.clients.delete(client)
    const doc = client.docId ? this.docs.get(client.docId) : null
    if (!doc) return
    doc.clients.delete(client)
    client.docId = null
    this.broadcastPeers(doc)
  }

  /**
   * Re-checks every connection to a document after its links changed: a revoked
   * or expired link closes the connections that depended on it.
   * @param {string} docId
   */
  reauthorize(docId) {
    const doc = this.docs.get(docId)
    const meta = this.store.meta(docId)
    if (!doc) return
    for (const client of [...doc.clients]) {
      const role = meta ? roleFor(meta, client.user.id) : null
      if (!role) {
        this.send(client, { t: 'revoked', message: 'Your access to this workbook was removed.' })
        doc.clients.delete(client)
        client.docId = null
        client.conn.close(4403, 'revoked')
      } else if (role !== client.role) {
        client.role = role
        this.send(client, { t: 'role', role })
      }
    }
    this.broadcastPeers(doc)
  }

  /** @param {string} docId */
  removed(docId) {
    const doc = this.docs.get(docId)
    if (!doc) return
    for (const client of doc.clients) {
      this.send(client, { t: 'revoked', message: 'The owner deleted this shared workbook.' })
      client.docId = null
      client.conn.close(4404, 'deleted')
    }
    this.docs.delete(docId)
  }

  /** Who is connected to a document, for its owner; `devices` adds each one's address (owner controls). @param {string} docId @param {{ devices?: boolean }} [options] */
  connected(docId, options = {}) {
    const doc = this.docs.get(docId)
    return doc ? [...doc.clients].map((client) => ({ sessionId: client.id, user: publicUser(client.user), role: client.role, since: new Date(client.joinedAt).toISOString(), sheetId: client.presence.sheetId ?? null, ...(options.devices ? { address: client.address, local: client.local } : {}) })) : []
  }

  /** Every live connection (owner controls), optionally only those in one document. @param {string | null} [docId] */
  sessions(docId = null) {
    return [...this.clients].filter((client) => !docId || client.docId === docId).map((client) => ({
      sessionId: client.id,
      user: publicUser(client.user),
      docId: client.docId,
      docName: client.docId ? this.store.meta(client.docId)?.name ?? null : null,
      role: client.role,
      address: client.address,
      local: client.local,
      since: new Date(client.joinedAt).toISOString(),
    }))
  }

  /**
   * Ends a connection and every other one that used the same sign-in (other tabs of
   * that browser). Returns what the caller should also end (the sign-in session and
   * the LAN pass), or null when there is no such connection.
   * @param {string} sessionId
   * @param {string} [message]
   */
  kick(sessionId, message = 'The owner ended your session.') {
    const target = [...this.clients].find((client) => client.id === sessionId)
    if (!target) return null
    const victims = [...this.clients].filter((client) => client === target || (target.sessionHash && client.sessionHash === target.sessionHash))
    for (const client of victims) {
      this.send(client, { t: 'revoked', message })
      this.leave(client)
      client.conn.close(4403, 'kicked')
    }
    return { sessionHash: target.sessionHash, passHash: target.passHash, count: victims.length }
  }

  /** Expiry is checked when it matters (connect, submit); this sweeps live connections whose link ran out. */
  sweepExpired() {
    for (const docId of this.docs.keys()) {
      const meta = this.store.meta(docId)
      const doc = this.docs.get(docId)
      if (!meta || !doc) continue
      if ([...doc.clients].some((client) => roleFor(meta, client.user.id) !== client.role)) this.reauthorize(docId)
    }
  }
}

/** @param {unknown} range */
function validRange(range) {
  return isObject(range) && ['startRow', 'endRow', 'startColumn', 'endColumn'].every((key) => Number.isInteger(range[key]) && Number(range[key]) >= 0)
}
