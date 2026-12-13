// @ts-check
/**
 * Shared workbooks on disk.
 *
 *   <data dir>/docs/<id>/meta.json      name, owner, share links, link grants
 *   <data dir>/docs/<id>/snapshot.json  { rev, workbook }  (the app's .sheet workbook JSON at `rev`)
 *   <data dir>/docs/<id>/log.jsonl      one committed change per line, revisions after the snapshot
 *   <data dir>/docs/<id>/history.jsonl  cell-level change journal, kept across compactions (history.mjs)
 *
 * The document at revision R is the snapshot plus every log entry up to R, applied
 * in order. The server never applies mutations itself (that needs the spreadsheet
 * engine); compaction takes a snapshot that an editing client uploads when it is
 * exactly at a revision with nothing pending (see hub.mjs), then drops the log
 * entries it covers.
 */
import { appendFileSync, existsSync, mkdirSync, readdirSync, readFileSync, renameSync, rmSync, writeFileSync } from 'node:fs'
import { join } from 'node:path'
import { randomToken, readJson, sha256, writeJsonAtomic } from './auth.mjs'

/**
 * @typedef {'view' | 'edit'} LinkRole
 * @typedef {'owner' | 'edit' | 'view'} Role
 * @typedef {{ id: string, tokenHash: string, hint: string, role: LinkRole, created: string, expires: string | null, revoked: boolean, createdBy: string, guests?: boolean }} ShareLink
 * @typedef {{ userId: string, linkId: string, at: string }} Grant
 * @typedef {{ id: string, name: string, ownerId: string, created: string, updated: string, links: ShareLink[], grants: Grant[] }} DocMeta
 * @typedef {{ id: string, params: Record<string, unknown> }} Mutation
 * @typedef {{ rev: number, clientId: string, changeId: string, userId: string, time: number, muts: Mutation[] }} LogEntry
 * @typedef {{ rev: number, workbook: Record<string, unknown> }} Snapshot
 */

const DOC_ID = /^[A-Za-z0-9_-]{16,64}$/

/** @param {unknown} id @returns {id is string} */
export const isDocId = (id) => typeof id === 'string' && DOC_ID.test(id)

/** @param {LinkRole} role */
export const isLinkRole = (role) => role === 'view' || role === 'edit'

export class DocStore {
  /** @param {string} dataDir */
  constructor(dataDir) {
    // Created with the first shared document, not before.
    this.root = join(dataDir, 'docs')
  }

  /** @param {string} id */
  dir(id) {
    if (!isDocId(id)) throw new Error('Bad document id.')
    return join(this.root, id)
  }

  /** @returns {DocMeta[]} */
  list() {
    if (!existsSync(this.root)) return []
    return readdirSync(this.root).filter(isDocId).map((id) => this.meta(id)).filter((meta) => meta !== null)
  }

  /** @param {string} id @returns {DocMeta | null} */
  meta(id) {
    if (!isDocId(id)) return null
    const meta = readJson(join(this.dir(id), 'meta.json'), null)
    return meta && typeof meta === 'object' ? /** @type {DocMeta} */ (meta) : null
  }

  /** @param {DocMeta} meta */
  saveMeta(meta) {
    writeJsonAtomic(join(this.dir(meta.id), 'meta.json'), meta)
  }

  /**
   * @param {{ name: string, ownerId: string, workbook: Record<string, unknown> }} input
   * @returns {DocMeta}
   */
  create(input) {
    const id = randomToken(16)
    const now = new Date().toISOString()
    /** @type {DocMeta} */
    const meta = { id, name: input.name, ownerId: input.ownerId, created: now, updated: now, links: [], grants: [] }
    mkdirSync(this.dir(id), { recursive: true })
    this.saveSnapshot(id, { rev: 0, workbook: input.workbook })
    this.saveMeta(meta)
    return meta
  }

  /** @param {string} id */
  remove(id) {
    rmSync(this.dir(id), { recursive: true, force: true })
  }

  /** @param {string} id @returns {Snapshot} */
  snapshot(id) {
    const snapshot = readJson(join(this.dir(id), 'snapshot.json'), null)
    if (!snapshot || typeof snapshot !== 'object') throw new Error('The document has no snapshot.')
    return /** @type {Snapshot} */ (snapshot)
  }

  /** @param {string} id @param {Snapshot} snapshot */
  saveSnapshot(id, snapshot) {
    writeJsonAtomic(join(this.dir(id), 'snapshot.json'), snapshot)
  }

  /** Log entries after the snapshot, in revision order. Lines that do not parse (a torn last write) are dropped. @param {string} id @returns {LogEntry[]} */
  log(id) {
    const path = join(this.dir(id), 'log.jsonl')
    if (!existsSync(path)) return []
    /** @type {LogEntry[]} */
    const entries = []
    for (const line of readFileSync(path, 'utf8').split('\n')) {
      if (!line) continue
      try {
        const entry = JSON.parse(line)
        if (typeof entry?.rev === 'number' && Array.isArray(entry.muts)) entries.push(entry)
      } catch {
        // A partial line from a crash mid-write: everything after it is lost with it.
        break
      }
    }
    return entries
  }

  /** @param {string} id @param {LogEntry} entry */
  append(id, entry) {
    appendFileSync(join(this.dir(id), 'log.jsonl'), `${JSON.stringify(entry)}\n`)
  }

  /** The cell-history journal (server/collab/history.mjs). @param {string} id */
  historyPath(id) {
    return join(this.dir(id), 'history.jsonl')
  }

  /** Replaces the log with `entries` (after compaction). @param {string} id @param {LogEntry[]} entries */
  rewriteLog(id, entries) {
    const path = join(this.dir(id), 'log.jsonl')
    writeTextAtomic(path, entries.map((entry) => `${JSON.stringify(entry)}\n`).join(''))
  }

  /**
   * Adds a share link. Only the SHA-256 of the token is stored: the token itself
   * is returned once, to the owner who made it.
   * @param {DocMeta} meta
   * @param {{ role: LinkRole, expiresInHours?: number | null, createdBy: string, guests?: boolean }} input
   */
  addLink(meta, input) {
    const token = randomToken(16)
    /** @type {ShareLink} */
    const link = {
      id: randomToken(8),
      tokenHash: sha256(token),
      hint: token.slice(0, 4),
      role: input.role,
      created: new Date().toISOString(),
      expires: input.expiresInHours ? new Date(Date.now() + input.expiresInHours * 3600_000).toISOString() : null,
      revoked: false,
      createdBy: input.createdBy,
      // Whether someone arriving from another device (LAN mode) may join as a new guest or account through it.
      guests: input.guests !== false,
    }
    meta.links.push(link)
    this.saveMeta(meta)
    return { link, token }
  }

  /** The document and link a share token opens, or null. @param {string} token */
  findLink(token) {
    if (typeof token !== 'string' || !/^[A-Za-z0-9_-]{16,64}$/.test(token)) return null
    const hash = sha256(token)
    for (const meta of this.list()) {
      const link = meta.links.find((candidate) => candidate.tokenHash === hash)
      if (link) return { meta, link }
    }
    return null
  }
}

/** @param {ShareLink} link @param {number} [now] */
export function linkActive(link, now = Date.now()) {
  return !link.revoked && (!link.expires || Date.parse(link.expires) > now)
}

/**
 * What a user may do with a document: the owner manages it; anyone else needs a
 * grant through a share link that is still active. The best active grant wins.
 * @param {DocMeta} meta
 * @param {string} userId
 * @returns {Role | null}
 */
export function roleFor(meta, userId) {
  if (meta.ownerId === userId) return 'owner'
  let role = /** @type {Role | null} */ (null)
  for (const grant of meta.grants) {
    if (grant.userId !== userId) continue
    const link = meta.links.find((candidate) => candidate.id === grant.linkId)
    if (!link || !linkActive(link)) continue
    if (link.role === 'edit') return 'edit'
    role = 'view'
  }
  return role
}

/** @param {Role | null} role */
export const canEdit = (role) => role === 'owner' || role === 'edit'

/** @param {string} path @param {string} text */
function writeTextAtomic(path, text) {
  const tmp = `${path}.${process.pid}.tmp`
  writeFileSync(tmp, text)
  renameSync(tmp, path)
}
