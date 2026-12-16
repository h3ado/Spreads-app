// @ts-check
/**
 * Room storage on disk. Everything stored is what clients sent as ciphertext, plus the
 * hashes of the room's tokens and a few counters:
 *
 *   <dataDir>/rooms/<roomId>/meta.json       { id, created, lastActive, ownerHash, writeHash, readHash, snapshotSeq }
 *   <dataDir>/rooms/<roomId>/snapshot.json   { seq, ct }            (ct: base64 AES-GCM, opaque here)
 *   <dataDir>/rooms/<roomId>/log.jsonl       one { seq, dk, ct } per line, seq > snapshotSeq
 *
 * Token hashes are SHA-256 of 256-bit random tokens (no salt or stretching is needed for
 * values with that much entropy). `dk` is an opaque per-change key the client derives
 * (HMAC under the room key) so a change re-sent after a reconnect is not stored twice.
 */
import { createHash, randomBytes, timingSafeEqual } from 'node:crypto'
import { appendFileSync, existsSync, mkdirSync, readdirSync, readFileSync, renameSync, rmSync, writeFileSync } from 'node:fs'
import { join } from 'node:path'

export const ROOM_ID = /^[0-9a-f]{32}$/
export const TOKEN = /^[A-Za-z0-9_-]{43}$/
/** Opaque per-change dedupe key, base64url. */
export const DEDUPE_KEY = /^[A-Za-z0-9_-]{8,64}$/

/** @param {string} token */
export const hashToken = (token) => createHash('sha256').update(token).digest('hex')
export const newToken = () => randomBytes(32).toString('base64url')
export const newRoomId = () => randomBytes(16).toString('hex')

/** Constant-time comparison of a token with a stored hash. @param {string} token @param {string | null | undefined} hash */
export function tokenMatches(token, hash) {
  if (!hash || typeof token !== 'string' || !TOKEN.test(token)) return false
  const a = Buffer.from(hashToken(token), 'hex')
  const b = Buffer.from(hash, 'hex')
  return a.length === b.length && timingSafeEqual(a, b)
}

/**
 * @typedef {{ id: string, created: number, lastActive: number, ownerHash: string, writeHash: string, readHash: string | null, snapshotSeq: number }} RoomMeta
 * @typedef {{ seq: number, dk: string, ct: string }} Entry
 * @typedef {{ seq: number, ct: string }} Snapshot
 */

/** @param {string} path @param {unknown} value */
function writeAtomic(path, value) {
  const tmp = `${path}.${process.pid}.${randomBytes(4).toString('hex')}.tmp`
  writeFileSync(tmp, typeof value === 'string' ? value : JSON.stringify(value), { mode: 0o600 })
  renameSync(tmp, path)
}

/** @param {string} path */
function readJson(path) {
  try {
    return JSON.parse(readFileSync(path, 'utf8'))
  } catch {
    return null
  }
}

export class RoomStore {
  /** @param {string} dataDir */
  constructor(dataDir) {
    this.root = join(dataDir, 'rooms')
    mkdirSync(this.root, { recursive: true, mode: 0o700 })
  }

  /** @param {string} id */
  dir(id) {
    if (!ROOM_ID.test(id)) throw new Error('bad room id')
    return join(this.root, id)
  }

  ids() {
    return readdirSync(this.root).filter((name) => ROOM_ID.test(name))
  }

  count() {
    return this.ids().length
  }

  /** Creates a room; returns its meta and the tokens (shown to the creator once, never stored). */
  create() {
    const id = newRoomId()
    const tokens = { owner: newToken(), write: newToken(), read: newToken() }
    /** @type {RoomMeta} */
    const meta = { id, created: Date.now(), lastActive: Date.now(), ownerHash: hashToken(tokens.owner), writeHash: hashToken(tokens.write), readHash: hashToken(tokens.read), snapshotSeq: -1 }
    mkdirSync(this.dir(id), { recursive: true, mode: 0o700 })
    this.saveMeta(meta)
    writeFileSync(join(this.dir(id), 'log.jsonl'), '', { mode: 0o600 })
    return { meta, tokens }
  }

  /** @param {string} id @returns {RoomMeta | null} */
  meta(id) {
    if (!ROOM_ID.test(id)) return null
    return readJson(join(this.dir(id), 'meta.json'))
  }

  /** @param {RoomMeta} meta */
  saveMeta(meta) {
    writeAtomic(join(this.dir(meta.id), 'meta.json'), meta)
  }

  /** @param {string} id @returns {Snapshot | null} */
  snapshot(id) {
    return readJson(join(this.dir(id), 'snapshot.json'))
  }

  /** @param {string} id @returns {Entry[]} */
  log(id) {
    const path = join(this.dir(id), 'log.jsonl')
    if (!existsSync(path)) return []
    /** @type {Entry[]} */
    const out = []
    for (const line of readFileSync(path, 'utf8').split('\n')) {
      if (!line) continue
      try {
        const entry = JSON.parse(line)
        if (Number.isInteger(entry.seq) && typeof entry.ct === 'string') out.push(entry)
      } catch {
        // A line cut short by a crash: the client re-sends that change.
      }
    }
    return out
  }

  /** @param {string} id @param {Entry} entry */
  append(id, entry) {
    appendFileSync(join(this.dir(id), 'log.jsonl'), `${JSON.stringify({ seq: entry.seq, dk: entry.dk, ct: entry.ct })}\n`, { mode: 0o600 })
  }

  /** Stores a snapshot and drops the log entries it covers. @param {string} id @param {Snapshot} snapshot @param {Entry[]} rest */
  compact(id, snapshot, rest) {
    writeAtomic(join(this.dir(id), 'snapshot.json'), { seq: snapshot.seq, ct: snapshot.ct })
    writeAtomic(join(this.dir(id), 'log.jsonl'), rest.map((entry) => `${JSON.stringify({ seq: entry.seq, dk: entry.dk, ct: entry.ct })}\n`).join(''))
  }

  /** @param {string} id */
  remove(id) {
    rmSync(this.dir(id), { recursive: true, force: true })
  }
}
