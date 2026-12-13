// @ts-check
/**
 * Local accounts and sessions for live collaboration.
 *
 * Accounts live in `<data dir>/users.json`: a name, a colour, and either a salted
 * scrypt password hash or the `guest` flag (a guest has a name only). Passwords
 * are never stored or logged; session tokens are random 256-bit values kept only
 * in an HttpOnly cookie on the browser side and as a SHA-256 hash on this side
 * (`sessions.json`), so a copy of the data directory cannot be used to sign in.
 */
import { createHash, randomBytes, randomUUID, scrypt, timingSafeEqual } from 'node:crypto'
import { existsSync, mkdirSync, readFileSync, renameSync, writeFileSync } from 'node:fs'
import { dirname, join } from 'node:path'

export const SESSION_COOKIE = 'sa_collab'
export const SESSION_DAYS = 30
const SCRYPT = { N: 16384, r: 8, p: 1, keylen: 64 }
const NAME_MAX = 40
const PASSWORD_MIN = 8
const PASSWORD_MAX = 200

/** Colours handed out to new users in turn (readable on white and on the dark theme). */
export const USER_COLOURS = ['#e8590c', '#1c7ed6', '#2f9e44', '#ae3ec9', '#f08c00', '#0c8599', '#e03131', '#5f3dc4', '#66a80f', '#c2255c']

/**
 * @typedef {{ id: string, name: string, color: string, guest: boolean, password?: string, created: string }} StoredUser
 * @typedef {{ id: string, name: string, color: string, guest: boolean }} PublicUser
 * @typedef {{ hash: string, userId: string, created: number, expires: number }} StoredSession
 */

/** Writes JSON through a temporary file and a rename, so a crash never leaves half a file. @param {string} path @param {unknown} value */
export function writeJsonAtomic(path, value) {
  mkdirSync(dirname(path), { recursive: true })
  const tmp = `${path}.${process.pid}.${randomBytes(4).toString('hex')}.tmp`
  writeFileSync(tmp, JSON.stringify(value))
  renameSync(tmp, path)
}

/** @template T @param {string} path @param {T} fallback @returns {T} */
export function readJson(path, fallback) {
  if (!existsSync(path)) return fallback
  try {
    return JSON.parse(readFileSync(path, 'utf8'))
  } catch {
    return fallback
  }
}

/** @param {string} value */
export const sha256 = (value) => createHash('sha256').update(value).digest('base64url')

/** A random token of `bytes` bytes, URL-safe. 16 bytes = 128 bits (share links); 32 for sessions. @param {number} bytes */
export const randomToken = (bytes) => randomBytes(bytes).toString('base64url')

/**
 * Salted scrypt hash in the form `scrypt$N$r$p$salt$hash`.
 * @param {string} password
 * @returns {Promise<string>}
 */
export function hashPassword(password) {
  const salt = randomBytes(16)
  return new Promise((resolve, reject) => {
    scrypt(password, salt, SCRYPT.keylen, { N: SCRYPT.N, r: SCRYPT.r, p: SCRYPT.p }, (error, key) => {
      if (error) reject(error)
      else resolve(`scrypt$${SCRYPT.N}$${SCRYPT.r}$${SCRYPT.p}$${salt.toString('base64url')}$${key.toString('base64url')}`)
    })
  })
}

/**
 * Checks a password against a stored hash in constant time.
 * @param {string} password
 * @param {string} stored
 * @returns {Promise<boolean>}
 */
export function verifyPassword(password, stored) {
  const parts = stored.split('$')
  if (parts.length !== 6 || parts[0] !== 'scrypt') return Promise.resolve(false)
  const [N, r, p] = parts.slice(1, 4).map(Number)
  const salt = Buffer.from(parts[4], 'base64url')
  const expected = Buffer.from(parts[5], 'base64url')
  return new Promise((resolve) => {
    scrypt(password, salt, expected.length, { N, r, p, maxmem: 256 * N * r + 1024 * 1024 }, (error, key) => {
      resolve(!error && key.length === expected.length && timingSafeEqual(key, expected))
    })
  })
}

/**
 * The Set-Cookie header for a session. HttpOnly (scripts cannot read it),
 * SameSite=Strict (other sites cannot send it), scoped to the collaboration API.
 * `secure` adds the Secure flag; it is for HTTPS hosting, which is not built yet.
 * @param {string} token
 * @param {{ secure?: boolean, maxAgeSeconds?: number }} [options]
 */
export function sessionCookie(token, options = {}) {
  const maxAge = options.maxAgeSeconds ?? SESSION_DAYS * 24 * 3600
  return `${SESSION_COOKIE}=${token}; Path=/api/collab; HttpOnly; SameSite=Strict; Max-Age=${maxAge}${options.secure ? '; Secure' : ''}`
}

/** @param {{ secure?: boolean }} [options] */
export function clearedSessionCookie(options = {}) {
  return sessionCookie('', { ...options, maxAgeSeconds: 0 })
}

/** The session token from a Cookie header, or null. @param {string | undefined} header */
export function readSessionCookie(header) {
  if (!header) return null
  for (const part of header.split(';')) {
    const [name, ...rest] = part.trim().split('=')
    if (name === SESSION_COOKIE) {
      const value = rest.join('=')
      return /^[A-Za-z0-9_-]{20,200}$/.test(value) ? value : null
    }
  }
  return null
}

/** @param {unknown} name @returns {string | null} trimmed name, or null when it is not acceptable */
export function cleanName(name) {
  if (typeof name !== 'string') return null
  // eslint-disable-next-line no-control-regex
  const trimmed = name.replace(/[\u0000-\u001f\u007f]/g, '').trim().replace(/\s+/g, ' ')
  if (!trimmed || trimmed.length > NAME_MAX) return null
  return trimmed
}

/** @param {unknown} color */
const cleanColor = (color) => (typeof color === 'string' && /^#[0-9a-fA-F]{6}$/.test(color) ? color.toLowerCase() : null)

/** @param {StoredUser} user @returns {PublicUser} */
export const publicUser = (user) => ({ id: user.id, name: user.name, color: user.color, guest: user.guest })

export class AuthError extends Error {
  /** @param {number} status @param {string} message */
  constructor(status, message) {
    super(message)
    this.status = status
  }
}

/** Users and sessions, persisted in the collaboration data directory. */
export class UserStore {
  /** @param {string} dataDir */
  constructor(dataDir) {
    this.usersPath = join(dataDir, 'users.json')
    this.sessionsPath = join(dataDir, 'sessions.json')
    /** @type {{ users: StoredUser[] }} */
    this.data = readJson(this.usersPath, { users: [] })
    if (!Array.isArray(this.data.users)) this.data = { users: [] }
    /** @type {StoredSession[]} */
    const sessions = readJson(this.sessionsPath, { sessions: [] }).sessions
    const now = Date.now()
    /** @type {Map<string, StoredSession>} */
    this.sessions = new Map((Array.isArray(sessions) ? sessions : []).filter((s) => s && s.expires > now).map((s) => [s.hash, s]))
  }

  saveUsers() {
    writeJsonAtomic(this.usersPath, this.data)
  }

  saveSessions() {
    writeJsonAtomic(this.sessionsPath, { sessions: [...this.sessions.values()] })
  }

  /** @param {string} id */
  get(id) {
    return this.data.users.find((user) => user.id === id) ?? null
  }

  /** @param {string} name */
  findAccount(name) {
    const key = name.toLowerCase()
    return this.data.users.find((user) => !user.guest && user.name.toLowerCase() === key) ?? null
  }

  nextColour() {
    return USER_COLOURS[this.data.users.length % USER_COLOURS.length]
  }

  /**
   * @param {{ name?: unknown, password?: unknown, color?: unknown }} input
   * @returns {Promise<StoredUser>}
   */
  async register(input) {
    const name = cleanName(input.name)
    if (!name) throw new AuthError(400, `Choose a name of 1 to ${NAME_MAX} characters.`)
    if (typeof input.password !== 'string' || input.password.length < PASSWORD_MIN || input.password.length > PASSWORD_MAX) {
      throw new AuthError(400, `The password needs at least ${PASSWORD_MIN} characters.`)
    }
    if (this.findAccount(name)) throw new AuthError(409, 'That name is taken. Sign in, or choose another name.')
    /** @type {StoredUser} */
    const user = { id: randomUUID(), name, color: cleanColor(input.color) ?? this.nextColour(), guest: false, password: await hashPassword(input.password), created: new Date().toISOString() }
    this.data.users.push(user)
    this.saveUsers()
    return user
  }

  /**
   * @param {{ name?: unknown, password?: unknown }} input
   * @returns {Promise<StoredUser>}
   */
  async login(input) {
    const name = cleanName(input.name)
    const user = name ? this.findAccount(name) : null
    const password = typeof input.password === 'string' ? input.password : ''
    // Hash anyway when the user does not exist, so the answer takes as long either way.
    const ok = await verifyPassword(password, user?.password ?? 'scrypt$16384$8$1$AAAAAAAAAAAAAAAAAAAAAA$' + 'A'.repeat(86))
    if (!user || !ok) throw new AuthError(401, 'Name or password not recognised.')
    return user
  }

  /** @param {{ name?: unknown, color?: unknown }} input @returns {StoredUser} */
  guest(input) {
    const name = cleanName(input.name)
    if (!name) throw new AuthError(400, `Choose a name of 1 to ${NAME_MAX} characters.`)
    /** @type {StoredUser} */
    const user = { id: `guest-${randomUUID()}`, name, color: cleanColor(input.color) ?? this.nextColour(), guest: true, created: new Date().toISOString() }
    this.data.users.push(user)
    this.saveUsers()
    return user
  }

  /** @param {string} id @param {{ name?: unknown, color?: unknown }} change */
  update(id, change) {
    const user = this.get(id)
    if (!user) throw new AuthError(404, 'No such user.')
    if (change.color !== undefined) {
      const color = cleanColor(change.color)
      if (!color) throw new AuthError(400, 'Colours are #rrggbb.')
      user.color = color
    }
    if (change.name !== undefined) {
      const name = cleanName(change.name)
      if (!name) throw new AuthError(400, `Choose a name of 1 to ${NAME_MAX} characters.`)
      const other = user.guest ? null : this.findAccount(name)
      if (other && other.id !== user.id) throw new AuthError(409, 'That name is taken.')
      user.name = name
    }
    this.saveUsers()
    return user
  }

  /** Starts a session; returns the token to put in the cookie (only its hash is kept). @param {string} userId */
  createSession(userId) {
    const token = randomToken(32)
    const now = Date.now()
    this.sessions.set(sha256(token), { hash: sha256(token), userId, created: now, expires: now + SESSION_DAYS * 24 * 3600 * 1000 })
    this.saveSessions()
    return token
  }

  /** @param {string | null} token @returns {StoredUser | null} */
  userForToken(token) {
    if (!token) return null
    const session = this.sessions.get(sha256(token))
    if (!session) return null
    if (session.expires <= Date.now()) {
      this.sessions.delete(session.hash)
      this.saveSessions()
      return null
    }
    return this.get(session.userId)
  }

  /** @param {string | null} token */
  endSession(token) {
    if (token && this.sessions.delete(sha256(token))) this.saveSessions()
  }

  /** Ends a session known only by its stored hash (owner controls: kick). @param {string | null} hash */
  endSessionHash(hash) {
    if (hash && this.sessions.delete(hash)) this.saveSessions()
  }
}
