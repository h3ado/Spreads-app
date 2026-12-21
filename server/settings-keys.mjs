// @ts-check
/**
 * Settings › API keys for the browser version: the page sends a key ONCE, write-only, and this
 * server saves it in `.env.local` on this computer. No value ever comes back.
 *
 *   GET  /api/settings/keys -> KeyStatus (see `keyStatus`): for each field whether it is set and
 *                              where from; the market provider and SEC_USER_AGENT values (not
 *                              secrets); never a key, not even its last characters.
 *   POST /api/settings/keys { anthropicKey?, marketProvider?, marketKey?, secUserAgent? }
 *                           -> the new KeyStatus. `null` or "" removes the variable.
 *
 * Who may write (all checked on every POST, in this order; the page token is also checked by
 * `guardPageToken` before any /api/ handler runs):
 *   - a loopback TCP peer (never another device, whatever the bind address);
 *   - the page token (`x-sa-page` = `sa_page` cookie), so the script sandbox cannot;
 *   - Host and Origin of this server on localhost only (no AI_ALLOWED_HOSTS), Origin required;
 *   - JSON, at most 4 KB, only the four fields;
 *   - not the desktop app (it keeps keys in the Keychain through its own Settings window:
 *     SPREADS_DESKTOP=1 from electron/core.cjs `serverEnvironment`, or an Electron runtime),
 *     and not a server that does not read `.env.local` (SPREADS_SKIP_REPO_ENV=1);
 *   - not while LAN mode is on or an internet relay connection is open (the app is shared then);
 *   - each value valid (`validateKeyValue`), and not one set in the real environment or in
 *     `.env` (the page cannot change those; `.env` is never written).
 *
 * Writing: `.env.local` in `envRoot(root)` (the folder `loadServerEnv` read), other lines and
 * comments kept, the named variables replaced in place, removed, or appended; written to a
 * temporary file with mode 600 in the same folder, then renamed over it. A symlinked
 * `.env.local` is refused. Then process.env is updated and `onChange` resets what the proxies
 * cached (the Anthropic client, the market provider and its answers, the EDGAR client), so the
 * next request uses the new values without a restart.
 *
 * Values are never logged; only variable names are.
 */
import { randomBytes } from 'node:crypto'
import { chmodSync, closeSync, existsSync, lstatSync, openSync, readFileSync, renameSync, rmSync, writeSync } from 'node:fs'
import { join } from 'node:path'
import { userAgentProblem } from './edgar/client.mjs'
import { envRoot, envSources, SERVER_ENV_LINE } from './env.mjs'
import { isLoopbackRequest, LOCAL_ONLY_MESSAGE } from './local-only.mjs'
import { hasPageToken } from './page-token.mjs'
import { checkOrigin } from './validate.mjs'

export const KEYS_PATH = '/api/settings/keys'
export const MAX_KEYS_BODY_BYTES = 4 * 1024
export const ENV_FILE = '.env.local'

/** Fields the page may send → the server variable each sets. */
export const KEY_FIELDS = /** @type {const} */ ({
  anthropicKey: 'ANTHROPIC_API_KEY',
  marketProvider: 'MARKET_PROVIDER',
  marketKey: 'MARKET_API_KEY',
  secUserAgent: 'SEC_USER_AGENT',
})

/** @typedef {keyof typeof KEY_FIELDS} KeyField */

/** Fields whose values are secrets: status says only whether they are set. */
export const SECRET_KEY_FIELDS = new Set(['anthropicKey', 'marketKey'])

/**
 * Market-data providers a user can pick: the same list as the desktop Settings
 * (electron/settings-store.cjs MARKET_PROVIDERS; server/market/providers/ minus `fake` and the
 * exchange-rate-only `frankfurter`). tests/server/settings-keys.test.ts keeps them in step.
 */
export const MARKET_PROVIDERS = /** @type {const} */ (['none', 'fmp', 'alphavantage', 'polygon'])

/** @typedef {{ ok: true, value: string | null } | { ok: false, message: string }} KeyCheck */

/**
 * Checks one value from the page. `null` / "" mean remove. Messages never quote the value.
 * Every accepted value is one line of printable ASCII with none of `" ' \` \\ $`, so it can be
 * written unquoted into `.env.local` and read back exactly, and cannot add another line.
 * @param {KeyField} field @param {unknown} value @param {{ allowFake?: boolean }} [options]
 * @returns {KeyCheck}
 */
export function validateKeyValue(field, value, options = {}) {
  if (value === null || value === '') return { ok: true, value: null }
  if (typeof value !== 'string') return { ok: false, message: 'Send the value as text.' }
  if (value.length > 512) return { ok: false, message: 'That is too long.' }
  const text = value.trim()
  if (text === '') return { ok: false, message: 'Enter a value, or use Remove.' }
  switch (field) {
    case 'anthropicKey':
      if (!text.startsWith('sk-ant-')) return { ok: false, message: 'A Claude API key starts with "sk-ant-". Create one in the Claude Console.' }
      if (text.startsWith('sk-ant-oat')) return { ok: false, message: 'That is a sign-in token, not an API key. Use `ant auth login` in a terminal for a sign-in, or paste an API key (sk-ant-api…).' }
      if (text.length < 20 || text.length > 256 || !/^[A-Za-z0-9_-]+$/.test(text)) return { ok: false, message: 'That does not look like a Claude API key (letters, digits, - and _ only).' }
      return { ok: true, value: text }
    case 'marketKey':
      if (text.length < 8 || text.length > 256 || !/^[A-Za-z0-9._~+/-]+$/.test(text)) return { ok: false, message: 'That does not look like a key (8 to 256 letters, digits or . _ ~ + / -).' }
      return { ok: true, value: text }
    case 'marketProvider': {
      const allowed = /** @type {readonly string[]} */ (MARKET_PROVIDERS)
      if (allowed.includes(text) || (text === 'fake' && options.allowFake)) return { ok: true, value: text }
      return { ok: false, message: 'Choose one of the listed providers.' }
    }
    case 'secUserAgent': {
      const problem = userAgentProblem(text)
      if (problem) return { ok: false, message: problem.replace(/SEC_USER_AGENT in \.env\.local/g, 'The name and e-mail') }
      if (/["'`\\$]/.test(text)) return { ok: false, message: 'Leave out quotes, backslashes and $ signs.' }
      return { ok: true, value: text }
    }
    default:
      return { ok: false, message: 'Unknown setting.' }
  }
}

/**
 * `.env` text with `changes` applied: the first line setting each named variable is replaced
 * (`NAME=value`) or removed (value null), later lines for it are dropped, a variable not there
 * yet is appended. Every other line (comments, blank lines, other variables) is kept as it was.
 * Values must already be valid (`validateKeyValue`).
 * @param {string} text @param {Record<string, string | null>} changes variable name → value
 */
export function rewriteEnvText(text, changes) {
  const eol = text.includes('\r\n') ? '\r\n' : '\n'
  const lines = text === '' ? [] : text.split(/\r?\n/)
  // A trailing newline leaves an empty last element: put it back at the end.
  const trailing = lines.length > 0 && lines[lines.length - 1] === ''
  if (trailing) lines.pop()
  /** @type {Set<string>} */
  const done = new Set()
  /** @type {string[]} */
  const out = []
  for (const line of lines) {
    const name = /^\s*(?:export\s+)?([A-Za-z_][A-Za-z0-9_]*)\s*=/.exec(line)?.[1]
    if (name && Object.hasOwn(changes, name)) {
      if (done.has(name)) continue
      done.add(name)
      const value = changes[name]
      if (value !== null) out.push(`${name}=${value}`)
      continue
    }
    out.push(line)
  }
  for (const [name, value] of Object.entries(changes)) {
    if (!done.has(name) && value !== null) out.push(`${name}=${value}`)
  }
  return out.length ? out.join(eol) + eol : ''
}

/**
 * Applies `changes` to `<dir>/.env.local`: temp file (mode 600, same folder) + rename, then mode
 * 600 on the result. Refuses a symlink. Creates the file when there is none.
 * @param {string} dir @param {Record<string, string | null>} changes
 */
export function writeEnvLocal(dir, changes) {
  const path = join(dir, ENV_FILE)
  let text = ''
  if (existsSync(path)) {
    if (lstatSync(path).isSymbolicLink()) throw Object.assign(new Error(`${ENV_FILE} is a link to another file; edit it by hand.`), { status: 409 })
    text = readFileSync(path, 'utf8')
  }
  const next = rewriteEnvText(text, changes)
  const temp = join(dir, `.env.local.${randomBytes(6).toString('hex')}.tmp`)
  const fd = openSync(temp, 'wx', 0o600)
  try {
    writeSync(fd, next)
  } finally {
    closeSync(fd)
  }
  try {
    chmodSync(temp, 0o600)
    renameSync(temp, path)
  } catch (error) {
    rmSync(temp, { force: true })
    throw error
  }
  chmodSync(path, 0o600)
}

/**
 * Where a variable's current value comes from: `file` (.env.local, which this endpoint may
 * change), `dotenv` (.env, never written here), `env` (the real environment), or null (unset).
 * @param {string} name
 * @returns {'file' | 'dotenv' | 'env' | null}
 */
export function sourceOf(name) {
  if (!process.env[name]) return null
  const from = envSources().get(name)
  return from === '.env.local' ? 'file' : from === '.env' ? 'dotenv' : 'env'
}

/**
 * @typedef {{ set: boolean, source: 'file' | 'dotenv' | 'env' | null, value?: string }} FieldStatus
 * @typedef {{
 *   writable: boolean, reason?: string, file: string, providers: string[],
 *   anthropicKey: FieldStatus, marketProvider: FieldStatus, marketKey: FieldStatus, secUserAgent: FieldStatus,
 * }} KeyStatus
 */

/**
 * The status the page sees: never a secret value.
 * @param {{ writable: boolean, reason?: string, allowFake?: boolean }} state
 * @returns {KeyStatus}
 */
export function keyStatus(state) {
  /** @param {KeyField} field @returns {FieldStatus} */
  const field = (field) => {
    const name = KEY_FIELDS[field]
    const source = sourceOf(name)
    /** @type {FieldStatus} */
    const status = { set: source !== null, source }
    if (!SECRET_KEY_FIELDS.has(field) && source !== null) status.value = String(process.env[name]).trim()
    return status
  }
  return {
    writable: state.writable,
    ...(state.reason ? { reason: state.reason } : {}),
    file: ENV_FILE,
    providers: [...MARKET_PROVIDERS, ...(state.allowFake ? ['fake'] : [])],
    anthropicKey: field('anthropicKey'),
    marketProvider: field('marketProvider'),
    marketKey: field('marketKey'),
    secUserAgent: field('secUserAgent'),
  }
}

/** Whether this server runs inside the desktop app. */
export function insideDesktopApp() {
  return process.env.SPREADS_DESKTOP === '1' || !!process.versions.electron || 'parentPort' in process
}

/** @param {import('node:http').ServerResponse} res @param {number} status @param {unknown} body */
function sendJson(res, status, body) {
  res.writeHead(status, { 'content-type': 'application/json; charset=utf-8', 'cache-control': 'no-store', 'x-content-type-options': 'nosniff' })
  res.end(JSON.stringify(body))
}

/** @param {import('node:http').IncomingMessage} req @returns {Promise<string>} */
function readBody(req) {
  return new Promise((resolve, reject) => {
    let size = 0
    /** @type {Buffer[]} */
    const chunks = []
    req.on('data', (chunk) => {
      size += chunk.length
      if (size > MAX_KEYS_BODY_BYTES) {
        reject(Object.assign(new Error('Request too large.'), { status: 413 }))
        chunks.length = 0
        req.resume()
      } else chunks.push(chunk)
    })
    req.on('end', () => (size > MAX_KEYS_BODY_BYTES ? undefined : resolve(Buffer.concat(chunks).toString('utf8'))))
    req.on('error', reject)
  })
}

/**
 * @param {{
 *   root: string,
 *   dev?: boolean,
 *   lanEnabled?: () => boolean,
 *   relayActive?: () => boolean,
 *   desktop?: () => boolean,
 *   onChange?: (names: string[]) => void | Promise<void>,
 *   log?: (line: string) => void,
 *   aroundWrite?: (path: string, write: () => void) => void,
 * }} options
 *   `aroundWrite` wraps the file write; the dev server uses it to keep Vite from restarting (and
 *   reloading the page) because `.env.local` changed, since the change is applied here directly.
 */
export function createKeysEndpoint(options) {
  const allowFake = () => !!options.dev && process.env.MARKET_FAKE === '1'
  const log = options.log ?? ((line) => console.log(line))

  /** Why keys cannot be saved from the page here, or null when they can. */
  const refusal = () => {
    if ((options.desktop ?? insideDesktopApp)()) return 'The desktop app keeps keys in the Keychain: use Spreads › Settings… instead.'
    if (process.env.SPREADS_SKIP_REPO_ENV === '1') return 'This server does not read .env.local, so keys cannot be saved there.'
    if (options.lanEnabled?.()) return 'The app is shared on your network (LAN mode), so keys cannot be entered from the page. Stop LAN mode, or put them in .env.local.'
    if (options.relayActive?.()) return 'A workbook is shared over the internet right now, so keys cannot be entered from the page. Stop sharing, or put them in .env.local.'
    return null
  }

  const status = () => {
    const reason = refusal()
    return keyStatus({ writable: reason === null, ...(reason ? { reason } : {}), allowFake: allowFake() })
  }

  /**
   * @param {import('node:http').IncomingMessage} req @param {import('node:http').ServerResponse} res
   * @returns {Promise<boolean>} whether the request was for this endpoint
   */
  async function handle(req, res) {
    const url = new URL(req.url ?? '/', 'http://localhost')
    if (url.pathname !== KEYS_PATH) return false
    if (!isLoopbackRequest(req)) {
      sendJson(res, 403, { error: LOCAL_ONLY_MESSAGE })
      return true
    }
    if (!hasPageToken(req)) {
      sendJson(res, 403, { error: 'This request did not come from the app\'s page (reload the page if this keeps happening).' })
      return true
    }
    // Localhost names only: AI_ALLOWED_HOSTS does not widen who may set keys.
    const verdict = checkOrigin({
      method: req.method,
      host: req.headers.host,
      origin: /** @type {string | undefined} */ (req.headers.origin),
      secFetchSite: /** @type {string | undefined} */ (req.headers['sec-fetch-site']),
    }, { port: req.socket.localPort ?? 0 })
    if (!verdict.ok) {
      sendJson(res, 403, { error: verdict.message ?? 'Forbidden.' })
      return true
    }
    if (req.method === 'GET') {
      sendJson(res, 200, status())
      return true
    }
    if (req.method !== 'POST') {
      res.setHeader('allow', 'GET, POST')
      sendJson(res, 405, { error: 'Use GET or POST.' })
      return true
    }
    const reason = refusal()
    if (reason) {
      sendJson(res, 403, { error: reason, status: status() })
      return true
    }
    if (!String(req.headers['content-type'] ?? '').startsWith('application/json')) {
      sendJson(res, 415, { error: 'Send JSON.' })
      return true
    }
    /** @type {unknown} */
    let body
    try {
      body = JSON.parse(await readBody(req))
    } catch (error) {
      const tooLarge = /** @type {{ status?: number }} */ (error).status === 413
      sendJson(res, tooLarge ? 413 : 400, { error: tooLarge ? 'Request too large.' : 'Invalid JSON.' })
      return true
    }
    if (typeof body !== 'object' || body === null || Array.isArray(body)) {
      sendJson(res, 400, { error: 'Send an object.' })
      return true
    }
    const entries = Object.entries(body)
    if (entries.length === 0) {
      sendJson(res, 400, { error: 'Nothing to save.' })
      return true
    }
    /** @type {Record<string, string | null>} */
    const changes = {}
    for (const [field, value] of entries) {
      if (!Object.hasOwn(KEY_FIELDS, field)) {
        sendJson(res, 400, { error: `"${field.slice(0, 40)}" is not a setting this page can change.` })
        return true
      }
      const name = KEY_FIELDS[/** @type {KeyField} */ (field)]
      const checked = validateKeyValue(/** @type {KeyField} */ (field), value, { allowFake: allowFake() })
      if (!checked.ok) {
        sendJson(res, 400, { error: checked.message, field })
        return true
      }
      const source = sourceOf(name)
      if (source === 'env') {
        sendJson(res, 409, { error: `${name} is set in this server's environment, which the page cannot change. Change it where it is set, then restart the server.`, field })
        return true
      }
      if (source === 'dotenv') {
        sendJson(res, 409, { error: `${name} is set in .env, which the page does not change. Move it to .env.local or edit .env by hand.`, field })
        return true
      }
      changes[name] = checked.value
    }
    const dir = envRoot(options.root)
    try {
      const write = () => writeEnvLocal(dir, changes)
      if (options.aroundWrite) options.aroundWrite(join(dir, ENV_FILE), write)
      else write()
    } catch (error) {
      const code = /** @type {{ status?: number }} */ (error).status
      // The error is about the file (permissions, a link); never about a value.
      log(`[settings] could not write ${ENV_FILE}: ${error instanceof Error ? error.name : 'error'}`)
      sendJson(res, code ?? 500, { error: code ? /** @type {Error} */ (error).message : `Could not write ${ENV_FILE} (check the folder's permissions).` })
      return true
    }
    const sources = envSources()
    for (const [name, value] of Object.entries(changes)) {
      if (value === null) {
        delete process.env[name]
        sources.delete(name)
      } else {
        process.env[name] = value
        sources.set(name, '.env.local')
      }
    }
    const names = Object.keys(changes)
    log(`[settings] ${ENV_FILE}: ${names.map((name) => `${name} ${changes[name] === null ? 'removed' : 'saved'}`).join(', ')}`)
    try {
      await options.onChange?.(names)
    } catch (error) {
      log(`[settings] reloading after the change failed: ${error instanceof Error ? error.name : 'error'}`)
    }
    sendJson(res, 200, status())
    return true
  }

  return { handle, status }
}
