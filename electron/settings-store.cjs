// @ts-check
/**
 * Spreads › Settings… storage (main process only).
 *
 * - Secrets (the Claude API key, the market-data key) are encrypted with Electron's
 *   `safeStorage` (Keychain-backed on macOS) and kept as base64 blobs in
 *   `userData/secrets.json`, file mode 600. When encryption is not available nothing is saved:
 *   there is no plain-text fallback.
 * - Other settings (market provider, SEC_USER_AGENT, LAN sharing, the import answer) are plain
 *   JSON in `userData/settings.json`.
 * - The relay address lives where the server already keeps relays
 *   (`COLLAB_DATA_DIR/relay-settings.json`, server/collab/relay-proxy.mjs), so Share… and
 *   Settings show the same list.
 *
 * Decrypted values leave this module only through `serverEnv()`, which the shell passes to the
 * local server's utility process as environment variables. `status()` (what the Settings window
 * sees) carries only booleans and non-secret values.
 *
 * `safeStorage` is injected so tests use a fake and never touch the user's Keychain.
 */
const fs = require('node:fs')
const path = require('node:path')
const { parseServerEnv } = require('./core.cjs')

/** Settings fields holding secrets → the server variable each becomes. */
const SECRET_FIELDS = /** @type {const} */ ({ aiKey: 'ANTHROPIC_API_KEY', marketKey: 'MARKET_API_KEY' })
/** Non-secret fields → server variable. `lan` becomes COLLAB_LAN=1 (and the `--lan` flag). */
const VALUE_FIELDS = /** @type {const} */ ({ marketProvider: 'MARKET_PROVIDER', fxProvider: 'FX_PROVIDER', secUserAgent: 'SEC_USER_AGENT', lan: 'COLLAB_LAN' })
/** Every field set()/clear() accept. */
const FIELDS = new Set([...Object.keys(SECRET_FIELDS), ...Object.keys(VALUE_FIELDS), 'relayUrl'])

/**
 * Market-data providers a user can pick (server/market/providers/, minus `fake`, which is for
 * development only, and `frankfurter`, which only gives exchange rates and is the FX choice).
 * tests/desktop/settings.test.ts keeps this in step with the folder.
 */
const MARKET_PROVIDERS = ['none', 'fmp', 'alphavantage', 'polygon']
const FX_PROVIDERS = ['', 'frankfurter']

/** Variables the one-time import moves out of a `.env.local`. */
const IMPORTABLE = new Set([...Object.values(SECRET_FIELDS), 'MARKET_PROVIDER', 'FX_PROVIDER', 'SEC_USER_AGENT'])

class SettingsError extends Error {
  /** @param {string} message @param {string} [code] */
  constructor(message, code = 'invalid') {
    super(message)
    this.code = code
  }
}

const ENCRYPTION_UNAVAILABLE = 'This Mac cannot encrypt the key right now (the Keychain is not available to Spreads), so it was not saved. Nothing is ever stored in plain text.'

/**
 * Why a SEC_USER_AGENT value cannot be used, or null. The same rule as server/edgar/client.mjs
 * `userAgentProblem` (tests compare the two), worded for the Settings window.
 * @param {unknown} value
 */
function userAgentProblem(value) {
  if (typeof value !== 'string' || value.trim() === '') return 'Enter a name and your e-mail address, e.g. "YourApp/1.0 you@yourmail.com".'
  const text = value.trim()
  if (text.length < 8 || text.length > 200 || !/^[\x20-\x7e]+$/.test(text)) return 'Use 8 to 200 plain characters, e.g. "YourApp/1.0 you@yourmail.com".'
  if (!/[^\s@]+@[^\s@]+\.[^\s@]+/.test(text)) return 'Include a contact e-mail address; the SEC asks every program for one.'
  if (/@example\.(com|org|net)\b/i.test(text)) return 'That is the example address: use your own e-mail address.'
  return null
}

const LOOPBACK = /^(localhost|127(?:\.\d{1,3}){3}|\[::1\])$/i

/**
 * The relay address rule of server/collab/relay-proxy.mjs `validateRelayUrl` (tests compare the
 * two): https→wss, http→ws; ws only for this computer; no credentials, query or fragment.
 * @param {unknown} text @returns {string | null}
 */
function validateRelayUrl(text) {
  if (typeof text !== 'string' || text.length > 500) return null
  /** @type {URL} */
  let url
  try {
    url = new URL(text.trim())
  } catch {
    return null
  }
  const scheme = url.protocol === 'https:' || url.protocol === 'wss:' ? 'wss:' : url.protocol === 'http:' || url.protocol === 'ws:' ? 'ws:' : null
  if (!scheme) return null
  if (scheme === 'ws:' && !LOOPBACK.test(url.hostname)) return null
  if (url.username || url.password || url.search || url.hash || !url.hostname) return null
  return `${scheme}//${url.host}${url.pathname.replace(/\/+$/, '')}`
}

/**
 * Checks a value for a field; returns the value to store or throws SettingsError.
 * Messages never quote the value (it may be a key).
 * @param {string} field @param {unknown} value
 */
function validateField(field, value) {
  switch (field) {
    case 'aiKey':
    case 'marketKey': {
      if (typeof value !== 'string') throw new SettingsError('Enter the key as text.')
      const key = value.trim()
      if (key.length < 8 || key.length > 512) throw new SettingsError('That does not look like a key (8 to 512 characters).')
      if (!/^[\x21-\x7e]+$/.test(key)) throw new SettingsError('A key has no spaces or special characters.')
      return key
    }
    case 'marketProvider':
      if (typeof value !== 'string' || !MARKET_PROVIDERS.includes(value)) throw new SettingsError('Choose one of the listed providers.')
      return value
    case 'fxProvider':
      if (typeof value !== 'string' || !FX_PROVIDERS.includes(value)) throw new SettingsError('Choose one of the listed exchange-rate sources.')
      return value
    case 'secUserAgent': {
      const problem = userAgentProblem(value)
      if (problem) throw new SettingsError(problem)
      return /** @type {string} */ (value).trim()
    }
    case 'lan':
      if (typeof value !== 'boolean') throw new SettingsError('LAN sharing is on or off.')
      return value
    case 'relayUrl': {
      const url = validateRelayUrl(value)
      if (!url) throw new SettingsError('A relay address starts with wss:// or https:// (ws:// or http:// only for this computer), with no user name, password, query or #fragment.')
      return url
    }
    default:
      throw new SettingsError('Unknown setting.')
  }
}

/** @param {string} file @returns {any} */
function readJson(file) {
  try {
    return JSON.parse(fs.readFileSync(file, 'utf8'))
  } catch {
    return null
  }
}

/**
 * Writes a file atomically with mode 600 (only this user can read it).
 * @param {string} file @param {string} text
 */
function writePrivate(file, text) {
  fs.mkdirSync(path.dirname(file), { recursive: true })
  const tmp = `${file}.${process.pid}.${Date.now()}.tmp`
  fs.writeFileSync(tmp, text, { mode: 0o600 })
  fs.chmodSync(tmp, 0o600)
  fs.renameSync(tmp, file)
  fs.chmodSync(file, 0o600)
}

/**
 * @typedef {{
 *   isEncryptionAvailable(): boolean,
 *   encryptString(text: string): Buffer,
 *   decryptString(data: Buffer): string,
 * }} SafeStorageLike
 */

/**
 * @param {{ dir: string, safeStorage: SafeStorageLike, collabDataDir?: string }} options
 *   `dir` is userData; `collabDataDir` where the server keeps relay-settings.json.
 */
function createSettingsStore(options) {
  const secretsFile = path.join(options.dir, 'secrets.json')
  const settingsFile = path.join(options.dir, 'settings.json')
  const relayFile = () => path.join(options.collabDataDir ?? path.join(options.dir, 'collab-data'), 'relay-settings.json')

  /** @returns {Record<string, string>} field → base64 blob */
  function readBlobs() {
    const data = readJson(secretsFile)
    /** @type {Record<string, string>} */
    const out = {}
    if (data && typeof data === 'object' && data.version === 1 && data.secrets && typeof data.secrets === 'object') {
      for (const field of Object.keys(SECRET_FIELDS)) {
        const blob = data.secrets[field]
        if (typeof blob === 'string' && /^[A-Za-z0-9+/=]+$/.test(blob)) out[field] = blob
      }
    }
    return out
  }

  /** @param {Record<string, string>} blobs */
  function writeBlobs(blobs) {
    writePrivate(secretsFile, `${JSON.stringify({ version: 1, note: 'Encrypted with the macOS Keychain (Electron safeStorage). Not readable without it.', secrets: blobs }, null, 2)}\n`)
  }

  /** @returns {Record<string, any>} */
  function readValues() {
    const data = readJson(settingsFile)
    return data && typeof data === 'object' && !Array.isArray(data) ? data : {}
  }

  /** @param {Record<string, any>} values */
  function writeValues(values) {
    writePrivate(settingsFile, `${JSON.stringify(values, null, 2)}\n`)
  }

  /** @returns {string[]} */
  function relays() {
    const data = readJson(relayFile())
    const list = data && Array.isArray(data.relays) ? data.relays : []
    return list.map(validateRelayUrl).filter((/** @type {string | null} */ url) => url !== null)
  }

  /** @param {string[]} list */
  function writeRelays(list) {
    writePrivate(relayFile(), JSON.stringify({ relays: list }))
  }

  /** @param {string} value */
  function encrypt(value) {
    let available = false
    try {
      available = options.safeStorage.isEncryptionAvailable()
    } catch {
      available = false
    }
    if (!available) throw new SettingsError(ENCRYPTION_UNAVAILABLE, 'encryption-unavailable')
    return options.safeStorage.encryptString(value).toString('base64')
  }

  return {
    /**
     * What the Settings window may see: whether each secret is saved, and the non-secret values.
     * Never a secret value, never a blob.
     */
    status() {
      const blobs = readBlobs()
      const values = readValues()
      return {
        secrets: { aiKey: 'aiKey' in blobs, marketKey: 'marketKey' in blobs },
        values: {
          marketProvider: typeof values.marketProvider === 'string' && MARKET_PROVIDERS.includes(values.marketProvider) ? values.marketProvider : null,
          fxProvider: typeof values.fxProvider === 'string' && FX_PROVIDERS.includes(values.fxProvider) ? values.fxProvider : null,
          secUserAgent: typeof values.secUserAgent === 'string' && !userAgentProblem(values.secUserAgent) ? values.secUserAgent : null,
          lan: values.lan === true,
          relayUrl: relays()[0] ?? null,
        },
      }
    },

    /** Whether any secret is stored. */
    hasSecrets() {
      return Object.keys(readBlobs()).length > 0
    },

    /**
     * Saves one field. Secrets are encrypted first; when that is impossible nothing is written.
     * @param {string} field @param {unknown} value
     */
    set(field, value) {
      if (!FIELDS.has(field)) throw new SettingsError('Unknown setting.')
      const valid = validateField(field, value)
      if (field in SECRET_FIELDS) {
        const blob = encrypt(/** @type {string} */ (valid))
        writeBlobs({ ...readBlobs(), [field]: blob })
      } else if (field === 'relayUrl') {
        const url = /** @type {string} */ (valid)
        writeRelays([url, ...relays().filter((/** @type {string} */ r) => r !== url)].slice(0, 10))
      } else {
        writeValues({ ...readValues(), [field]: valid })
      }
    },

    /** Removes one field (a secret's blob, a value, or the first relay). @param {string} field */
    clear(field) {
      if (!FIELDS.has(field)) throw new SettingsError('Unknown setting.')
      if (field in SECRET_FIELDS) {
        const blobs = readBlobs()
        if (!(field in blobs)) return
        delete blobs[field]
        writeBlobs(blobs)
      } else if (field === 'relayUrl') {
        const list = relays()
        if (list.length) writeRelays(list.slice(1))
      } else {
        const values = readValues()
        if (!(field in values)) return
        delete values[field]
        writeValues(values)
      }
    },

    /**
     * The server variables from Settings, decrypted: only for the server's environment.
     * A blob that no longer decrypts (another Mac, a reset Keychain) is skipped.
     * @returns {{ env: Record<string, string>, lan: boolean, failed: string[] }}
     */
    serverEnv() {
      /** @type {Record<string, string>} */
      const env = {}
      /** @type {string[]} */
      const failed = []
      const blobs = readBlobs()
      for (const [field, name] of Object.entries(SECRET_FIELDS)) {
        const blob = blobs[field]
        if (!blob) continue
        try {
          const value = options.safeStorage.decryptString(Buffer.from(blob, 'base64'))
          if (value) env[name] = value
          else failed.push(field)
        } catch {
          failed.push(field)
        }
      }
      const { values } = this.status()
      if (values.marketProvider) env.MARKET_PROVIDER = values.marketProvider
      if (values.fxProvider) env.FX_PROVIDER = values.fxProvider
      if (values.secUserAgent) env.SEC_USER_AGENT = values.secUserAgent
      if (values.lan) env.COLLAB_LAN = '1'
      return { env, lan: values.lan, failed }
    },

    /** Whether the user chose "Don't ask again" for the import. */
    importDeclined() {
      return readValues().importDeclined === true
    },

    declineImport() {
      writeValues({ ...readValues(), importDeclined: true })
    },

    /**
     * Moves a `.env.local`'s keys and settings into Settings (secrets encrypted), then renames the
     * file `.env.local.imported`. Lines Settings does not manage (CONN_*, COLLAB_*, …) stay in a
     * new `.env.local` so nothing else changes. Encrypts everything before touching the file, so a
     * failure leaves the file as it was. Returns the names imported (never values).
     * @param {string} file
     * @returns {string[]}
     */
    importEnvFile(file) {
      const text = fs.readFileSync(file, 'utf8')
      const found = importableFrom(text)
      /** @type {Record<string, string>} */
      const blobs = { ...readBlobs() }
      /** @type {Record<string, any>} */
      const values = { ...readValues() }
      /** @type {string[]} */
      const imported = []
      for (const [name, raw] of Object.entries(found)) {
        const field = /** @type {string} */ (fieldOfVariable(name))
        let valid
        try {
          valid = validateField(field, raw)
        } catch {
          continue
        }
        if (field in SECRET_FIELDS) blobs[field] = encrypt(/** @type {string} */ (valid))
        else values[field] = valid
        imported.push(name)
      }
      if (!imported.length) return []
      writeBlobs(blobs)
      writeValues(values)
      const kept = text.split(/\r?\n/).filter((line) => {
        const match = /^\s*(?:export\s+)?([A-Z0-9_]+)\s*=/.exec(line)
        return !(match && imported.includes(match[1]))
      })
      fs.renameSync(file, `${file}.imported`)
      fs.chmodSync(`${file}.imported`, 0o600)
      if (kept.some((line) => /^\s*(?:export\s+)?[A-Z0-9_]+\s*=/.test(line))) writePrivate(file, kept.join('\n'))
      return imported
    },
  }
}

/** @param {string} name */
function fieldOfVariable(name) {
  for (const [field, variable] of Object.entries(SECRET_FIELDS)) if (variable === name) return field
  for (const [field, variable] of Object.entries(VALUE_FIELDS)) if (variable === name) return field
  return null
}

/**
 * The variables a `.env.local` holds that the import can move into Settings.
 * @param {string} text @returns {Record<string, string>}
 */
function importableFrom(text) {
  /** @type {Record<string, string>} */
  const out = {}
  for (const [name, value] of Object.entries(parseServerEnv(text))) if (IMPORTABLE.has(name) && value) out[name] = value
  return out
}

/** Whether a `.env.local` is worth offering to import (it has a key Settings stores). @param {string} text */
function hasImportableSecrets(text) {
  const found = importableFrom(text)
  return Object.values(SECRET_FIELDS).some((name) => name in found)
}

module.exports = {
  SECRET_FIELDS,
  VALUE_FIELDS,
  MARKET_PROVIDERS,
  FX_PROVIDERS,
  ENCRYPTION_UNAVAILABLE,
  SettingsError,
  createSettingsStore,
  validateField,
  validateRelayUrl,
  userAgentProblem,
  importableFrom,
  hasImportableSecrets,
}
