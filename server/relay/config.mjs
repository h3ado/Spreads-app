// @ts-check
/**
 * Relay configuration, from the environment or `--name=value` command-line flags only
 * (`npm run relay -- --port=8443`). Nothing is read from a file the relay serves, and no
 * request can change it.
 *
 *   RELAY_HOST                 bind address (default 127.0.0.1)
 *   RELAY_PORT                 port (default 8787; 0 = any free port)
 *   RELAY_TLS_CERT / _KEY      PEM files: serve https/wss. Without them a non-loopback bind is
 *                              refused unless RELAY_ALLOW_INSECURE=1 (a loud warning is printed)
 *   RELAY_DATA_DIR             where the encrypted room logs go (default ./.relay-data)
 *   RELAY_MAX_ROOMS            rooms kept at once (default 100)
 *   RELAY_MAX_ROOM_BYTES       stored ciphertext per room, snapshot + log (default 64 MiB)
 *   RELAY_MAX_MSG_BYTES        one WebSocket message (default 16 MiB)
 *   RELAY_ADMIN_TOKEN          needed to create a room (unless RELAY_OPEN_ROOMS=1)
 *   RELAY_OPEN_ROOMS=1         anyone who can reach the relay may create a room
 *   RELAY_IDLE_DAYS            rooms nobody used for this long are deleted (default 30)
 *   RELAY_ALLOWED_ORIGINS      optional comma list; a handshake carrying another Origin is refused
 *                              (no Origin, as from the app's own server or the desktop app, is allowed)
 *   RELAY_TRUST_PROXY=1        take the client address for rate limits from X-Forwarded-For
 *                              (only behind your own reverse proxy)
 *   RELAY_IP_MSGS_PER_SEC      per-address message rate (default 60, burst 4x)
 *   RELAY_ROOM_MSGS_PER_SEC    per-room message rate (default 120, burst 4x)
 */
import { readFileSync } from 'node:fs'
import { resolve } from 'node:path'

export class RelayConfigError extends Error {}

export const DEFAULTS = Object.freeze({
  host: '127.0.0.1',
  port: 8787,
  maxRooms: 100,
  maxRoomBytes: 64 * 1024 * 1024,
  maxMsgBytes: 16 * 1024 * 1024,
  idleDays: 30,
  ipMsgsPerSec: 60,
  roomMsgsPerSec: 120,
})

/**
 * @typedef {{
 *   host: string,
 *   port: number,
 *   tls: { cert: string, key: string } | null,
 *   insecure: boolean,
 *   dataDir: string,
 *   maxRooms: number,
 *   maxRoomBytes: number,
 *   maxMsgBytes: number,
 *   adminToken: string | null,
 *   openRooms: boolean,
 *   idleMs: number,
 *   allowedOrigins: string[],
 *   trustProxy: boolean,
 *   ipMsgsPerSec: number,
 *   roomMsgsPerSec: number,
 *   warnings: string[],
 * }} RelayConfig
 */

/** Whether a bind address is this machine only. @param {string} host */
export function isLoopbackHost(host) {
  const h = host.toLowerCase().replace(/^\[|\]$/g, '')
  return h === 'localhost' || h === '::1' || /^127\.\d{1,3}\.\d{1,3}\.\d{1,3}$/.test(h)
}

/** `--port=8443` style flags as RELAY_PORT etc. @param {string[]} argv */
export function flagsToEnv(argv) {
  /** @type {Record<string, string>} */
  const out = {}
  for (const arg of argv) {
    const match = /^--([a-z][a-z-]*)(?:=(.*))?$/.exec(arg)
    if (!match) continue
    out[`RELAY_${match[1].replace(/-/g, '_').toUpperCase()}`] = match[2] ?? '1'
  }
  return out
}

/**
 * @param {Record<string, string | undefined>} env
 * @param {string[]} [argv]
 * @returns {RelayConfig}
 */
export function relayConfig(env, argv = []) {
  const all = { ...env, ...flagsToEnv(argv) }
  /** @param {string} name @param {number} fallback @param {number} [min] */
  const int = (name, fallback, min = 1) => {
    const raw = all[name]
    if (raw === undefined || raw === '') return fallback
    const value = Number(raw)
    if (!Number.isInteger(value) || value < min) throw new RelayConfigError(`${name} must be a whole number of at least ${min}.`)
    return value
  }
  const host = (all.RELAY_HOST || DEFAULTS.host).trim()
  if (!/^[\w.:[\]-]{1,255}$/.test(host)) throw new RelayConfigError('RELAY_HOST is not a host name or address.')
  const port = int('RELAY_PORT', DEFAULTS.port, 0)
  if (port > 65535) throw new RelayConfigError('RELAY_PORT must be at most 65535.')
  const certFile = all.RELAY_TLS_CERT
  const keyFile = all.RELAY_TLS_KEY
  if (!!certFile !== !!keyFile) throw new RelayConfigError('Set both RELAY_TLS_CERT and RELAY_TLS_KEY, or neither.')
  /** @type {{ cert: string, key: string } | null} */
  let tls = null
  if (certFile && keyFile) {
    try {
      tls = { cert: readFileSync(resolve(certFile), 'utf8'), key: readFileSync(resolve(keyFile), 'utf8') }
    } catch {
      throw new RelayConfigError('RELAY_TLS_CERT or RELAY_TLS_KEY could not be read.')
    }
  }
  const insecure = all.RELAY_ALLOW_INSECURE === '1'
  /** @type {string[]} */
  const warnings = []
  if (!tls && !isLoopbackHost(host)) {
    if (!insecure) {
      throw new RelayConfigError(`Refusing to listen on ${host} without TLS. Set RELAY_TLS_CERT and RELAY_TLS_KEY (or put the relay behind a TLS reverse proxy and bind it to 127.0.0.1). RELAY_ALLOW_INSECURE=1 overrides this.`)
    }
    warnings.push(
      '!!! ================================================================== !!!',
      `!!! RELAY_ALLOW_INSECURE=1: listening on ${host} WITHOUT TLS.`,
      '!!! Room tokens travel in clear text: anyone on the path can take over',
      '!!! rooms (workbook contents stay end-to-end encrypted). Use TLS.',
      '!!! ================================================================== !!!',
    )
  }
  const adminToken = all.RELAY_ADMIN_TOKEN ? all.RELAY_ADMIN_TOKEN : null
  if (adminToken !== null && adminToken.length < 16) throw new RelayConfigError('RELAY_ADMIN_TOKEN must be at least 16 characters (use a long random value).')
  const openRooms = all.RELAY_OPEN_ROOMS === '1'
  if (!adminToken && !openRooms) warnings.push('No RELAY_ADMIN_TOKEN and RELAY_OPEN_ROOMS is off: nobody can create rooms.')
  const idleDays = Number(all.RELAY_IDLE_DAYS ?? DEFAULTS.idleDays)
  if (!Number.isFinite(idleDays) || idleDays <= 0) throw new RelayConfigError('RELAY_IDLE_DAYS must be a positive number.')
  return {
    host,
    port,
    tls,
    insecure,
    dataDir: resolve(all.RELAY_DATA_DIR || '.relay-data'),
    maxRooms: int('RELAY_MAX_ROOMS', DEFAULTS.maxRooms),
    maxRoomBytes: int('RELAY_MAX_ROOM_BYTES', DEFAULTS.maxRoomBytes, 1024),
    maxMsgBytes: int('RELAY_MAX_MSG_BYTES', DEFAULTS.maxMsgBytes, 1024),
    adminToken,
    openRooms,
    idleMs: idleDays * 24 * 60 * 60 * 1000,
    allowedOrigins: (all.RELAY_ALLOWED_ORIGINS ?? '').split(',').map((o) => o.trim()).filter(Boolean),
    trustProxy: all.RELAY_TRUST_PROXY === '1',
    ipMsgsPerSec: int('RELAY_IP_MSGS_PER_SEC', DEFAULTS.ipMsgsPerSec),
    roomMsgsPerSec: int('RELAY_ROOM_MSGS_PER_SEC', DEFAULTS.roomMsgsPerSec),
    warnings,
  }
}
