// @ts-check
import { existsSync, readFileSync } from 'node:fs'
import { join, resolve } from 'node:path'

/**
 * Reads `.env.local` (then `.env`) into process.env on the server only, for the
 * variables the AI proxy (ANTHROPIC_*, AI_*) and the market-data proxy (MARKET_*, FX_PROVIDER), the data connections (CONN_*), live collaboration (COLLAB_*) and the SEC EDGAR import (SEC_USER_AGENT) use. Vite would expose only VITE_-prefixed variables to
 * the page, and none of these are prefixed that way, so the key never reaches the
 * browser bundle. Variables already set in the environment win.
 *
 * In the desktop app those already-set variables come from the shell (electron/core.cjs
 * `serverEnvironment`): Spreads › Settings (Keychain) first, then the shell's environment, then
 * `userData/.env.local`; this file's repo `.env.local` comes last. A packed app sets
 * SPREADS_SKIP_REPO_ENV=1 and never reads a `.env.local` next to its own files.
 *
 * SPREADS_ENV_ROOT (environment only) reads the files from another folder instead of the
 * project's; the e2e tests point it at a temporary folder. Settings › API keys in the browser
 * version (server/settings-keys.mjs) writes `.env.local` in the same folder.
 *
 * Which file each variable came from is remembered (names only, never values; on `globalThis`,
 * since the dev server's config bundle has its own copy of this module), so the settings
 * endpoint can tell a `.env.local` value it may change from one set in the real environment.
 *
 * @param {string} root project directory
 * @returns {string[]} names of the variables that were loaded (never their values)
 */
export function loadServerEnv(root) {
  /** @type {string[]} */
  const loaded = []
  if (process.env.SPREADS_SKIP_REPO_ENV === '1') return loaded
  const dir = envRoot(root)
  const sources = envSources()
  for (const file of ['.env.local', '.env']) {
    const path = join(dir, file)
    if (!existsSync(path)) continue
    for (const line of readFileSync(path, 'utf8').split(/\r?\n/)) {
      const match = SERVER_ENV_LINE.exec(line)
      if (!match) continue
      const [, name, raw] = match
      if (process.env[name] !== undefined) continue
      process.env[name] = raw.replace(/^(['"])(.*)\1$/, '$2')
      sources.set(name, /** @type {'.env.local' | '.env'} */ (file))
      loaded.push(name)
    }
  }
  return loaded
}

/** A line of a `.env` file that sets one of the server's variables: [, name, raw value]. */
export const SERVER_ENV_LINE = /^\s*(?:export\s+)?((?:ANTHROPIC|AI|MARKET|CONN|COLLAB)_[A-Z0-9_]+|FX_PROVIDER|SEC_USER_AGENT)\s*=\s*(.*)\s*$/

/** The folder whose `.env.local` the server reads (and Settings › API keys writes). @param {string} root */
export function envRoot(root) {
  return resolve(process.env.SPREADS_ENV_ROOT || root)
}

const SOURCES = Symbol.for('spreads.serverEnvSources')

/**
 * Variable name → the file it was loaded from, for this process.
 * @returns {Map<string, '.env.local' | '.env'>}
 */
export function envSources() {
  const store = /** @type {Record<symbol, Map<string, '.env.local' | '.env'>>} */ (/** @type {unknown} */ (globalThis))
  store[SOURCES] ??= new Map()
  return store[SOURCES]
}
