// @ts-check
import { existsSync, readFileSync } from 'node:fs'
import { join } from 'node:path'

/**
 * Reads `.env.local` (then `.env`) into process.env on the server only, for the
 * variables the AI proxy (ANTHROPIC_*, AI_*) and the market-data proxy (MARKET_*, FX_PROVIDER), the data connections (CONN_*), live collaboration (COLLAB_*) and the SEC EDGAR import (SEC_USER_AGENT) use. Vite would expose only VITE_-prefixed variables to
 * the page, and none of these are prefixed that way, so the key never reaches the
 * browser bundle. Variables already set in the environment win.
 *
 * @param {string} root project directory
 * @returns {string[]} names of the variables that were loaded (never their values)
 */
export function loadServerEnv(root) {
  const loaded = []
  for (const file of ['.env.local', '.env']) {
    const path = join(root, file)
    if (!existsSync(path)) continue
    for (const line of readFileSync(path, 'utf8').split(/\r?\n/)) {
      const match = /^\s*(?:export\s+)?((?:ANTHROPIC|AI|MARKET|CONN|COLLAB)_[A-Z0-9_]+|FX_PROVIDER|SEC_USER_AGENT)\s*=\s*(.*)\s*$/.exec(line)
      if (!match) continue
      const [, name, raw] = match
      if (process.env[name] !== undefined) continue
      process.env[name] = raw.replace(/^(['"])(.*)\1$/, '$2')
      loaded.push(name)
    }
  }
  return loaded
}
