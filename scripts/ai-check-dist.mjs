#!/usr/bin/env node
// @ts-check
/**
 * Checks that the built app (dist/) contains no API key: no `sk-ant` string at all,
 * and none of the credential values configured for the server (ANTHROPIC_API_KEY,
 * ANTHROPIC_AUTH_TOKEN, MARKET_API_KEY from the environment, the project's .env.local or
 * the desktop app's ~/Library/Application Support/Spreadsheet/.env.local), so a key can
 * never have been bundled into the page by mistake.
 *
 *   npm run build && node scripts/ai-check-dist.mjs
 *
 * Prints only file names and pass/fail, never a key.
 */
import { existsSync, readdirSync, readFileSync, statSync } from 'node:fs'
import { homedir } from 'node:os'
import { join, resolve } from 'node:path'
import { fileURLToPath } from 'node:url'
import { loadServerEnv } from '../server/env.mjs'

const root = resolve(fileURLToPath(new URL('..', import.meta.url)))

/** @param {string} dir @returns {string[]} */
function files(dir) {
  return readdirSync(dir).flatMap((name) => {
    const path = join(dir, name)
    return statSync(path).isDirectory() ? files(path) : [path]
  })
}

/** Variables whose values must never appear in the page (SEC_USER_AGENT holds the user's e-mail address). */
export const SECRET_VARIABLES = ['ANTHROPIC_API_KEY', 'ANTHROPIC_AUTH_TOKEN', 'MARKET_API_KEY', 'SEC_USER_AGENT']

/** The desktop app's config file (electron/server.cjs reads it), when there is one. @returns {Record<string, string>} */
function desktopConfig() {
  const file = join(homedir(), 'Library', 'Application Support', 'Spreadsheet', '.env.local')
  /** @type {Record<string, string>} */
  const out = {}
  if (!existsSync(file)) return out
  for (const line of readFileSync(file, 'utf8').split(/\r?\n/)) {
    const match = /^\s*(?:export\s+)?([A-Z_]+)\s*=\s*(.*?)\s*$/.exec(line)
    if (match && SECRET_VARIABLES.includes(match[1])) out[match[1]] = match[2].replace(/^(['"])(.*)\1$/, '$2')
  }
  return out
}

/**
 * @param {string} [dist]
 * @param {string[]} [extraSecrets] more values to look for (tests)
 * @returns {{ ok: boolean, problems: string[], scanned: number }}
 */
export function checkDist(dist = join(root, 'dist'), extraSecrets = []) {
  if (!existsSync(dist)) return { ok: false, problems: ['dist/ does not exist: run npm run build first.'], scanned: 0 }
  loadServerEnv(root)
  const desktop = desktopConfig()
  const secrets = [...SECRET_VARIABLES.flatMap((name) => [process.env[name], desktop[name]]), ...extraSecrets]
    .filter((value) => typeof value === 'string' && value.length >= 8)
  const problems = []
  const all = files(dist)
  for (const file of all) {
    const text = readFileSync(file).toString('latin1')
    if (text.includes('sk-ant')) problems.push(`${file.slice(root.length + 1)} contains "sk-ant"`)
    if (secrets.some((secret) => text.includes(/** @type {string} */ (secret)))) problems.push(`${file.slice(root.length + 1)} contains a configured credential value`)
  }
  return { ok: problems.length === 0, problems, scanned: all.length }
}

if (process.argv[1] && resolve(process.argv[1]) === fileURLToPath(import.meta.url)) {
  const result = checkDist()
  for (const problem of result.problems) console.error(`FAIL ${problem}`)
  console.log(result.ok ? `PASS no API key (Anthropic or MARKET_API_KEY) in ${result.scanned} files under dist/` : 'FAIL')
  process.exit(result.ok ? 0 : 1)
}
