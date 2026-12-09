#!/usr/bin/env node
// @ts-check
/**
 * Checks that the built app (dist/) contains no API key: no `sk-ant` string at all,
 * and none of the credential values configured for the server (from the environment
 * or .env.local), so a key can never have been bundled into the page by mistake.
 *
 *   npm run build && node scripts/ai-check-dist.mjs
 *
 * Prints only file names and pass/fail, never a key.
 */
import { existsSync, readdirSync, readFileSync, statSync } from 'node:fs'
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

/** @returns {{ ok: boolean, problems: string[], scanned: number }} */
export function checkDist(dist = join(root, 'dist')) {
  if (!existsSync(dist)) return { ok: false, problems: ['dist/ does not exist: run npm run build first.'], scanned: 0 }
  loadServerEnv(root)
  const secrets = ['ANTHROPIC_API_KEY', 'ANTHROPIC_AUTH_TOKEN']
    .map((name) => process.env[name])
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
  console.log(result.ok ? `PASS no API key in ${result.scanned} files under dist/` : 'FAIL')
  process.exit(result.ok ? 0 : 1)
}
