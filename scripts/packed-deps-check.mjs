// `node scripts/packed-deps-check.mjs [path/to/Spreads.app]` (after `npm run desktop:pack`):
// every import of the packed app's server and shell resolves INSIDE the package.
//
// 1. Static: reads app.asar with @electron/asar and follows every import/export-from/require/
//    import() of server/** and electron/**, and of every package file they reach, resolving
//    relative paths, Node built-ins and packages (node_modules lookup + package.json `exports`)
//    against the asar's own files only. A specifier that is not a plain string fails the check
//    unless DYNAMIC below says what it loads; DEV_ONLY lists imports that production never runs
//    and whose targets are left out on purpose; OPTIONAL lists packages' own optional extras
//    (loaded in try/catch) that the app does not need.
// 2. At run time: copies the app outside the project, then runs its own binary as Node
//    (ELECTRON_RUN_AS_NODE) to import every server module from app.asar and load `pg` the way
//    the server does, from `/`, so nothing can come from this repo's node_modules.
//
// Exits non-zero with the list of problems.
import { execFileSync, spawnSync } from 'node:child_process'
import { builtinModules, createRequire } from 'node:module'
import { existsSync, mkdtempSync, rmSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { dirname, join, posix, resolve } from 'node:path'
import { fileURLToPath } from 'node:url'

const require = createRequire(import.meta.url)
const asar = require('@electron/asar')
const root = resolve(dirname(fileURLToPath(import.meta.url)), '..')
const appPath = resolve(process.argv[2] ?? join(root, 'release', 'mac-arm64', 'Spreads.app'))
const archive = join(appPath, 'Contents', 'Resources', 'app.asar')
if (!existsSync(archive)) {
  console.error(`packed deps check: ${archive} does not exist; run \`npm run desktop:pack\` first.`)
  process.exit(1)
}

/** What a non-literal import loads, by file. */
const DYNAMIC = {
  // `const name = 'pg'; await import(name)`: loaded on first use (server/connections/postgres.mjs).
  'server/connections/postgres.mjs': ['pg'],
  // `./market/providers/${name}.mjs` for the configured provider (the fake one is development-only).
  'server/market-proxy.mjs': ['./market/providers/none.mjs', './market/providers/fmp.mjs', './market/providers/alphavantage.mjs', './market/providers/polygon.mjs', './market/providers/frankfurter.mjs'],
}
/** Imports production never runs; their targets are left out of the package on purpose. */
const DEV_ONLY = {
  // Only with `dev: true` (the Vite plugin) and EDGAR_FAKE=1; server/index.mjs passes dev: false.
  'server/edgar/proxy.mjs': ['./fake.mjs'],
}
/** Text that looks like an import but isn't one Node runs (code for another runtime, in a string). */
const NOT_NODE = {
  // `ObjC.import("CoreServices")` inside the JavaScript-for-Automation script run by osascript.
  'electron/default-app.cjs': ['CoreServices'],
}
/** Packages' optional extras, loaded in try/catch or only when asked for. */
const OPTIONAL = new Set(['bufferutil', 'utf-8-validate', 'pg-native', 'cloudflare:sockets', 'zod', 'zod/v3', 'zod/v4'])

const files = new Set(/** @type {string[]} */ (asar.listPackage(archive, { isPack: false })).map((f) => f.replace(/^[/\\]/, '').split('\\').join('/')))
/** @param {string} file */
const read = (file) => asar.extractFile(archive, file).toString('utf8')
const builtins = new Set(builtinModules.flatMap((m) => [m, `node:${m}`]))

/**
 * Specifiers in a file, with block comments (JSDoc types) left out.
 * @param {string} text @returns {{ literal: string[], dynamic: number }}
 */
function specifiers(text) {
  const code = text.replace(/\/\*[\s\S]*?\*\//g, '').replace(/^\s*\/\/.*$/gm, '')
  const literal = new Set()
  const patterns = [
    /\bimport\s+(?:[\w*{}\s,$]+?\s+from\s+)?['"]([^'"]+)['"]/g,
    /\bexport\s+(?:\*|\*\s+as\s+\w+|\{[^}]*\})\s+from\s+['"]([^'"]+)['"]/g,
    /\bimport\(\s*['"]([^'"]+)['"]\s*\)/g,
    /\brequire\(\s*['"]([^'"]+)['"]\s*\)/g,
  ]
  for (const re of patterns) for (const m of code.matchAll(re)) literal.add(m[1])
  const dynamic = [...code.matchAll(/\b(?:import|require)\(\s*(?!['"])([^)]*)\)/g)].filter((m) => !/^\s*$/.test(m[1])).length
  return { literal: [...literal], dynamic }
}

/** @param {string} file a file in the asar */
function isJs(file) {
  return /\.(c|m)?js$/.test(file)
}

/** A file as Node would find it from a path without (or with) its extension. @param {string} base */
function asFile(base) {
  for (const candidate of [base, `${base}.js`, `${base}.mjs`, `${base}.cjs`, `${base}.json`, `${base}/index.js`, `${base}/index.mjs`, `${base}/index.cjs`]) if (files.has(candidate) && isJsOrJson(candidate)) return candidate
  return null
}
const isJsOrJson = (/** @type {string} */ f) => isJs(f) || f.endsWith('.json') || f.endsWith('.node')

/** @param {unknown} target @returns {string | null} */
function pickCondition(target) {
  if (typeof target === 'string') return target
  if (Array.isArray(target)) {
    for (const t of target) {
      const picked = pickCondition(t)
      if (picked) return picked
    }
    return null
  }
  if (target && typeof target === 'object') {
    for (const key of ['node', 'import', 'require', 'default']) {
      if (key in target) {
        const picked = pickCondition(/** @type {Record<string, unknown>} */ (target)[key])
        if (picked) return picked
      }
    }
  }
  return null
}

/**
 * The file a package specifier names, looked up from `fromDir` inside the asar.
 * @param {string} spec @param {string} fromDir
 */
function resolvePackage(spec, fromDir) {
  const parts = spec.split('/')
  const name = spec.startsWith('@') ? parts.slice(0, 2).join('/') : parts[0]
  const sub = spec.slice(name.length) // '' or '/x/y'
  let dir = fromDir
  for (;;) {
    const pkgDir = posix.join(dir, 'node_modules', name)
    if (files.has(`${pkgDir}/package.json`)) {
      const pkg = JSON.parse(read(`${pkgDir}/package.json`))
      if (pkg.exports !== undefined) {
        const exportsMap = typeof pkg.exports === 'string' || Array.isArray(pkg.exports) || !Object.keys(pkg.exports).some((k) => k.startsWith('.')) ? { '.': pkg.exports } : pkg.exports
        const key = `.${sub}`
        let target = key in exportsMap ? pickCondition(exportsMap[key]) : null
        if (!target) {
          for (const [pattern, value] of Object.entries(exportsMap)) {
            if (!pattern.includes('*')) continue
            const [pre, post] = pattern.split('*')
            if (key.startsWith(pre) && key.endsWith(post)) {
              const picked = pickCondition(value)
              if (picked) target = picked.replace('*', key.slice(pre.length, key.length - post.length))
            }
          }
        }
        return target ? asFile(posix.normalize(posix.join(pkgDir, target))) : null
      }
      if (sub) return asFile(posix.join(pkgDir, sub.slice(1)))
      return asFile(posix.normalize(posix.join(pkgDir, pkg.main ?? 'index.js')))
    }
    if (dir === '' || dir === '.') return null
    const up = posix.dirname(dir)
    dir = up === dir ? '' : up
  }
}

/** @type {string[]} */
const problems = []
const start = [...files].filter((f) => (/^server\//.test(f) && isJs(f)) || (/^electron\//.test(f) && isJs(f)))
const queue = [...start]
const seen = new Set(queue)
let checked = 0
while (queue.length) {
  const file = /** @type {string} */ (queue.shift())
  if (!isJs(file)) continue
  checked++
  const { literal, dynamic } = specifiers(read(file))
  const inApp = /^(server|electron)\//.test(file)
  const extra = /** @type {Record<string, string[]>} */ (DYNAMIC)[file] ?? []
  if (inApp && dynamic > 0 && extra.length === 0) problems.push(`${file}: ${dynamic} import(s) with a computed name; list what they load in DYNAMIC`)
  const devOnly = new Set([...(/** @type {Record<string, string[]>} */ (DEV_ONLY)[file] ?? []), ...(/** @type {Record<string, string[]>} */ (NOT_NODE)[file] ?? [])])
  for (const spec of [...literal, ...extra]) {
    if (devOnly.has(spec)) continue
    if (builtins.has(spec) || (spec === 'electron' && file.startsWith('electron/'))) continue
    if (/^node:/.test(spec)) {
      problems.push(`${file}: unknown built-in ${spec}`)
      continue
    }
    let target = null
    if (spec.startsWith('.') || spec.startsWith('/')) target = asFile(posix.normalize(posix.join(posix.dirname(file), spec)))
    else target = resolvePackage(spec, posix.dirname(file))
    if (!target) {
      if (!inApp && (OPTIONAL.has(spec) || OPTIONAL.has(spec.split('/')[0]))) continue
      problems.push(`${file}: "${spec}" is not in the package`)
      continue
    }
    if (!seen.has(target)) {
      seen.add(target)
      queue.push(target)
    }
  }
}

// ---- At run time, from a copy outside the project ----
const tmp = mkdtempSync(join(tmpdir(), 'spreads-deps-'))
let runtime = 'not run'
try {
  const copy = join(tmp, 'Spreads.app')
  execFileSync('ditto', [appPath, copy])
  const packed = join(copy, 'Contents', 'Resources', 'app.asar')
  const modules = start.filter((f) => f.startsWith('server/') && f !== 'server/index.mjs')
  const probe = join(tmp, 'probe.mjs')
  writeFileSync(probe, `
import { pathToFileURL } from 'node:url'
const asar = ${JSON.stringify(packed)}
const failed = []
for (const file of ${JSON.stringify(modules)}) {
  try { await import(pathToFileURL(asar + '/' + file).href) } catch (error) { failed.push(file + ': ' + (error && error.message)) }
}
try {
  const { pgClient } = await import(pathToFileURL(asar + '/server/connections/postgres.mjs').href)
  const client = await pgClient('postgres://nobody@127.0.0.1:1/none', 1000)
  if (typeof client.connect !== 'function') failed.push('pg: no Client')
} catch (error) { failed.push('pg: ' + (error && error.message)) }
console.log(JSON.stringify({ imported: ${modules.length}, failed }))
`)
  const result = spawnSync(join(copy, 'Contents', 'MacOS', 'Spreads'), [probe], {
    cwd: '/',
    env: { ELECTRON_RUN_AS_NODE: '1', HOME: process.env.HOME ?? '', PATH: '/usr/bin:/bin' },
    encoding: 'utf8',
    timeout: 60_000,
  })
  const line = (result.stdout ?? '').split('\n').find((l) => l.startsWith('{'))
  if (!line) problems.push(`run time: no result (${result.status}) ${result.stderr?.slice(-2000)}`)
  else {
    const report = JSON.parse(line)
    runtime = `${report.imported} server modules imported, pg loaded`
    for (const f of report.failed) problems.push(`run time: ${f}`)
  }
} finally {
  rmSync(tmp, { recursive: true, force: true })
}

if (problems.length) {
  console.error(`packed deps check: FAILED\n${problems.map((p) => `  - ${p}`).join('\n')}`)
  process.exit(1)
}
console.log(`packed deps check: OK — ${checked} files followed from ${start.length} server/shell files inside app.asar; ${runtime}.`)
