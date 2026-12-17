// `npm run desktop:packed-smoke` (after `npm run desktop:pack`): checks the PACKED app,
// release/mac-arm64/Spreads.app, as a user would run it. The app is copied to a temporary folder
// outside the project first (so nothing can be found in the repo by walking up from the app), and
// launched with `cwd=/`, a temporary `--user-data-dir` and a Finder-like minimal environment.
//
// Package: app.asar holds no .env file, no Vite plugin, fakes or source maps; the WASM files and
//   DuckDB extensions are in app.asar.unpacked; app.asar does not name the project folder.
// Run A (SPREADSHEET_SMOKE=flow, the desktop:smoke flow): the server answers, the grid renders, a
//   CSV from the command line opens, typing 42 + Save writes a .sheet, Revert re-reads it; no
//   service worker; a remote fetch is blocked; safe web preferences.
// Run B (driven over the Chrome DevTools protocol, Playwright's connectOverCDP):
//   - the page loads from the local server and /api answers;
//   - the .sheet saved by run A reopens (handed over by a second launch, as Finder does) with 42;
//   - =1+2 gives 3 (the formula worker);
//   - =SQL("select 42 as answer") gives 42 (DuckDB WASM, its worker and extensions);
//   - a Simplex LP Solver run gives 10 (HiGHS WASM);
//   - the .wasm files were served with 200;
//   - every request of the page and its workers stayed on 127.0.0.1, and no process of the app
//     holds a connection to anything but 127.0.0.1 (lsof);
//   - no service worker is registered.
// Exits non-zero on failure. `--app <path.app>` checks another copy; `--in-place` skips the copy;
// `--keep` keeps the temporary folder.
import { execFileSync, spawn, spawnSync } from 'node:child_process'
import { existsSync, mkdtempSync, readdirSync, readFileSync, rmSync, writeFileSync } from 'node:fs'
import { createRequire } from 'node:module'
import { createServer } from 'node:net'
import { tmpdir } from 'node:os'
import { dirname, join, resolve } from 'node:path'
import { fileURLToPath } from 'node:url'
import { smokeProblems, smokeReport } from './lib/desktop-smoke-report.mjs'

const require = createRequire(import.meta.url)
const root = resolve(dirname(fileURLToPath(import.meta.url)), '..')
const argv = process.argv.slice(2)
const option = (/** @type {string} */ name) => {
  const i = argv.indexOf(name)
  return i >= 0 ? argv[i + 1] : undefined
}
const source = resolve(option('--app') ?? join(root, 'release', 'mac-arm64', 'Spreads.app'))
const keep = argv.includes('--keep')

const tmp = mkdtempSync(join(tmpdir(), 'spreads-packed-'))
/** @type {Set<import('node:child_process').ChildProcess>} */
const running = new Set()
/** @type {Record<string, unknown>} */
const results = {}

function cleanup() {
  for (const child of running) stop(child)
  if (!keep) rmSync(tmp, { recursive: true, force: true })
}

/** @param {string} message */
function fail(message) {
  console.error(`packed smoke: FAILED — ${message}`)
  console.error(JSON.stringify(results, null, 2))
  cleanup()
  process.exit(1)
}

/** @param {boolean} ok @param {string} message */
function check(ok, message) {
  if (!ok) fail(message)
}

/** The app's whole process group (it was started detached), so its server and helpers go too. @param {import('node:child_process').ChildProcess} child */
function stop(child) {
  running.delete(child)
  if (child.exitCode !== null || child.signalCode !== null || !child.pid) return
  try {
    process.kill(-child.pid, 'SIGKILL')
  } catch {
    // already gone
  }
}

/** @param {number} ms */
const sleep = (ms) => new Promise((r) => setTimeout(r, ms))

/** @returns {Promise<number>} */
const freePort = () => new Promise((res, rej) => {
  const probe = createServer()
  probe.once('error', rej)
  probe.listen(0, '127.0.0.1', () => {
    const address = probe.address()
    probe.close(() => res(typeof address === 'object' && address ? address.port : 0))
  })
})

// --------------------------------------------------------------------------------------------
// The copy and the package
// --------------------------------------------------------------------------------------------

check(existsSync(source), `${source} does not exist: run \`npm run desktop:pack\` first.`)
const app = argv.includes('--in-place') ? source : join(tmp, 'Spreads.app')
if (app !== source) execFileSync('ditto', [source, app])
const bin = join(app, 'Contents', 'MacOS', 'Spreads')
const resources = join(app, 'Contents', 'Resources')
const asarPath = join(resources, 'app.asar')
check(existsSync(asarPath), 'app.asar is missing')
{
  const asar = require('@electron/asar')
  const files = /** @type {string[]} */ (asar.listPackage(asarPath, { isPack: false })).map((f) => f.replace(/^\//, ''))
  const bad = files.filter((f) => /(^|\/)\.env(\.|$)|\.map$|^server\/(vite-plugin|fake)|\/fake\.mjs$|\/fixtures\//.test(f))
  check(bad.length === 0, `development-only files in app.asar: ${bad.slice(0, 10).join(', ')}`)
  const unpacked = join(resources, 'app.asar.unpacked', 'dist')
  const assets = existsSync(join(unpacked, 'assets')) ? readdirSync(join(unpacked, 'assets')) : []
  check(assets.some((f) => /^highs-.*\.wasm$/.test(f)) && assets.some((f) => /^duckdb-eh-.*\.wasm$/.test(f)) && assets.some((f) => /^duckdb-mvp-.*\.wasm$/.test(f)), 'the WASM files are not in app.asar.unpacked')
  check(existsSync(join(unpacked, 'duckdb-extensions')), 'the DuckDB extensions are not in app.asar.unpacked')
  const bytes = readFileSync(asarPath)
  for (const needle of [root, '/Users/', 'Spreadsheet App']) check(!bytes.includes(needle), `app.asar names a folder of this computer (${needle})`)
  results.package = { files: files.length, wasmUnpacked: assets.filter((f) => f.endsWith('.wasm')) }
}

/** What a Finder launch has, not the shell's variables (keys, NODE_OPTIONS, …). */
const baseEnv = {
  HOME: process.env.HOME ?? '',
  USER: process.env.USER ?? '',
  TMPDIR: process.env.TMPDIR ?? '/tmp',
  PATH: '/usr/bin:/bin:/usr/sbin:/sbin',
  LANG: 'en_US.UTF-8',
}

/**
 * Starts the packed app from `/` in its own process group.
 * @param {string[]} args @param {Record<string, string>} [extraEnv]
 */
function launch(args, extraEnv = {}) {
  const child = spawn(bin, args, { cwd: '/', env: { ...baseEnv, ...extraEnv }, stdio: ['ignore', 'pipe', 'pipe'], detached: true })
  running.add(child)
  let output = ''
  child.stdout?.on('data', (chunk) => { output += chunk })
  child.stderr?.on('data', (chunk) => { output += chunk })
  child.once('exit', () => running.delete(child))
  return { child, output: () => output }
}

// --------------------------------------------------------------------------------------------
// Run A: the desktop:smoke file flow
// --------------------------------------------------------------------------------------------

const csv = join(tmp, 'smoke-input.csv')
const saved = join(tmp, 'smoke-output.sheet')
writeFileSync(csv, 'Name,Value\nA,1\nB,2\n')
{
  const profile = join(tmp, 'profile-a')
  const started = Date.now()
  const run = launch([`--user-data-dir=${profile}`, csv], { SPREADSHEET_SMOKE: 'flow', SPREADSHEET_SMOKE_SAVE_PATH: saved })
  const exited = await Promise.race([new Promise((r) => run.child.once('exit', () => r(true))), sleep(90_000).then(() => false)])
  if (!exited) stop(run.child)
  const report = smokeReport(run.output())
  check(!!report, `run A: no report${exited ? '' : ' (timed out)'}\n${run.output().slice(-3000)}`)
  const problems = smokeProblems(report, { csv, out: saved })
  results.runA = { seconds: (Date.now() - started) / 1000, problems, errors: report.errors }
  check(problems.length === 0, `run A: ${problems.join('; ')}`)
  check(existsSync(join(profile, 'server.json')), 'run A: --user-data-dir was not used for the profile')
}

// --------------------------------------------------------------------------------------------
// Run B: driven over CDP
// --------------------------------------------------------------------------------------------

const { chromium } = require('playwright-core')
const profile = join(tmp, 'profile-b')
const port = await freePort()
const started = Date.now()
const run = launch([`--user-data-dir=${profile}`, `--remote-debugging-port=${port}`, '--remote-debugging-address=127.0.0.1'])
{
  const deadline = Date.now() + 30_000
  let up = false
  while (!up && Date.now() < deadline) {
    up = await fetch(`http://127.0.0.1:${port}/json/version`).then((r) => r.ok, () => false)
    if (!up) await sleep(200)
  }
  check(up, `run B: the app did not start\n${run.output().slice(-3000)}`)
}
const browser = await chromium.connectOverCDP(`http://127.0.0.1:${port}`)
const context = browser.contexts()[0]
/** @type {import('playwright-core').Page | undefined} */
let page
for (let i = 0; i < 150 && !page; i++) {
  page = context.pages().find((p) => p.url().startsWith('http://127.0.0.1:'))
  if (!page) await sleep(200)
}
check(!!page, 'run B: no window on the local server')
const p = /** @type {import('playwright-core').Page} */ (page)
const origin = new URL(p.url()).origin
check(origin !== `http://127.0.0.1:${port}`, 'run B: the window is on the debugging port')

/** @type {Array<{ url: string, status?: number }>} */
const requests = []
/** @param {import('playwright-core').Request} request */
const record = (request) => { requests.push({ url: request.url() }) }
/** @param {import('playwright-core').Response} response */
const recordResponse = (response) => { const r = requests.find((q) => q.url === response.url() && q.status === undefined); if (r) r.status = response.status() }
context.on('request', record)
context.on('response', recordResponse)
p.on('worker', (worker) => worker.url() && requests.push({ url: worker.url() }))

// The server answers, from outside the page too.
const index = await fetch(`${origin}/`).then(async (r) => ({ status: r.status, html: await r.text() }), (e) => ({ status: 0, html: String(e) }))
check(index.status === 200 && index.html.includes('<div id="root"'), `run B: the server did not serve the page (${index.status})`)

// The test handles of a production build (src/app/test-hooks.ts) need ?perf.
const loadedAt = Date.now()
await p.goto(`${origin}/?perf`)
await p.waitForFunction(() => {
  const api = /** @type {any} */ (window).__sheet
  return !!api?.getActiveWorkbook() && !!document.querySelector('.app-grid canvas')
}, undefined, { timeout: 60_000 })
const aiStatus = await p.evaluate(() => fetch('/api/ai/status').then((r) => r.status, (e) => String(e)))
check(aiStatus === 200, `run B: /api/ai/status from the page gave ${aiStatus}`)
results.runB = { pageSeconds: (Date.now() - started) / 1000 }

// Reopen the .sheet saved in run A: a second launch hands it to this one, as Finder would.
{
  await sleep(1500) // the page reports itself pristine (Untitled, not edited) to the shell
  const second = launch([`--user-data-dir=${profile}`, saved])
  await Promise.race([new Promise((r) => second.child.once('exit', r)), sleep(15_000)])
  stop(second.child)
  const found = await p.waitForFunction(() => {
    const wb = /** @type {any} */ (window).__sheet?.getActiveWorkbook()
    if (!wb || !/smoke-output/.test(document.title)) return false
    for (const sheet of wb.getSheets()) {
      const values = sheet.getDataRange().getValues()
      if (values.some((/** @type {unknown[]} */ row) => row.some((v) => v === 42 || v === '42'))) return true
    }
    return false
  }, undefined, { timeout: 30_000 }).then(() => true, () => false)
  check(found, `run B: the saved .sheet did not reopen with 42 (title "${await p.title()}")`)
}

/** Sets a formula on the active sheet and waits for `want` in `read` (A1 refs). @param {string} at @param {string} formula @param {string} read @param {unknown} want @param {number} ms */
async function formula(at, formula, read, want, ms) {
  await p.evaluate(([a, f]) => /** @type {any} */ (window).__sheet.getActiveWorkbook().getActiveSheet().getRange(a).setValue(f), [at, formula])
  const ok = await p.waitForFunction(([r, w]) => {
    const v = /** @type {any} */ (window).__sheet.getActiveWorkbook().getActiveSheet().getRange(r).getValue()
    return v === w || String(v) === String(w)
  }, [read, want], { timeout: ms }).then(() => true, () => false)
  const got = await p.evaluate((r) => /** @type {any} */ (window).__sheet.getActiveWorkbook().getActiveSheet().getRange(r).getValue(), read)
  return { ok, got }
}

{
  const sum = await formula('H1', '=1+2', 'H1', 3, 30_000)
  check(sum.ok, `run B: =1+2 gave ${JSON.stringify(sum.got)}`)
  const sql = await formula('H3', '=SQL("select 42 as answer")', 'H4', 42, 90_000)
  check(sql.ok, `run B: =SQL("select 42 as answer") gave ${JSON.stringify(sql.got)} under the header`)
  await p.evaluate(() => {
    const sheet = /** @type {any} */ (window).__sheet.getActiveWorkbook().getActiveSheet()
    sheet.getRange('H10').setValue(0)
    sheet.getRange('H11').setValue('=H10*2')
  })
  const solved = await p.evaluate(() => /** @type {any} */ (window).__analysis.solve({
    objective: '$H$11', goal: 'max', variables: '$H$10', method: 'simplex', nonNegative: true,
    constraints: [{ left: '$H$10', relation: '<=', right: '5' }],
  })).catch((error) => ({ error: String(error) }))
  check(Math.abs(Number(solved.objective) - 10) < 1e-6, `run B: the Simplex LP Solver (HiGHS) gave ${JSON.stringify(solved)}`)
  Object.assign(/** @type {object} */ (results.runB), { sum: sum.got, sql: sql.got, solver: { status: solved.status, objective: solved.objective } })
}

// WASM came from the app's own server (the bundle's app.asar.unpacked).
{
  const wasm = requests.filter((r) => /\.wasm(\?|$)/.test(r.url))
  results.wasm = wasm.map((r) => `${r.status} ${r.url.replace(origin, '')}`)
  for (const name of ['highs-', 'duckdb-']) check(wasm.some((r) => r.url.includes(`/assets/${name}`) && r.status === 200), `run B: no ${name}*.wasm served with 200`)
}

// No service worker, at least 7 s after the page loaded (the web app registers it when idle, ≤ 5 s).
await sleep(Math.max(0, 7000 - (Date.now() - loadedAt)))
const serviceWorkers = await p.evaluate(() => navigator.serviceWorker ? navigator.serviceWorker.getRegistrations().then((list) => list.length) : 0)
check(serviceWorkers === 0, `run B: ${serviceWorkers} service worker(s) registered`)

// Nothing left 127.0.0.1: the page and its workers' requests, then every socket of the app's processes.
{
  const wsOrigin = origin.replace(/^http/, 'ws')
  const outside = requests.filter((r) => !(r.url.startsWith(`${origin}/`) || r.url.startsWith(`${wsOrigin}/`) || /^(data|blob):/.test(r.url)))
  results.requests = requests.length
  check(outside.length === 0, `run B: requests left the local server: ${outside.map((r) => r.url).slice(0, 10).join(', ')}`)
  const pids = spawnSync('pgrep', ['-f', app], { encoding: 'utf8' }).stdout.split('\n').filter(Boolean)
  const lsof = pids.length ? spawnSync('lsof', ['-a', '-n', '-P', '-i', '-p', pids.join(',')], { encoding: 'utf8' }).stdout : ''
  const remote = lsof.split('\n').filter((line) => /->/.test(line) && !/->(127\.0\.0\.1|\[::1\]|localhost):\d+/.test(line))
  results.sockets = { processes: pids.length, connections: lsof.split('\n').filter((l) => /->/.test(l)).length }
  check(remote.length === 0, `run B: the app holds connections beyond 127.0.0.1:\n${remote.join('\n')}`)
}

results.runB = { .../** @type {object} */ (results.runB), seconds: (Date.now() - started) / 1000 }
await browser.close().catch(() => {})
stop(run.child)
console.log(JSON.stringify(results, null, 2))
cleanup()
console.log('packed smoke: OK')
// Timers of the races above (sleep) would otherwise keep Node waiting.
process.exit(0)
