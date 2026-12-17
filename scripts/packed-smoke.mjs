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
// Run C (Settings and the .env.local import, smoke-run fake safeStorage, never the Keychain):
//   - a `.env.local` with a fake key in the profile is offered for import at launch; the dialog is
//     answered "Import" by the smoke hook (SPREADSHEET_SMOKE_IMPORT); the key ends up encrypted in
//     secrets.json and the file is renamed `.env.local.imported` (its other lines stay);
//   - Spreads › Settings… opens from the menu (clicked in the main process over its inspector),
//     its page loads from inside app.asar (the settings session's file allow-list), shows the key
//     as "in the Keychain"; Remove, Save of another fake key, Remove again each restart the server
//     and the AI status follows; the workbook page never sees the key; nor does the app's output.
// Run D (data folder, with HOME pointed at a temporary folder holding a fake legacy
//   "Spreadsheet" folder): --user-data-dir wins over it; without the override the legacy folder
//   is used (when Electron's appData follows HOME; otherwise only tests/desktop/data-folder.test.ts).
// Run E (performance): cold start (launch → grid drawn) over --perf-runs (default 3) launches with
//   fresh profiles, median; memory (RSS of every process of the app) 5 s after the grid.
// Every launch uses SPREADSHEET_SMOKE (`flow` for run A, `driven` after), so settings use the
// smoke-run stand-in for safeStorage and nothing reaches the Keychain.
// `--fused` (release:mac, after scripts/desktop-fuses.mjs): checks the fuse wire, then runs only
//   A and B. C drives the main process over --inspect, which the fuses turn off; launching at all
//   also proves the asar integrity check accepts app.asar.
// Exits non-zero on failure. `--app <path.app>` checks another copy; `--in-place` skips the copy;
// `--keep` keeps the temporary folder; `--json <file>` also writes the results there.
import { execFileSync, spawn, spawnSync } from 'node:child_process'
import { existsSync, mkdirSync, mkdtempSync, readdirSync, readFileSync, realpathSync, rmSync, statSync, writeFileSync } from 'node:fs'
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
const perfRuns = Math.max(1, Number(option('--perf-runs') ?? 3) || 3)
const jsonOut = option('--json')
const fused = argv.includes('--fused')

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
if (fused) {
  const { fuseProblems } = await import('./desktop-fuses.mjs')
  const problems = await fuseProblems(bin)
  check(problems.length === 0, `fuses: ${problems.join('; ')}`)
  results.fuses = 'set'
}

/** What a Finder launch has, not the shell's variables (keys, NODE_OPTIONS, …). */
const baseEnv = {
  HOME: process.env.HOME ?? '',
  USER: process.env.USER ?? '',
  TMPDIR: process.env.TMPDIR ?? '/tmp',
  PATH: '/usr/bin:/bin:/usr/sbin:/sbin',
  LANG: 'en_US.UTF-8',
}

/** Smoke-run storage and dialogs (the fake safeStorage: never the Keychain), no self-check. */
const DRIVEN = { SPREADSHEET_SMOKE: 'driven' }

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
// Driving a launch: the page over CDP (Playwright), the main process over its Node inspector
// --------------------------------------------------------------------------------------------

/** @param {string} url @param {number} ms */
async function waitForJson(url, ms) {
  const deadline = Date.now() + ms
  while (Date.now() < deadline) {
    const json = await fetch(url).then((r) => (r.ok ? r.json() : null), () => null)
    if (json) return json
    await sleep(100)
  }
  return null
}

/**
 * A minimal Chrome DevTools protocol client for one target (the main process's Node inspector or
 * the hidden Settings page): `evaluate` returns the value or throws the page's exception.
 * @param {string} wsUrl
 */
async function cdpTarget(wsUrl) {
  const ws = new WebSocket(wsUrl)
  await new Promise((res, rej) => {
    ws.onopen = res
    ws.onerror = () => rej(new Error(`could not connect to ${wsUrl}`))
  })
  let nextId = 1
  /** @type {Map<number, (message: any) => void>} */
  const waiting = new Map()
  ws.onmessage = (event) => {
    const message = JSON.parse(String(event.data))
    waiting.get(message.id)?.(message)
    waiting.delete(message.id)
  }
  return {
    /** @param {string} expression @returns {Promise<any>} */
    async evaluate(expression) {
      const id = nextId++
      const message = await new Promise((res) => {
        waiting.set(id, res)
        ws.send(JSON.stringify({ id, method: 'Runtime.evaluate', params: { expression, includeCommandLineAPI: true, awaitPromise: true, returnByValue: true } }))
      })
      if (message.error) throw new Error(message.error.message)
      if (message.result.exceptionDetails) throw new Error(message.result.exceptionDetails.exception?.description ?? message.result.exceptionDetails.text)
      return message.result.result.value
    },
    close: () => ws.close(),
  }
}

/**
 * Launches the app with smoke-run storage, a fresh debugging port for the page and (with
 * `inspect`) one for the main process; waits for the workbook window's grid.
 * @param {{ profile?: string, env?: Record<string, string>, inspect?: boolean, label: string }} options
 */
async function startDriven({ profile, env = {}, inspect = false, label }) {
  const pagePort = await freePort()
  const mainPort = inspect ? await freePort() : 0
  const args = [`--remote-debugging-port=${pagePort}`, '--remote-debugging-address=127.0.0.1']
  if (profile) args.unshift(`--user-data-dir=${profile}`)
  if (inspect) args.push(`--inspect=127.0.0.1:${mainPort}`)
  const launchedAt = Date.now()
  const run = launch(args, { ...DRIVEN, ...env })
  const version = await waitForJson(`http://127.0.0.1:${pagePort}/json/version`, 30_000)
  check(!!version, `${label}: the app did not start\n${run.output().slice(-3000)}`)
  const browser = await chromium.connectOverCDP(`http://127.0.0.1:${pagePort}`)
  const context = browser.contexts()[0]
  /** @type {import('playwright-core').Page | undefined} */
  let page
  let gridAt = 0
  const deadline = Date.now() + 60_000
  while (!gridAt && Date.now() < deadline) {
    page ??= context.pages().find((p) => p.url().startsWith('http://127.0.0.1:'))
    if (page && (await page.evaluate(() => !!document.querySelector('.app-grid canvas')).catch(() => false))) gridAt = Date.now()
    else await sleep(50)
  }
  check(!!page && gridAt > 0, `${label}: the grid did not render\n${run.output().slice(-3000)}`)
  /** @type {Awaited<ReturnType<typeof cdpTarget>> | null} */
  let main = null
  if (inspect) {
    const list = await waitForJson(`http://127.0.0.1:${mainPort}/json/list`, 10_000)
    check(Array.isArray(list) && list[0]?.webSocketDebuggerUrl, `${label}: no main-process inspector`)
    main = await cdpTarget(list[0].webSocketDebuggerUrl)
  }
  return {
    run,
    browser,
    page: /** @type {import('playwright-core').Page} */ (page),
    main,
    pagePort,
    coldStartMs: gridAt - launchedAt,
    async close() {
      main?.close()
      await browser.close().catch(() => {})
      stop(run.child)
      await Promise.race([new Promise((r) => run.child.once('exit', r)), sleep(5000)])
    },
  }
}

/** Polls `test` every 100 ms for up to `ms`. @param {() => Promise<boolean>} test @param {number} [ms] */
async function until(test, ms = 30_000) {
  const end = Date.now() + ms
  while (Date.now() < end) {
    if (await test().catch(() => false)) return true
    await sleep(100)
  }
  return false
}

// --------------------------------------------------------------------------------------------
// Run C: the .env.local import, then Spreads › Settings… inside the packed app
// --------------------------------------------------------------------------------------------

async function runSettingsAndImport() {
  const IMPORTED_KEY = 'test-key-not-real'
  const SAVED_KEY = 'test-key-not-real-0123456789abcdef'
  const profile = join(tmp, 'profile-c')
  mkdirSync(profile, { recursive: true })
  const envFile = join(profile, '.env.local')
  writeFileSync(envFile, `# smoke run: a fake key\nANTHROPIC_API_KEY=${IMPORTED_KEY}\nSPREADS_SMOKE_NOTE=kept\n`, { mode: 0o600 })
  const d = await startDriven({ profile, env: { SPREADSHEET_SMOKE_IMPORT: 'import' }, inspect: true, label: 'run C' })
  const r = /** @type {Record<string, unknown>} */ ({})
  results.runC = r
  try {
    // The import dialog, answered "Import" by the smoke hook.
    const dialogs = d.run.output().split('\n').filter((l) => l.startsWith('SMOKE-DIALOG ')).map((l) => JSON.parse(l.slice(13)))
    r.dialogs = dialogs.map((x) => x.message)
    check(dialogs[0]?.message === 'Import your keys into the Keychain?' && JSON.stringify(dialogs[0]?.buttons) === JSON.stringify(['Import', 'Not now', "Don't Ask Again"]) && String(dialogs[0]?.detail).includes('ANTHROPIC_API_KEY'),
      `run C: the import dialog was not offered as expected: ${JSON.stringify(dialogs[0] ?? null)}`)
    check(dialogs[1]?.message === 'Imported into the Keychain.' && String(dialogs[1]?.detail).includes('ANTHROPIC_API_KEY'), `run C: the import did not report success: ${JSON.stringify(dialogs[1] ?? null)}`)
    const secretsFile = join(profile, 'secrets.json')
    const secrets = existsSync(secretsFile) ? readFileSync(secretsFile, 'utf8') : ''
    const blob = (() => { try { return Buffer.from(JSON.parse(secrets).secrets.aiKey, 'base64').toString('utf8') } catch { return '' } })()
    const left = existsSync(envFile) ? readFileSync(envFile, 'utf8') : null
    r.import = {
      encrypted: !!blob && !secrets.includes(IMPORTED_KEY),
      fakeSafeStorage: blob.startsWith('fake-v1:'),
      secretsMode: secrets ? (statSync(secretsFile).mode & 0o777).toString(8) : null,
      renamed: existsSync(`${envFile}.imported`),
      otherLinesKept: left !== null && left.includes('SPREADS_SMOKE_NOTE=kept') && !left.includes(IMPORTED_KEY),
    }
    check(Object.entries(r.import).every(([k, v]) => (k === 'secretsMode' ? v === '600' : v === true)), `run C: the import result is wrong: ${JSON.stringify(r.import)}`)

    const page = d.page
    const aiConfigured = () => page.evaluate(() => fetch('/api/ai/status').then((x) => x.json()).then((j) => j.configured, () => 'down'))
    r.configuredAfterImport = await aiConfigured()
    check(r.configuredAfterImport === true, `run C: the server does not see the imported key (${r.configuredAfterImport})`)

    // Spreads › Settings…, clicked in the main process as the menu would.
    const main = /** @type {NonNullable<typeof d.main>} */ (d.main)
    r.menu = await main.evaluate(`(() => {
      const item = require('electron').Menu.getApplicationMenu()?.getMenuItemById('settings')
      item?.click()
      return item ? { label: item.label, accelerator: item.accelerator ?? null } : null
    })()`)
    check(/** @type {any} */ (r.menu)?.accelerator === 'CmdOrCtrl+,', `run C: no Settings… (⌘,) item in the menu: ${JSON.stringify(r.menu)}`)
    /** @type {any} */
    let target = null
    await until(async () => {
      const list = await waitForJson(`http://127.0.0.1:${d.pagePort}/json/list`, 2000)
      target = (list ?? []).find((/** @type {any} */ t) => t.type === 'page' && /\/settings\/settings\.html$/.test(t.url))
      return !!target
    }, 15_000)
    check(!!target, 'run C: the Settings window did not open')
    r.settingsUrl = String(target.url).replace(/^file:\/\/.*\/Contents\//, 'file://<app>/Contents/')
    check(String(target.url).startsWith('file://') && String(target.url).includes('/Contents/Resources/app.asar/electron/settings/settings.html'), `run C: the Settings page is not loaded from app.asar: ${r.settingsUrl}`)
    const sp = await cdpTarget(target.webSocketDebuggerUrl)
    try {
      const js = (/** @type {string} */ code) => sp.evaluate(code)
      check(await until(async () => (await js(`document.readyState === 'complete' && document.getElementById('ai-source')?.textContent !== 'Checking…'`)) === true), 'run C: the Settings page did not finish loading (its script blocked?)')
      r.settingsPage = {
        styles: await js(`[...document.styleSheets].reduce((n, s) => n + s.cssRules.length, 0) > 0`),
        bridge: await js(`Object.keys(window.spreadsSettings ?? {}).sort()`),
        node: await js(`typeof require !== 'undefined' || typeof process !== 'undefined'`),
        network: await js(`fetch(${JSON.stringify(new URL(page.url()).origin + '/api/ai/status')}).then(() => 'allowed', () => 'blocked')`),
        source: await js(`document.getElementById('ai-source').textContent`),
        savedShown: await js(`!document.getElementById('ai-key-saved').hidden`),
      }
      const s = /** @type {any} */ (r.settingsPage)
      check(s.styles === true, 'run C: the Settings stylesheet did not load from app.asar')
      check(JSON.stringify(s.bridge) === JSON.stringify(['clear', 'get', 'makeDefault', 'set', 'test']) && s.node === false, `run C: the Settings page bridge is wrong: ${JSON.stringify(s.bridge)}`)
      check(s.network === 'blocked', 'run C: the Settings page reached the network')
      check(s.savedShown === true && /keychain/i.test(String(s.source)), `run C: Settings does not show the imported key as in the Keychain (${s.source})`)

      const keyGone = async () => (await js(`!document.getElementById('ai-key-empty').hidden`)) === true && (await aiConfigured()) === false
      const keySaved = async () => (await js(`!document.getElementById('ai-key-saved').hidden`)) === true && (await aiConfigured()) === true
      // Remove the imported key, save another fake one, remove it again; the server restarts each time.
      await js(`document.getElementById('ai-key-remove').click(); true`)
      r.removedImported = await until(keyGone)
      check(r.removedImported === true, 'run C: removing the key did not make AI unconfigured')
      await js(`document.getElementById('ai-key').value = ${JSON.stringify(SAVED_KEY)}; document.getElementById('ai-key-save').click(); true`)
      r.saved = await until(keySaved)
      check(r.saved === true, 'run C: saving a key in Settings did not reach the server')
      r.fieldCleared = await js(`document.getElementById('ai-key').value === ''`)
      const fromGet = await js(`window.spreadsSettings.get().then((x) => JSON.stringify(x))`)
      check(r.fieldCleared === true && typeof fromGet === 'string' && !fromGet.includes(SAVED_KEY), 'run C: the Settings page can read the key back')
      // The workbook page sees nothing of it.
      r.pageLeaks = await page.evaluate(async (keys) => {
        const status = await fetch('/api/ai/status').then((x) => x.text(), () => '')
        const storage = JSON.stringify({ ...localStorage }) + JSON.stringify({ ...sessionStorage }) + document.cookie
        const texts = [status, storage, document.documentElement.outerHTML, JSON.stringify(Object.keys(/** @type {any} */ (window).desktop ?? {}))]
        return { found: texts.some((t) => keys.some((k) => t.includes(k))), settingsBridge: typeof /** @type {any} */ (window).spreadsSettings !== 'undefined' }
      }, [IMPORTED_KEY, SAVED_KEY])
      check(JSON.stringify(r.pageLeaks) === JSON.stringify({ found: false, settingsBridge: false }), `run C: the workbook page can see the key or the settings bridge: ${JSON.stringify(r.pageLeaks)}`)
      await js(`document.getElementById('ai-key-remove').click(); true`)
      r.removedSaved = await until(keyGone)
      check(r.removedSaved === true, 'run C: removing the saved key did not make AI unconfigured')
      const after = existsSync(secretsFile) ? JSON.parse(readFileSync(secretsFile, 'utf8')).secrets : {}
      check(!('aiKey' in after), 'run C: secrets.json still holds the key after Remove')
    } finally {
      sp.close()
    }
    // Nothing the app printed holds a key (server output and errors are scrubbed).
    const output = d.run.output()
    r.outputLeaks = [IMPORTED_KEY, SAVED_KEY].some((k) => output.includes(k))
    check(r.outputLeaks === false, 'run C: the app printed a key')
  } finally {
    await d.close()
  }
}

// --------------------------------------------------------------------------------------------
// Run D: the data folder (a fake legacy "Spreadsheet" folder in a temporary appData)
// --------------------------------------------------------------------------------------------

async function runDataFolder() {
  const appData = join(tmp, 'appdata')
  const legacy = join(appData, 'Spreadsheet')
  mkdirSync(legacy, { recursive: true })
  writeFileSync(join(legacy, 'legacy-marker.txt'), 'the old data folder\n')
  const profile = join(tmp, 'profile-d')
  const real = (/** @type {string} */ p) => (existsSync(p) ? realpathSync(p) : p)
  const r = /** @type {Record<string, unknown>} */ ({})
  results.runD = r
  /** @param {string | undefined} override */
  const userDataOf = async (override) => {
    const d = await startDriven({ profile: override, env: { SPREADSHEET_SMOKE_APPDATA: appData }, inspect: true, label: `run D (${override ? 'override' : 'no override'})` })
    try {
      return await /** @type {NonNullable<typeof d.main>} */ (d.main).evaluate(`(() => { const { app } = require('electron'); return { appData: app.getPath('appData'), userData: app.getPath('userData') } })()`)
    } finally {
      await d.close()
    }
  }
  const withOverride = await userDataOf(profile)
  r.override = { appDataMoved: real(withOverride.appData) === real(appData), userData: real(withOverride.userData) === real(profile), legacyUntouched: !existsSync(join(legacy, 'server.json')) }
  check(Object.values(r.override).every(Boolean), `run D: --user-data-dir did not win over the legacy folder: ${JSON.stringify(withOverride)}`)
  const without = await userDataOf(undefined)
  r.noOverride = { userData: real(without.userData) === real(legacy), used: existsSync(join(legacy, 'server.json')), markerKept: existsSync(join(legacy, 'legacy-marker.txt')) }
  check(Object.values(r.noOverride).every(Boolean), `run D: without an override the legacy folder was not used: ${JSON.stringify(without)}`)
}

// --------------------------------------------------------------------------------------------
// Run E: cold start and memory
// --------------------------------------------------------------------------------------------

/** RSS in MB of every process of the app, by kind. */
function appMemory() {
  const pids = spawnSync('pgrep', ['-f', app.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')], { encoding: 'utf8' }).stdout.split('\n').filter(Boolean)
  const ps = pids.length ? spawnSync('ps', ['-o', 'rss=,command=', '-p', pids.join(',')], { encoding: 'utf8' }).stdout : ''
  /** @type {Record<string, number>} */
  const byKind = {}
  let total = 0
  for (const line of ps.split('\n').filter(Boolean)) {
    const [, rss, command] = /^\s*(\d+)\s+(.*)$/.exec(line) ?? []
    if (!rss) continue
    const type = /--type=(\S+)/.exec(command)?.[1]
    const sub = /--utility-sub-type=(\S+)/.exec(command)?.[1]
    const kind = !type ? 'main' : type === 'utility' ? (sub === 'node.mojom.NodeService' ? 'server (utility)' : `utility ${sub ?? ''}`.trim()) : type
    const mb = Number(rss) / 1024
    byKind[kind] = Math.round((byKind[kind] ?? 0) + mb)
    total += mb
  }
  return { totalMB: Math.round(total), processes: pids.length, byKind }
}

async function runPerformance() {
  const median = (/** @type {number[]} */ list) => [...list].sort((a, b) => a - b)[Math.floor(list.length / 2)]
  /** @type {number[]} */
  const cold = []
  /** @type {Array<ReturnType<typeof appMemory>>} */
  const memory = []
  for (let i = 0; i < perfRuns; i++) {
    const d = await startDriven({ profile: join(tmp, `profile-e${i}`), label: `run E #${i + 1}` })
    try {
      cold.push(d.coldStartMs)
      await sleep(5000)
      memory.push(appMemory())
    } finally {
      await d.close()
    }
  }
  results.performance = {
    coldStartMs: cold,
    coldStartMedianMs: median(cold),
    memoryTotalMB: memory.map((m) => m.totalMB),
    memoryMedianMB: median(memory.map((m) => m.totalMB)),
    memoryLast: memory[memory.length - 1],
  }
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
const run = launch([`--user-data-dir=${profile}`, `--remote-debugging-port=${port}`, '--remote-debugging-address=127.0.0.1'], DRIVEN)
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
  const second = launch([`--user-data-dir=${profile}`, saved], DRIVEN)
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

if (!fused) {
  await runSettingsAndImport()
  await runDataFolder()
  await runPerformance()
}

console.log(JSON.stringify(results, null, 2))
if (jsonOut) writeFileSync(resolve(jsonOut), `${JSON.stringify(results, null, 2)}\n`)
cleanup()
console.log('packed smoke: OK')
// Timers of the races above (sleep) would otherwise keep Node waiting.
process.exit(0)
