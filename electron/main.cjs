// @ts-check
// Desktop shell: native windows, menus, file dialogs and recent files around the same web app.
// The page is served by the app's own Node server (server/index.mjs) on 127.0.0.1, started
// here in a utility process, so the AI, market, connections and collaboration endpoints work
// exactly as in `npm run serve`. Credentials stay in that server process.
const { app, BrowserWindow, Menu, Notification, dialog, ipcMain, safeStorage, screen, session, shell } = require('electron')
const { execFile } = require('node:child_process')
const fs = require('node:fs')
const fsp = require('node:fs/promises')
const path = require('node:path')
const core = require('./core.cjs')
const backup = require('./backup.cjs')
const { startLocalServer } = require('./server.cjs')
const settingsStore = require('./settings-store.cjs')
const { createSettingsHandlers, createSettingsWindowManager } = require('./settings-window.cjs')
const polish = require('./mac-polish.cjs')
const home = require('./home.cjs')
const defaultApp = require('./default-app.cjs')
const { createHelpWindowManager } = require('./help-window.cjs')

// The app was called "Spreadsheet" until 2026-12-16. Keep using that data folder (recent files,
// backup settings, the page's own storage and autosaves) so the rename to "Spreads" loses nothing.
// A profile given with --user-data-dir (scripts/packed-smoke.mjs) wins (electron/data-folder.cjs).
// Smoke runs can move appData (and the default userData with it) to a temporary folder to check this.
if (process.env.SPREADSHEET_SMOKE && process.env.SPREADSHEET_SMOKE_APPDATA) {
  app.setPath('appData', process.env.SPREADSHEET_SMOKE_APPDATA)
  if (!app.commandLine.hasSwitch('user-data-dir')) app.setPath('userData', path.join(process.env.SPREADSHEET_SMOKE_APPDATA, 'Spreads'))
}
{
  const legacy = require('./data-folder.cjs').legacyUserData({ hasOverride: app.commandLine.hasSwitch('user-data-dir'), appData: app.getPath('appData'), exists: fs.existsSync })
  if (legacy) app.setPath('userData', legacy)
}

const DEV = process.argv.includes('--dev')
/**
 * Test runs only (scripts/desktop-smoke.mjs): '1' checks startup, 'flow' also opens, edits, saves and
 * reverts a file. 'driven' (scripts/packed-smoke.mjs): smoke-run storage and dialogs, but no
 * self-check; the script drives the app over the debugging protocol.
 */
const SMOKE = process.env.SPREADSHEET_SMOKE ?? ''
/** Smoke runs only: answers the .env.local import dialog ('import' | 'later' | 'never'); unset skips the offer. */
const SMOKE_IMPORT_ANSWER = SMOKE ? process.env.SPREADSHEET_SMOKE_IMPORT ?? '' : ''
const SMOKE_SAVE_PATH = SMOKE === 'flow' ? process.env.SPREADSHEET_SMOKE_SAVE_PATH ?? '' : ''
/** Smoke runs only: the folder home:choose-folder picks instead of showing the dialog (a temp folder). */
const SMOKE_HOME_FOLDER = SMOKE ? process.env.SPREADSHEET_SMOKE_HOME_FOLDER ?? '' : ''
const DEV_ORIGIN = 'http://localhost:5173'
const APP_NAME = 'Spreads'
const APP_ROOT = path.join(__dirname, '..')
const isMac = process.platform === 'darwin'

/** Origin the windows load (the local server, or Vite in --dev). Set once the server is up. */
let appOrigin = DEV ? DEV_ORIGIN : ''
/** @type {Awaited<ReturnType<typeof startLocalServer>> | null} */
let localServer = null

/**
 * @typedef {{
 *   win: BrowserWindow,
 *   title: string,
 *   dirty: boolean,
 *   path: string | null,
 *   known: Set<string>,
 *   pending: string[],
 *   ready: boolean,
 *   closeConfirmed: boolean,
 *   asking: boolean,
 *   saveWaiters: Map<number, (ok: boolean) => void>,
 *   backupRestore: { fence: string, base: string } | null,
 *   slot: number,
 *   welcome: boolean,
 * }} WindowState
 */
/** @type {Map<number, WindowState>} keyed by webContents id */
const windows = new Map()
/** Files asked for before the app was ready (macOS open-file, command line). */
const launchFiles = core.filesFromArgv(process.argv, process.cwd())
let quitConfirmed = false
let quitting = false
let nextSaveRequest = 1

/** The palette's command list, sent by the page (same in every window). */
/** @type {Array<{ id: string, title: string, detail: string, shortcut: string | null }>} */
let menuCommands = []
let menuCommandsKey = ''

// ---------------------------------------------------------------------------
// Recent files (userData/recent.json + the macOS recent documents list)
// ---------------------------------------------------------------------------

const recentFile = () => path.join(app.getPath('userData'), 'recent.json')
/** @type {string[]} */
let recent = []

function loadRecent() {
  try {
    recent = core.parseRecent(JSON.parse(fs.readFileSync(recentFile(), 'utf8')))
  } catch {
    recent = []
  }
}

function saveRecent() {
  try {
    fs.mkdirSync(path.dirname(recentFile()), { recursive: true })
    fs.writeFileSync(recentFile(), JSON.stringify({ files: recent }))
  } catch (error) {
    console.error('[desktop] could not store recent files:', error instanceof Error ? error.message : error)
  }
}

/** @param {string} file */
function rememberRecent(file) {
  if (!core.fileTypeOf(file)) return
  recent = core.addRecent(recent, file)
  app.addRecentDocument(file)
  saveRecent()
  scheduleMenu()
}

function clearRecent() {
  recent = []
  app.clearRecentDocuments()
  saveRecent()
  scheduleMenu()
}

// ---------------------------------------------------------------------------
// Links to web sites: always the default browser, never a window of the app. Smoke runs record
// them instead (the browser never opens during a test).
// ---------------------------------------------------------------------------

/** @type {string[]} */
const smokeExternal = []
/** @param {string} url an http(s) URL already checked by core.safeExternalUrl */
function openExternal(url) {
  if (SMOKE) {
    smokeExternal.push(url)
    return
  }
  void shell.openExternal(url)
}

// ---------------------------------------------------------------------------
// Window state (userData/window-state.json): size, position, maximised and full screen per
// window slot. The first window of a launch takes slot 0, the next one slot 1, and so on; each
// starts where that slot's window was last, clamped to the displays there are now.
// ---------------------------------------------------------------------------

const windowStateFile = () => path.join(app.getPath('userData'), 'window-state.json')
/** @type {Array<import('./mac-polish.cjs').SavedWindow | null> | null} */
let windowSlots = null

function loadWindowState() {
  if (windowSlots) return windowSlots
  try {
    windowSlots = polish.parseWindowState(JSON.parse(fs.readFileSync(windowStateFile(), 'utf8')))
  } catch {
    windowSlots = []
  }
  return windowSlots
}

function writeWindowState() {
  if (!windowSlots) return
  try {
    fs.mkdirSync(path.dirname(windowStateFile()), { recursive: true })
    fs.writeFileSync(windowStateFile(), JSON.stringify(polish.serializeWindowState(windowSlots)))
  } catch (error) {
    recordMainError(error, 'window state')
  }
}

let windowStateTimer = /** @type {NodeJS.Timeout | null} */ (null)
function scheduleWindowStateWrite() {
  if (windowStateTimer) clearTimeout(windowStateTimer)
  windowStateTimer = setTimeout(() => {
    windowStateTimer = null
    writeWindowState()
  }, 400)
}

/** Remembers a window's current state in its slot. @param {WindowState} state */
function rememberWindowState(state) {
  const win = state.win
  if (win.isDestroyed()) return
  const slots = loadWindowState()
  // Maximised and full-screen windows keep the size they return to.
  const bounds = win.isMaximized() || win.isFullScreen() ? win.getNormalBounds() : win.getBounds()
  const saved = polish.parseSavedWindow({ ...bounds, maximized: win.isMaximized(), fullScreen: win.isFullScreen() })
  if (!saved || state.slot >= polish.MAX_SLOTS) return
  while (slots.length <= state.slot) slots.push(null)
  slots[state.slot] = saved
  scheduleWindowStateWrite()
}

/** Where slot `slot`'s window starts, or null for the default placement. @param {number} slot */
function restoredWindowState(slot) {
  const saved = loadWindowState()[slot]
  if (!saved) return null
  const displays = [screen.getPrimaryDisplay(), ...screen.getAllDisplays().filter((d) => d.id !== screen.getPrimaryDisplay().id)]
  return polish.clampWindowState(saved, displays.map((d) => ({ workArea: d.workArea })))
}

// ---------------------------------------------------------------------------
// Home at start (userData/welcome.json). The page shows its Home page (src/app/home) at start
// when the shell says so: the first window of a launch, opened without files, on the first launch
// of a profile or while "Show Home at start" is on (the default). The channels keep the name of
// the first-run welcome sheet Home replaced.
// ---------------------------------------------------------------------------

const welcomeFile = () => path.join(app.getPath('userData'), 'welcome.json')
let welcomeShownThisLaunch = false
let windowsCreated = 0

function readWelcome() {
  try {
    return polish.parseWelcome(JSON.parse(fs.readFileSync(welcomeFile(), 'utf8')))
  } catch {
    return polish.parseWelcome(null)
  }
}

/** @param {import('./mac-polish.cjs').WelcomeState} state */
function writeWelcome(state) {
  try {
    fs.mkdirSync(path.dirname(welcomeFile()), { recursive: true })
    fs.writeFileSync(welcomeFile(), JSON.stringify(polish.serializeWelcome(state)))
  } catch (error) {
    recordMainError(error, 'welcome state')
  }
}

// ---------------------------------------------------------------------------
// Windows
// ---------------------------------------------------------------------------

/** @param {Electron.IpcMainEvent | Electron.IpcMainInvokeEvent} event */
function stateOf(event) {
  if (!core.isAppUrl(event.senderFrame?.url ?? '', appOrigin)) return null
  // Only the top frame of a window gets the bridge's powers.
  if (event.senderFrame !== event.sender.mainFrame) return null
  return windows.get(event.sender.id) ?? null
}

function focusedState() {
  const win = BrowserWindow.getFocusedWindow()
  return win ? windows.get(win.webContents.id) ?? null : null
}

/** @param {WindowState} state @param {string} channel @param {unknown} [payload] */
function send(state, channel, payload) {
  if (!state.win.isDestroyed()) state.win.webContents.send(channel, payload)
}

/** @param {string} action */
function sendMenu(action) {
  const state = focusedState()
  if (state) send(state, 'menu', action)
}

/** @param {{ files?: string[] }} [options] */
function createWindow(options = {}) {
  const parent = BrowserWindow.getFocusedWindow()
  const slot = polish.freeSlot([...windows.values()].map((s) => s.slot))
  const restored = restoredWindowState(slot)
  const [x, y] = restored ? [restored.x, restored.y] : parent ? parent.getPosition().map((n) => n + 24) : [undefined, undefined]
  const firstWindow = windowsCreated++ === 0
  const win = new BrowserWindow({
    width: restored?.width ?? polish.DEFAULT_SIZE.width,
    height: restored?.height ?? polish.DEFAULT_SIZE.height,
    x,
    y,
    minWidth: polish.MIN_SIZE.width,
    minHeight: polish.MIN_SIZE.height,
    title: APP_NAME,
    show: false,
    // Native full screen (View › Enter Full Screen, ⌃⌘F) in its own Space.
    fullscreenable: true,
    webPreferences: {
      preload: path.join(__dirname, 'preload.cjs'),
      contextIsolation: true,
      nodeIntegration: false,
      nodeIntegrationInWorker: false,
      sandbox: true,
      webSecurity: true,
      allowRunningInsecureContent: false,
      webviewTag: false,
      spellcheck: false,
    },
  })
  /** @type {WindowState} */
  const state = {
    win,
    title: 'Untitled',
    dirty: false,
    path: null,
    known: new Set(),
    pending: [...(options.files ?? [])],
    ready: false,
    closeConfirmed: false,
    asking: false,
    saveWaiters: new Map(),
    backupRestore: null,
    slot,
    welcome: false,
  }
  // Only the first window of a launch may show Home at start, and not when it opens a file.
  if (!welcomeShownThisLaunch) {
    const welcome = readWelcome()
    state.welcome = polish.shouldShowWelcome(welcome, { firstWindow, hasFiles: state.pending.length > 0, shownThisLaunch: welcomeShownThisLaunch })
    if (state.welcome) {
      welcomeShownThisLaunch = true
      writeWelcome({ ...welcome, seen: true })
    }
  }
  for (const file of state.pending) state.known.add(file)
  const id = win.webContents.id
  windows.set(id, state)

  // Smoke runs never take the keyboard: shown in front, the window would get whatever the user
  // types in another app meanwhile, mixed into the test's own typing (runFileFlow).
  win.once('ready-to-show', () => {
    if (restored?.maximized) win.maximize()
    if (SMOKE) win.showInactive()
    else win.show()
    if (restored?.fullScreen) win.setFullScreen(true)
  })
  for (const event of /** @type {const} */ (['resize', 'move', 'maximize', 'unmaximize', 'enter-full-screen', 'leave-full-screen'])) {
    win.on(/** @type {any} */ (event), () => rememberWindowState(state))
  }
  // The shell owns the title (document name + edited marker), not the page.
  win.on('page-title-updated', (event) => event.preventDefault())

  // Links open in the system browser (http/https only); the window never leaves the app.
  win.webContents.setWindowOpenHandler(({ url }) => {
    const external = core.safeExternalUrl(url)
    if (external) openExternal(external)
    return { action: 'deny' }
  })
  win.webContents.on('will-navigate', (event, url) => {
    if (core.isAppUrl(url, appOrigin)) return
    event.preventDefault()
    const external = core.safeExternalUrl(url)
    if (external) openExternal(external)
  })
  win.webContents.on('will-redirect', (event, url) => {
    if (!core.isAppUrl(url, appOrigin)) event.preventDefault()
  })
  win.webContents.on('will-attach-webview', (event) => event.preventDefault())
  // The page warns on unload with unsaved changes; the shell has already asked natively.
  win.webContents.on('will-prevent-unload', (event) => event.preventDefault())

  win.on('close', (event) => {
    rememberWindowState(state)
    if (state.closeConfirmed || !state.dirty) return
    event.preventDefault()
    void confirmClose(state).then((ok) => {
      if (!ok) return
      state.closeConfirmed = true
      win.close()
    })
  })
  win.on('closed', () => {
    for (const resolve of state.saveWaiters.values()) resolve(false)
    windows.delete(id)
    scheduleMenu()
  })
  win.on('focus', () => scheduleMenu())

  if (SMOKE === 'first-run' && firstWindow) runFirstRunCheck(state)
  else if (SMOKE && SMOKE !== 'first-run' && SMOKE !== 'driven' && windows.size === 1) runSmokeCheck(state)
  void win.loadURL(`${appOrigin}/`)
  return state
}

/** @param {number} ms */
const sleep = (ms) => new Promise((resolve) => setTimeout(resolve, ms))

/** Smoke runs only: the first window's bounds when it was created (restored from window-state.json). */
let smokeStartBounds = /** @type {Electron.Rectangle | null} */ (null)

/** Smoke runs only: called after each `document:state` message the page sends. */
const smokeStateListeners = new Set()

/**
 * Smoke runs only: resolves true once `test(state)` holds after a `document:state` message from
 * the page (or already holds), false after `ms`. The page reports its dirty flag and path
 * from a React effect, so the shell learns about an edit, save or reload a little later.
 * @param {WindowState} state @param {(state: WindowState) => boolean} test @param {number} ms
 * @returns {Promise<boolean>}
 */
function waitForDocumentState(state, test, ms) {
  if (test(state)) return Promise.resolve(true)
  return new Promise((resolve) => {
    const done = (/** @type {boolean} */ ok) => {
      clearTimeout(timer)
      smokeStateListeners.delete(check)
      resolve(ok)
    }
    const check = () => { if (test(state)) done(true) }
    const timer = setTimeout(() => done(false), ms)
    smokeStateListeners.add(check)
  })
}

/**
 * The file round trip of `desktop:smoke` with a file on the command line: it was opened and
 * remembered, typing marks the window edited, Save (as the close sheet asks for it) writes a
 * .sheet file, Revert to Saved reloads it. Each step waits for the shell to hear the page's
 * new document state (edited, saved, reloaded) instead of a fixed delay.
 * @param {WindowState} state
 */
async function runFileFlow(state) {
  const wc = state.win.webContents
  const steps = /** @type {Record<string, unknown>} */ ({ opened: state.title, recent: recent[0] ?? null })
  // The keys below are sent straight to the page, so the window need not (and, shown inactive,
  // does not) have the OS keyboard focus: real keystrokes from the user's other apps never reach
  // it. Typing reaches Univer's cell editor only while the page has focus, though, so let the
  // page behave as focused while its window is not, as Playwright does for its pages. Without
  // it a click left focus on the grid canvas and every key was lost.
  try {
    wc.debugger.attach('1.3')
    await wc.debugger.sendCommand('Emulation.setFocusEmulationEnabled', { enabled: true })
  } catch (error) {
    steps.focusEmulation = String(error)
  }
  // The page has handled the click (a mouseup reached it, then a frame was drawn) and focus is
  // back in Univer's cell editor: a mousedown on the grid canvas moves focus to the canvas and
  // Univer hands it back to its editor afterwards, so keys sent in between would be lost.
  const armClick = () => wc.executeJavaScript(`window.__smokeClicked = false; window.addEventListener('mouseup', () => requestAnimationFrame(() => requestAnimationFrame(() => { window.__smokeClicked = true })), { once: true, capture: true }); document.hasFocus()`).catch(() => false)
  const readyToType = () => wc.executeJavaScript(`document.hasFocus() && window.__smokeClicked === true && !!document.activeElement?.closest('[data-u-comp="editor"]')`).catch(() => false)
  /** Polls the page (every 50 ms, up to 10 s) until `check` resolves true. @param {() => Promise<boolean>} check */
  const until = async (check) => {
    const end = Date.now() + 10_000
    while (!(await check()) && Date.now() < end) await sleep(50)
  }
  /**
   * Clicks a cell once the page has focus (the emulation above applies asynchronously; keys sent
   * to an unfocused page are dropped), waits until the page has handled the click and the cell
   * editor holds the focus, then types. @param {string} text
   */
  const type = async (text) => {
    await until(armClick)
    const bounds = state.win.getContentBounds()
    for (const type of /** @type {const} */ (['mouseDown', 'mouseUp'])) wc.sendInputEvent({ type, x: Math.round(bounds.width * 0.4), y: Math.round(bounds.height * 0.55), button: 'left', clickCount: 1 })
    await until(readyToType)
    for (const ch of text) {
      wc.sendInputEvent({ type: 'keyDown', keyCode: ch })
      wc.sendInputEvent({ type: 'char', keyCode: ch })
      wc.sendInputEvent({ type: 'keyUp', keyCode: ch })
      await sleep(30)
    }
    wc.sendInputEvent({ type: 'keyDown', keyCode: 'Enter' })
    wc.sendInputEvent({ type: 'keyUp', keyCode: 'Enter' })
    await waitForDocumentState(state, (s) => s.dirty, 15_000)
  }
  await type('42')
  steps.dirtyAfterEdit = state.dirty
  steps.saved = await requestSave(state)
  await waitForDocumentState(state, (s) => !s.dirty && s.path === SMOKE_SAVE_PATH, 15_000)
  steps.afterSave = { dirty: state.dirty, path: state.path, title: state.title, recent: recent[0] ?? null, size: SMOKE_SAVE_PATH && fs.existsSync(SMOKE_SAVE_PATH) ? fs.statSync(SMOKE_SAVE_PATH).size : 0 }
  await type('7')
  steps.dirtyBeforeRevert = state.dirty
  send(state, 'menu', 'revert')
  // The page re-reads the saved file and loads it as a new workbook, which starts clean.
  await waitForDocumentState(state, (s) => !s.dirty, 15_000)
  steps.afterRevert = { dirty: state.dirty, path: state.path }
  return steps
}

/** A key that is obviously not real, for the Settings round trip of smoke runs. */
const SMOKE_FAKE_KEY = 'test-key-not-real-0123456789abcdef'

/**
 * The Settings round trip of `desktop:smoke` (fake safeStorage, throwaway profile): ⌘, opens
 * Settings, a fake AI key is saved through the page and its preload, the server restarts and
 * reports AI as configured, the workbook page can read none of it, then the key is removed.
 * @param {WindowState} state
 */
async function runSettingsFlow(state) {
  const page = state.win.webContents
  const steps = /** @type {Record<string, unknown>} */ ({})
  const pageJs = (/** @type {string} */ code) => page.executeJavaScript(code).catch((error) => `error: ${String(error)}`)
  const aiConfigured = () => pageJs(`fetch('/api/ai/status').then((r) => r.json()).then((j) => j.configured, () => 'down')`)
  /** Polls `check` every 100 ms for up to `ms`. @param {() => Promise<boolean>} check @param {number} ms */
  const until = async (check, ms = 20_000) => {
    const end = Date.now() + ms
    while (Date.now() < end) {
      if (await check()) return true
      await sleep(100)
    }
    return false
  }
  steps.configuredBefore = await aiConfigured()
  await pageJs(`window.__smokeRestarts = 0; window.addEventListener('sa:server-restarted', () => { window.__smokeRestarts++ }); true`)

  const item = Menu.getApplicationMenu()?.getMenuItemById('settings')
  steps.menu = item ? { label: item.label, accelerator: item.accelerator } : null
  item?.click()
  const win = settingsWindow.window()
  if (!win) return { ...steps, error: 'the Settings window did not open' }
  const sw = win.webContents
  if (sw.isLoading()) await new Promise((resolve) => sw.once('did-finish-load', resolve))
  const js = (/** @type {string} */ code) => sw.executeJavaScript(code).catch((error) => `error: ${String(error)}`)
  await until(async () => (await js(`document.getElementById('ai-source').textContent !== 'Checking…'`)) === true)
  const prefs = sw.getLastWebPreferences()
  steps.window = {
    url: sw.getURL().startsWith('file:') ? 'file' : sw.getURL(),
    prefs: { contextIsolation: prefs?.contextIsolation, nodeIntegration: prefs?.nodeIntegration, sandbox: prefs?.sandbox },
    bridge: await js(`Object.keys(window.spreadsSettings ?? {}).sort()`),
    node: await js(`typeof require !== 'undefined' || typeof process !== 'undefined'`),
    csp: await js(`document.querySelector('meta[http-equiv="Content-Security-Policy"]')?.content ?? null`),
    network: await js(`fetch('http://127.0.0.1:${new URL(appOrigin).port}/api/ai/status').then(() => 'allowed', () => 'blocked')`),
    source: await js(`document.getElementById('ai-source').textContent`),
  }
  // The workbook page cannot call the settings channels: the handlers refuse its frame outright.
  steps.workbookRefused = await settingsHandlers['settings:get']({ sender: page, senderFrame: page.mainFrame })

  await js(`document.getElementById('ai-key').value = ${JSON.stringify(SMOKE_FAKE_KEY)}; document.getElementById('ai-key-save').click(); true`)
  steps.savedShown = await until(async () => (await js(`!document.getElementById('ai-key-saved').hidden`)) === true)
  steps.fieldCleared = await js(`document.getElementById('ai-key').value === ''`)
  steps.configuredAfterSave = (await until(async () => (await aiConfigured()) === true)) ? true : await aiConfigured()
  steps.pageRestarts = await pageJs('window.__smokeRestarts')
  const secretsFile = path.join(app.getPath('userData'), 'secrets.json')
  const raw = fs.existsSync(secretsFile) ? fs.readFileSync(secretsFile, 'utf8') : ''
  steps.secretsFile = { exists: raw !== '', plain: raw.includes(SMOKE_FAKE_KEY), mode: raw ? (fs.statSync(secretsFile).mode & 0o777).toString(8) : null }
  const fromGet = await js(`window.spreadsSettings.get().then((s) => JSON.stringify(s))`)
  steps.getLeaks = typeof fromGet !== 'string' || fromGet.includes(SMOKE_FAKE_KEY)
  steps.getSource = await js(`window.spreadsSettings.get().then((s) => s.ai.source)`)
  // Nowhere the workbook page can look holds the key.
  steps.pageLeaks = await pageJs(`(async () => {
    const key = ${JSON.stringify(SMOKE_FAKE_KEY)}
    const status = await fetch('/api/ai/status').then((r) => r.text(), () => '')
    const storage = JSON.stringify({ ...localStorage }) + JSON.stringify({ ...sessionStorage }) + document.cookie
    return [status, storage, document.documentElement.outerHTML, JSON.stringify(Object.keys(window.desktop ?? {}))].some((text) => text.includes(key))
  })()`)
  steps.pageBridge = await pageJs(`Object.keys(window.desktop ?? {}).filter((k) => /setting|secret|key|keychain/i.test(k))`)

  await js(`document.getElementById('ai-key-remove').click(); true`)
  steps.removedShown = await until(async () => (await js(`!document.getElementById('ai-key-empty').hidden`)) === true)
  await until(async () => (await aiConfigured()) === steps.configuredBefore)
  steps.configuredAfterRemove = await aiConfigured()
  steps.secretsAfterRemove = fs.existsSync(secretsFile) ? JSON.parse(fs.readFileSync(secretsFile, 'utf8')).secrets : null
  win.close()
  return steps
}

/**
 * `npm run desktop:smoke` (scripts/desktop-smoke.mjs): once the page is up, prints what it
 * sees (bridge functions, grid, menu) as one JSON line and quits. Only with SPREADSHEET_SMOKE=1.
 * @param {WindowState} state
 */
function runSmokeCheck(state) {
  smokeStartBounds = state.win.getBounds()
  const errors = /** @type {string[]} */ ([])
  state.win.webContents.on('console-message', (event) => {
    if (event.level === 'error') errors.push(String(event.message).slice(0, 300))
  })
  state.win.webContents.once('did-finish-load', () => {
    setTimeout(async () => {
      const page = await state.win.webContents.executeJavaScript(`(async () => ({
        aiStatus: await fetch('/api/ai/status').then((r) => r.status, (e) => String(e)),
        remoteFetch: await fetch('https://example.com/').then(() => 'allowed', () => 'blocked'),
        url: location.href,
        bridge: typeof window.desktop === 'object' ? Object.keys(window.desktop).sort() : null,
        node: typeof require !== 'undefined' || typeof process !== 'undefined',
        grid: !!document.querySelector('.app-grid canvas'),
        title: document.title,
      }))()`).catch((error) => ({ error: String(error) }))
      /** @param {Electron.MenuItem[]} items @returns {unknown[]} */
      const tree = (items) => items.filter((i) => i.type !== 'separator').map((i) => (i.submenu ? { [i.label]: tree(i.submenu.items) } : `${i.label}${i.accelerator ? ` [${i.accelerator}]` : ''}`))
      const menu = process.env.SPREADSHEET_SMOKE_MENU === '1' ? tree(Menu.getApplicationMenu()?.items ?? []) : Menu.getApplicationMenu()?.items.map((item) => `${item.label}:${item.submenu?.items.length ?? 0}`)
      const prefs = state.win.webContents.getLastWebPreferences()
      const homeShown = await state.win.webContents.executeJavaScript(`!!document.querySelector('[data-testid="home"]')`).catch((error) => String(error))
      const flow = SMOKE === 'flow' ? await runFileFlow(state).catch((error) => ({ error: String(error) })) : undefined
      const settingsFlow = SMOKE === 'flow' ? await runSettingsFlow(state).catch((error) => ({ error: String(error) })) : undefined
      // The web app's service worker registers when the page is idle (at most 5 s after the grid); the desktop app must skip it.
      await new Promise((resolve) => setTimeout(resolve, 6000))
      const serviceWorkers = await state.win.webContents.executeJavaScript('navigator.serviceWorker ? navigator.serviceWorker.getRegistrations().then((list) => list.length) : 0').catch((error) => String(error))
      console.log(`SMOKE ${JSON.stringify({ homeShown, startBounds: smokeStartBounds, page, menu, windowTitle: state.win.getTitle(), origin: appOrigin, prefs: { contextIsolation: prefs?.contextIsolation, nodeIntegration: prefs?.nodeIntegration, sandbox: prefs?.sandbox }, flow, settingsFlow, serviceWorkers, errors })}`)
      state.closeConfirmed = true
      quitConfirmed = true
      app.quit()
    }, 6000)
  })
}

/**
 * `desktop:smoke`, first launch of a fresh profile (SPREADSHEET_SMOKE=first-run, no file): Home
 * shows at start (focus on New), its buttons reach the shell, a temporary Spreads folder lists its
 * workbook and opens it (paths it was not shown are refused), the Dock menu,
 * About options, Help menu, help and licence pages, links going to the (stubbed) default browser,
 * the window state written for the next launch, and closing the last window keeping the app
 * running until a Dock click (activate) opens a new one. Prints `SMOKE_FIRST_RUN {...}` and quits.
 * @param {WindowState} state
 */
function runFirstRunCheck(state) {
  const wc = state.win.webContents
  const errors = /** @type {string[]} */ ([])
  wc.on('console-message', (event) => {
    if (event.level === 'error') errors.push(String(event.message).slice(0, 300))
  })
  const js = (/** @type {string} */ code) => wc.executeJavaScript(code).catch((error) => `error: ${String(error)}`)
  /** @param {() => Promise<unknown> | unknown} check @param {number} [ms] */
  const until = async (check, ms = 30_000) => {
    const end = Date.now() + ms
    while (Date.now() < end) {
      if (await check()) return true
      await sleep(100)
    }
    return false
  }
  const report = /** @type {Record<string, unknown>} */ ({})
  wc.once('did-finish-load', async () => {
    try {
      // Home at start (it replaced the welcome sheet): focus on New, its start actions, the box on by default.
      report.homeShown = await until(async () => (await js(`!!document.querySelector('[data-testid="home"]')`)) === true)
      const homeFocus = await js(`document.activeElement?.closest('.hm-tile')?.querySelector('.hm-tile__name')?.textContent ?? null`)
      // The switches and the default-app link are in Home's Settings panel: open it from the rail.
      await js(`[...document.querySelectorAll('[data-testid="home"] .hm-rail__item')].find((b) => /Settings/.test(b.textContent)).click(); true`)
      await until(async () => (await js(`!!document.querySelector('[data-testid="home"] .hm-keys')`)) === true, 10_000)
      report.home = {
        focus: homeFocus,
        actions: await js(`[...document.querySelectorAll('[data-testid="home"] .hm-rail__item')].map((e) => e.textContent.trim())`),
        templates: await js(`document.querySelectorAll('[data-testid="home"] .hm-tile').length - 1`),
        checkbox: await js(`[...document.querySelectorAll('[data-testid="home"] .hm-check')].find((l) => /Show Home at start/.test(l.textContent))?.querySelector('input')?.checked ?? null`),
        file: JSON.parse(fs.readFileSync(welcomeFile(), 'utf8')),
      }
      // "Make Spreads the default app for .sheet files": in smoke runs the shell records what it would run.
      await js(`[...document.querySelectorAll('[data-testid="home"] button')].find((b) => /default app/.test(b.textContent)).click(); true`)
      await until(() => smokeDefaultApp !== null, 10_000)
      report.defaultApp = smokeDefaultApp
      report.defaultAppShown = await js(`document.querySelector('[data-testid="home"] .hm-default [role=status]')?.textContent ?? null`)
      // The panel's "Open Settings…" opens Spreads › Settings….
      await js(`[...document.querySelectorAll('[data-testid="home"] .hm-keys button')].find((b) => /Open Settings/.test(b.textContent)).click(); true`)
      report.settingsOpened = await until(() => !!settingsWindow.window(), 10_000)
      settingsWindow.window()?.close()

      // The Spreads folder: "Choose folder…" (a temp folder in smoke runs) lists its workbook; the page
      // cannot open a file it was not shown; Show in Finder (recorded) and opening from Home work.
      if (SMOKE_HOME_FOLDER) {
        await js(`[...document.querySelectorAll('[data-testid="home"] button')].find((b) => b.textContent.trim() === 'Choose folder…').click(); true`)
        await until(async () => (await js(`document.querySelectorAll('[data-testid="home"] .hm-row__open').length`)) > 0, 15_000)
        report.homeListed = await js(`[...document.querySelectorAll('[data-testid="home"] .hm-row__name')].map((e) => e.firstChild?.textContent)`)
        report.homeFolderShown = await js(`document.querySelector('[data-testid="home"] .hm-folder__name')?.textContent ?? null`)
        const outside = path.join(path.dirname(SMOKE_HOME_FOLDER), 'outside.sheet')
        report.homeRefused = {
          open: await js(`window.desktop.home.open({ path: ${JSON.stringify(outside)} }).then((r) => r, (e) => 'error: ' + e)`),
          dotdot: await js(`window.desktop.home.open({ path: ${JSON.stringify(`${SMOKE_HOME_FOLDER}/../outside.sheet`)} }).then((r) => r, (e) => 'error: ' + e)`),
          reveal: await js(`window.desktop.home.reveal({ path: ${JSON.stringify(outside)} })`),
          forget: await js(`window.desktop.home.forget({ path: ${JSON.stringify(outside)} })`),
        }
        await js(`document.querySelector('[data-testid="home"] .hm-row__tools button[aria-label^="Show "]')?.click(); true`)
        await until(() => smokeRevealed.length > 0, 5000)
        report.homeRevealed = smokeRevealed.map((f) => path.basename(f))
        await js(`document.querySelector('[data-testid="home"] .hm-row__open').click(); true`)
        report.homeOpened = await waitForDocumentState(state, (s) => s.title === 'Home smoke', 15_000)
        report.homeWindowTitle = state.win.getTitle()
        report.homeDocumentPath = state.path ? path.basename(state.path) : null
        report.homeRecent = recent[0] ? path.basename(recent[0]) : null
        report.homeClosed = await until(async () => (await js(`!document.querySelector('[data-testid="home"]')`)) === true, 5000)
      } else {
        await js(`[...document.querySelectorAll('[data-testid="home"] button')].find((b) => b.textContent === 'Back to workbook').click(); true`)
        report.homeClosed = await until(async () => (await js(`!document.querySelector('[data-testid="home"]')`)) === true, 5000)
      }

      // Help › Keyboard Shortcuts opens the page's own list.
      send(state, 'menu', 'shortcuts')
      report.shortcuts = await until(async () => (await js(`[...document.querySelectorAll('[role=dialog]')].some((d) => /Keyboard Shortcuts/i.test(d.textContent ?? ''))`)) === true, 10_000)
      await js(`document.body.dispatchEvent(new KeyboardEvent('keydown', { key: 'Escape', bubbles: true })); true`)

      // Menus and About.
      /** @param {Electron.Menu | null | undefined} menu */
      const labels = (menu) => (menu?.items ?? []).filter((i) => i.type !== 'separator').map((i) => i.label)
      report.dockMenu = isMac ? labels(app.dock?.getMenu()) : null
      const appMenu = Menu.getApplicationMenu()
      report.helpMenu = labels(appMenu?.items.find((i) => i.label === 'Help')?.submenu)
      report.fullScreenItem = (() => {
        const view = appMenu?.items.find((i) => i.label === 'View')?.submenu?.items.find((i) => i.role === 'togglefullscreen')
        return view ? { role: view.role, accelerator: view.accelerator ?? null, fullScreenable: state.win.isFullScreenable() } : null
      })()
      report.about = aboutOptions()

      // Help › Spreads Help: a local page; its links to web sites go to the default browser (stubbed).
      appMenu?.getMenuItemById('help-page')?.click()
      const hw = helpWindow.window()
      if (hw) {
        if (hw.webContents.isLoading()) await new Promise((resolve) => hw.webContents.once('did-finish-load', resolve))
        const hjs = (/** @type {string} */ code) => hw.webContents.executeJavaScript(code).catch((error) => `error: ${String(error)}`)
        report.help = {
          url: hw.webContents.getURL().replace(/^.*\/electron\//, 'electron/'),
          title: await hjs('document.title'),
          prefs: (() => { const p = hw.webContents.getLastWebPreferences(); return { contextIsolation: p?.contextIsolation, nodeIntegration: p?.nodeIntegration, sandbox: p?.sandbox, preload: p?.preload ?? null } })(),
          network: await hjs(`fetch('https://example.com/').then(() => 'allowed', () => 'blocked')`),
        }
        await hjs(`document.querySelector('a[href="https://univer.ai/"]').click(); true`)
        await sleep(300)
        report.helpAfterExternal = hw.webContents.getURL().replace(/^.*\/electron\//, 'electron/')
        await hjs(`document.querySelector('a[href="licenses.html"]').click(); true`)
        await until(() => hw.webContents.getURL().endsWith('/licenses.html') && !hw.webContents.isLoading(), 5000)
        report.licenses = { url: hw.webContents.getURL().replace(/^.*\/electron\//, 'electron/'), rows: await hjs(`document.querySelectorAll('tbody tr').length`) }
        hw.close()
      }

      // Links in a workbook window: window.open and a navigation both go to the default browser.
      const before = wc.getURL()
      await js(`window.open('https://example.com/from-window-open'); true`)
      await js(`location.href = 'https://example.org/from-navigation'; true`)
      await sleep(500)
      report.external = [...smokeExternal]
      report.stayedOnApp = wc.getURL() === before

      // Window state: a known size and place, written for the next launch.
      const area = screen.getPrimaryDisplay().workArea
      const bounds = { x: area.x + 40, y: area.y + 30, width: 1000, height: 700 }
      state.win.setBounds(bounds)
      report.boundsSet = state.win.getBounds()
      await sleep(700)
      report.windowStateFile = JSON.parse(fs.readFileSync(windowStateFile(), 'utf8'))

      // macOS: closing the last window keeps the app (and its Dock icon); a Dock click opens one.
      state.closeConfirmed = true
      state.win.close()
      await until(() => windows.size === 0, 5000)
      await sleep(500)
      report.afterLastClose = { windows: windows.size, quitting, platform: process.platform }
      app.emit('activate', { preventDefault: () => undefined }, false)
      const reopened = [...windows.values()][0]
      report.afterActivate = { windows: windows.size, welcome: reopened?.welcome ?? null, bounds: reopened?.win.getBounds() ?? null }
      // Moved just before quitting: the quit itself writes it (will-quit), not the delayed write.
      if (reopened) {
        reopened.win.setBounds({ ...bounds, x: bounds.x + 60, y: bounds.y + 20 })
        report.finalBounds = reopened.win.getBounds()
      }
    } catch (error) {
      report.error = String(error)
    }
    report.errors = errors
    console.log(`SMOKE_FIRST_RUN ${JSON.stringify(report)}`)
    for (const s of windows.values()) s.closeConfirmed = true
    quitConfirmed = true
    app.quit()
  })
}

/** Asks the page to save; resolves with whether it did (it may show a Save dialog). @param {WindowState} state */
function requestSave(state) {
  return new Promise((resolve) => {
    const requestId = nextSaveRequest++
    state.saveWaiters.set(requestId, resolve)
    send(state, 'document:save-request', requestId)
  })
}

/**
 * The native "Save changes?" sheet. True when the window may close.
 * @param {WindowState} state
 * @returns {Promise<boolean>}
 */
async function confirmClose(state) {
  if (!state.dirty || state.closeConfirmed) return true
  if (state.asking) return false
  state.asking = true
  try {
    if (state.win.isMinimized()) state.win.restore()
    state.win.focus()
    const { response } = await dialog.showMessageBox(state.win, {
      type: 'warning',
      buttons: ['Save', "Don't Save", 'Cancel'],
      defaultId: 0,
      cancelId: 2,
      message: `Do you want to save the changes you made to “${state.title}”?`,
      detail: "Your changes will be lost if you don't save them.",
    })
    if (response === 2) return false
    if (response === 1) return true
    return await requestSave(state)
  } finally {
    state.asking = false
  }
}

// ---------------------------------------------------------------------------
// Opening files (dialog, recent menu, Finder, command line, second instance)
// ---------------------------------------------------------------------------

/** @param {string} file */
async function readForPage(file) {
  const stat = await fsp.stat(file)
  if (!stat.isFile()) throw new Error('Not a file.')
  if (stat.size > core.MAX_FILE_BYTES) throw new Error('The file is too large.')
  return { path: file, name: path.basename(file), data: await fsp.readFile(file) }
}

/** @param {WindowState} state */
async function flushPending(state) {
  if (!state.ready) return
  const files = state.pending.splice(0)
  for (const file of files) {
    try {
      send(state, 'file:opened', await readForPage(file))
    } catch (error) {
      void dialog.showMessageBox(state.win, { type: 'error', message: `“${path.basename(file)}” could not be opened.`, detail: error instanceof Error ? error.message : String(error) })
    }
  }
}

/** @param {string} file */
function openPath(file) {
  const resolved = path.resolve(file)
  if (!core.fileTypeOf(resolved) || !fs.existsSync(resolved)) {
    void dialog.showMessageBox({ type: 'error', message: `“${path.basename(resolved)}” could not be opened.`, detail: fs.existsSync(resolved) ? 'This app does not open files of this type.' : 'The file no longer exists.' })
    if (recent.includes(resolved)) {
      recent = recent.filter((f) => f !== resolved)
      saveRecent()
      scheduleMenu()
    }
    return
  }
  rememberRecent(resolved)
  const focused = BrowserWindow.getFocusedWindow()
  const route = core.routeOpen(resolved, [...windows.entries()].map(([id, s]) => ({
    id,
    path: s.path,
    pristine: !s.path && !s.dirty && s.title === 'Untitled' && s.pending.length === 0,
    focused: focused?.webContents.id === id,
  })))
  if (route.action === 'new-window') {
    createWindow({ files: [resolved] })
    return
  }
  const state = windows.get(route.id)
  if (!state) return
  if (state.win.isMinimized()) state.win.restore()
  state.win.focus()
  if (route.action === 'focus') return
  state.known.add(resolved)
  state.pending.push(resolved)
  void flushPending(state)
}

async function showOpenDialog() {
  const parent = BrowserWindow.getFocusedWindow()
  const options = /** @type {Electron.OpenDialogOptions} */ ({
    properties: ['openFile', 'multiSelections'],
    filters: [{ name: 'Spreadsheets', extensions: core.OPEN_EXTENSIONS }],
  })
  const result = parent ? await dialog.showOpenDialog(parent, options) : await dialog.showOpenDialog(options)
  if (result.canceled) return
  for (const file of result.filePaths) openPath(file)
}

async function revertToSaved() {
  const state = focusedState()
  if (!state?.path) return
  const { response } = await dialog.showMessageBox(state.win, {
    type: 'warning',
    buttons: ['Revert', 'Cancel'],
    defaultId: 1,
    cancelId: 1,
    message: `Revert “${state.title}” to the last saved version?`,
    detail: 'Your current changes will be lost. They stay in Version History until it is thinned.',
  })
  if (response === 0) send(state, 'menu', 'revert')
}

// ---------------------------------------------------------------------------
// Menu bar
// ---------------------------------------------------------------------------

/** Items the shell places itself; the palette's copies are not repeated. */
const SHELL_HANDLED = new Set(['app:New workbook', 'app:Open…', 'app:Save', 'app:Save As…', 'app:Print…', 'app:Install app', 'app:Keyboard Shortcuts'])

/**
 * @param {import('./core.cjs').MenuNode[]} nodes
 * @returns {Electron.MenuItemConstructorOptions[]}
 */
function toTemplate(nodes) {
  return nodes.map((node) => {
    if (node.submenu) return { label: node.label, submenu: toTemplate(node.submenu) }
    const id = node.id ?? ''
    /** @type {Electron.MenuItemConstructorOptions} */
    const item = { label: node.label, click: () => { const s = focusedState(); if (s) send(s, 'menu:command', id) } }
    // Shown but not registered: the key still goes to the page, which handles it as on the web.
    if (node.accelerator) Object.assign(item, { accelerator: node.accelerator, registerAccelerator: false })
    return item
  })
}

/** @param {Electron.MenuItemConstructorOptions[]} items */
const withSeparator = (items) => (items.length ? [{ type: /** @type {const} */ ('separator') }, ...items] : [])

let menuTimer = /** @type {NodeJS.Timeout | null} */ (null)
function scheduleMenu() {
  if (menuTimer) return
  menuTimer = setTimeout(() => {
    menuTimer = null
    buildMenu()
  }, 30)
}

function buildMenu() {
  const menus = core.buildCommandMenus(menuCommands.filter((c) => !SHELL_HANDLED.has(c.id)))
  const focused = focusedState()
  const fileExtras = menus.file.filter((n) => !n.label.startsWith('Export'))
  const exports = menus.file.filter((n) => n.label.startsWith('Export'))
  // The ribbon's View tab has its own Appearance menu; the palette's copies are left out.
  const viewItems = menus.view.filter((n) => !n.label.startsWith('Appearance:'))

  /** @type {Electron.MenuItemConstructorOptions[]} */
  const template = [
    ...(isMac
      ? [{
          label: APP_NAME,
          submenu: /** @type {Electron.MenuItemConstructorOptions[]} */ ([
            { id: 'about', role: 'about' },
            { type: 'separator' },
            { id: 'settings', label: 'Settings…', accelerator: 'CmdOrCtrl+,', click: () => openSettings() },
            { type: 'separator' },
            { role: 'services' },
            { type: 'separator' },
            { role: 'hide' },
            { role: 'hideOthers' },
            { role: 'unhide' },
            { type: 'separator' },
            { role: 'quit' },
          ]),
        }]
      : []),
    {
      label: 'File',
      submenu: [
        { label: 'New', accelerator: 'CmdOrCtrl+N', click: () => createWindow() },
        { label: 'Home', accelerator: 'CmdOrCtrl+Shift+H', enabled: !!focused, click: () => sendMenu('home') },
        { label: 'Open…', accelerator: 'CmdOrCtrl+O', click: () => void showOpenDialog() },
        {
          label: 'Open Recent',
          submenu: [
            ...recent.map((file) => ({ label: path.basename(file), sublabel: path.dirname(file), click: () => openPath(file) })),
            ...(recent.length ? [{ type: /** @type {const} */ ('separator') }] : []),
            { label: 'Clear Menu', enabled: recent.length > 0, click: clearRecent },
          ],
        },
        { type: 'separator' },
        { label: 'Close Window', accelerator: 'CmdOrCtrl+W', role: 'close' },
        { label: 'Save', accelerator: 'CmdOrCtrl+S', enabled: !!focused, click: () => sendMenu('save') },
        { label: 'Save As…', accelerator: 'CmdOrCtrl+Shift+S', enabled: !!focused, click: () => sendMenu('save-as') },
        { label: 'Rename…', enabled: !!focused, click: () => sendMenu('rename') },
        { label: 'Revert to Saved', enabled: !!focused?.path && focused.dirty, click: () => void revertToSaved() },
        ...withSeparator(toTemplate(fileExtras)),
        ...(exports.length ? [{ type: /** @type {const} */ ('separator') }, { label: 'Export', submenu: toTemplate(exports) }] : []),
        { type: 'separator' },
        { label: 'Print…', accelerator: 'CmdOrCtrl+P', enabled: !!focused, click: () => sendMenu('print') },
        ...(isMac ? [] : [{ type: /** @type {const} */ ('separator') }, { role: /** @type {const} */ ('quit') }]),
      ],
    },
    {
      label: 'Edit',
      submenu: [
        // Undo and redo go to the spreadsheet's own history rather than the browser's text-field history.
        { label: 'Undo', accelerator: 'CmdOrCtrl+Z', click: () => sendMenu('undo') },
        { label: 'Redo', accelerator: isMac ? 'Cmd+Shift+Z' : 'Ctrl+Y', click: () => sendMenu('redo') },
        { type: 'separator' },
        { role: 'cut' },
        { role: 'copy' },
        { role: 'paste' },
        { role: 'selectAll' },
        ...withSeparator(toTemplate(menus.edit)),
        ...(isMac ? [] : [{ type: /** @type {const} */ ('separator') }, { id: 'settings', label: 'Settings…', accelerator: 'CmdOrCtrl+,', click: () => openSettings() }]),
      ],
    },
    {
      label: 'View',
      submenu: [
        { label: 'Command Palette…', accelerator: 'CmdOrCtrl+Shift+P', registerAccelerator: false, click: () => sendMenu('palette') },
        ...withSeparator(toTemplate(viewItems)),
        { type: 'separator' },
        { role: 'resetZoom' },
        { role: 'zoomIn' },
        { role: 'zoomOut' },
        { type: 'separator' },
        { role: 'togglefullscreen' },
        ...(DEV ? [{ type: /** @type {const} */ ('separator') }, { role: /** @type {const} */ ('reload') }, { role: /** @type {const} */ ('toggleDevTools') }] : []),
      ],
    },
    { label: 'Insert', submenu: menus.insert.length ? toTemplate(menus.insert) : [{ label: 'Loading…', enabled: false }] },
    { label: 'Format', submenu: menus.format.length ? toTemplate(menus.format) : [{ label: 'Loading…', enabled: false }] },
    { label: 'Data', submenu: menus.data.length ? toTemplate(menus.data) : [{ label: 'Loading…', enabled: false }] },
    {
      label: 'Window',
      role: 'window',
      submenu: [
        { role: 'minimize' },
        { role: 'zoom' },
        { type: 'separator' },
        { label: 'New Window', click: () => createWindow() },
        ...(isMac ? [{ type: /** @type {const} */ ('separator') }, { role: /** @type {const} */ ('front') }] : []),
      ],
    },
    {
      label: 'Help',
      role: 'help',
      submenu: [
        { id: 'help-page', label: `${APP_NAME} Help`, click: () => openHelp('help') },
        // Shown even before the page has sent its commands; the page opens its own shortcuts list.
        { id: 'keyboard-shortcuts', label: 'Keyboard Shortcuts', enabled: !!focused, click: () => sendMenu('shortcuts') },
        ...withSeparator(toTemplate(menus.help.filter((node) => node.label !== 'Keyboard Shortcuts'))),
        { type: 'separator' },
        { id: 'licenses', label: 'Open-Source Licences…', click: () => openHelp('licenses') },
        { label: `About ${APP_NAME}`, click: showAbout },
      ],
    },
  ]
  Menu.setApplicationMenu(Menu.buildFromTemplate(template))
  buildDockMenu()
}

/** The Dock icon's menu (macOS): New Window and the recent files. */
function buildDockMenu() {
  if (!isMac || !app.dock) return
  app.dock.setMenu(Menu.buildFromTemplate(polish.dockMenuTemplate(recent, { newWindow: () => createWindow(), open: (file) => openPath(file) })))
}

const helpWindow = createHelpWindowManager({ dev: DEV, show: !SMOKE, openExternal })
/** @param {'help' | 'licenses'} page */
function openHelp(page) {
  helpWindow.open(page)
}

/** The build's commit (build-info.json written at pack time, else "dev"), read once. */
let buildInfo = /** @type {{ commit: string, builtAt: string | null } | null} */ (null)
function readBuildInfo() {
  if (buildInfo) return buildInfo
  let raw
  for (const file of polish.buildInfoCandidates(APP_ROOT)) {
    try {
      raw = JSON.parse(fs.readFileSync(file, 'utf8'))
      break
    } catch {
      // not there: try the next
    }
  }
  buildInfo = polish.parseBuildInfo(raw, process.env.SPREADS_BUILD_COMMIT)
  return buildInfo
}

function aboutOptions() {
  const info = readBuildInfo()
  return polish.aboutPanelOptions({ name: APP_NAME, version: app.getVersion(), commit: info.commit, builtAt: info.builtAt, versions: { electron: process.versions.electron, chrome: process.versions.chrome, node: process.versions.node } })
}

function showAbout() {
  const parent = BrowserWindow.getFocusedWindow()
  const about = aboutOptions()
  const options = {
    type: /** @type {const} */ ('info'),
    message: APP_NAME,
    detail: [`Version ${about.applicationVersion} (${about.version})`, about.copyright, about.credits].join('\n'),
    buttons: ['OK', 'Open-Source Licences…'],
    defaultId: 0,
    cancelId: 0,
  }
  void (parent ? dialog.showMessageBox(parent, options) : dialog.showMessageBox(options)).then(({ response }) => {
    if (response === 1) openHelp('licenses')
  })
}

// ---------------------------------------------------------------------------
// IPC from the page. Every argument is checked; unknown senders are ignored.
// ---------------------------------------------------------------------------

/** @param {string} file @param {Uint8Array} data */
async function writeAtomically(file, data) {
  // Write to a sibling temp file, then rename, so a crash never leaves a half-written document.
  const temp = `${file}.${process.pid}.${Date.now()}.tmp`
  try {
    await fsp.writeFile(temp, data)
    await fsp.rename(temp, file)
  } catch (error) {
    await fsp.rm(temp, { force: true }).catch(() => undefined)
    throw error
  }
}

ipcMain.handle('file:open', async (event) => {
  const state = stateOf(event)
  if (!state) return null
  const result = await dialog.showOpenDialog(state.win, {
    properties: ['openFile'],
    filters: [{ name: 'Spreadsheets', extensions: core.OPEN_EXTENSIONS }],
  })
  const file = result.filePaths[0]
  if (result.canceled || !file) return null
  state.known.add(file)
  rememberRecent(file)
  return readForPage(file)
})

ipcMain.handle('file:save-as', async (event, request) => {
  const state = stateOf(event)
  const valid = core.validateSaveAsRequest(request)
  if (!state || !valid) return null
  const result = SMOKE_SAVE_PATH ? { canceled: false, filePath: SMOKE_SAVE_PATH } : await dialog.showSaveDialog(state.win, {
    // Next to the document's file; a document without one starts in the Spreads folder (Home), if set.
    defaultPath: state.path ? path.join(path.dirname(state.path), valid.defaultName) : homeSaveFolder() ? path.join(/** @type {string} */ (homeSaveFolder()), valid.defaultName) : valid.defaultName,
    filters: [{ name: core.SAVE_TYPES[/** @type {keyof typeof core.SAVE_TYPES} */ (valid.extension)], extensions: [valid.extension] }],
  })
  if (result.canceled || !result.filePath) return null
  await writeAtomically(result.filePath, valid.data)
  state.known.add(result.filePath)
  if (valid.extension === 'sheet') rememberRecent(result.filePath)
  return { path: result.filePath, name: path.basename(result.filePath) }
})

ipcMain.handle('file:save', async (event, request) => {
  const state = stateOf(event)
  const valid = state && core.validateSaveRequest(request, state.known)
  if (!state || !valid) return false
  await writeAtomically(valid.path, valid.data)
  return true
})

// File › Rename…: renames this window's workbook in its folder; never replaces another file.
ipcMain.handle('file:rename', async (event, request) => {
  const state = stateOf(event)
  const valid = state && core.validateRenameRequest(request, state.known)
  if (!state || !valid) return { error: 'invalid' }
  const target = await fsp.stat(valid.to).catch(() => null)
  if (target) {
    // A change of case only (Report.sheet → report.sheet) finds the same file on macOS's disk.
    const source = await fsp.stat(valid.from).catch(() => null)
    if (!source || source.ino !== target.ino || source.dev !== target.dev) return { error: 'exists' }
  }
  try {
    await fsp.rename(valid.from, valid.to)
  } catch (error) {
    return { error: 'failed', message: error instanceof Error ? error.message : String(error) }
  }
  state.known.delete(valid.from)
  state.known.add(valid.to)
  if (recent.includes(valid.from)) recent = recent.filter((file) => file !== valid.from)
  rememberRecent(valid.to)
  return { path: valid.to, name: path.basename(valid.to) }
})

ipcMain.handle('file:read', async (event, request) => {
  const state = stateOf(event)
  const valid = state && core.validateReadRequest(request, state.known)
  if (!valid) return null
  return readForPage(valid.path)
})

// ---------------------------------------------------------------------------
// Backups to a folder the user chose (src/backup). The page never sends a path: the folder
// comes from the native dialog and is kept here (userData/backup.json); the page names one
// workbook folder and one file inside `<folder>/Spreadsheet Backups/`, checked by core.cjs,
// and electron/backup.cjs keeps every read and write inside the folder (real paths, no links).
// ---------------------------------------------------------------------------

const backupConfigFile = () => path.join(app.getPath('userData'), 'backup.json')
/** @type {string | null} */
let backupFolder = null
let backupConfigLoaded = false

function loadBackupConfig() {
  if (backupConfigLoaded) return
  backupConfigLoaded = true
  try {
    backupFolder = core.parseBackupConfig(JSON.parse(fs.readFileSync(backupConfigFile(), 'utf8'))).folder
  } catch {
    backupFolder = null
  }
}

/** @param {string | null} folder */
function saveBackupConfig(folder) {
  backupFolder = folder
  try {
    fs.mkdirSync(path.dirname(backupConfigFile()), { recursive: true })
    fs.writeFileSync(backupConfigFile(), JSON.stringify({ folder }))
  } catch (error) {
    recordMainError(error, 'backup settings')
  }
}

/** @param {WindowState} state @param {'backup' | 'restore'} root */
async function backupWhere(state, root) {
  if (root === 'restore') return state.backupRestore
  loadBackupConfig()
  if (!backupFolder) return null
  try {
    return await backup.backupLocation(backupFolder)
  } catch {
    return null
  }
}

ipcMain.handle('backup:choose-folder', async (event, request) => {
  const state = stateOf(event)
  const purpose = core.validateChooseFolder(request)
  if (!state || !purpose) return null
  const result = await dialog.showOpenDialog(state.win, {
    title: purpose === 'backup' ? 'Choose a folder for backups' : 'Choose a backup folder to restore from',
    buttonLabel: purpose === 'backup' ? 'Back Up Here' : 'Restore From Here',
    properties: ['openDirectory', 'createDirectory'],
  })
  const chosen = result.filePaths[0]
  if (result.canceled || !chosen) return null
  try {
    if (purpose === 'backup') {
      const where = await backup.backupLocation(chosen)
      saveBackupConfig(where.fence)
      return { name: path.basename(where.fence) || where.fence }
    }
    const where = await backup.restoreLocation(chosen)
    if (!where) return null
    state.backupRestore = where
    return { name: path.basename(where.fence) || where.fence }
  } catch (error) {
    recordMainError(error, 'backup folder')
    return null
  }
})

ipcMain.handle('backup:folder', async (event) => {
  const state = stateOf(event)
  if (!state) return null
  const where = await backupWhere(state, 'backup')
  return where ? { name: path.basename(where.fence) || where.fence } : null
})

ipcMain.handle('backup:write', async (event, request) => {
  const state = stateOf(event)
  const valid = core.validateBackupWrite(request)
  if (!state || !valid) return false
  const where = await backupWhere(state, 'backup')
  if (!where) return false
  try {
    await backup.writeBackupFile(where, valid.dir, valid.file, valid.data)
    return true
  } catch {
    return false
  }
})

ipcMain.handle('backup:read', async (event, request) => {
  const state = stateOf(event)
  const valid = core.validateBackupRead(request)
  if (!state || !valid) return { ok: false, error: 'refused' }
  const where = await backupWhere(state, valid.root)
  if (!where) return { ok: false, error: 'refused' }
  try {
    return await backup.readBackupFile(where, valid.dir, valid.file, valid.maxBytes)
  } catch {
    return { ok: false, error: 'refused' }
  }
})

ipcMain.handle('backup:list', async (event, request) => {
  const state = stateOf(event)
  const valid = core.validateBackupList(request)
  if (!state || !valid) return null
  const where = await backupWhere(state, valid.root)
  if (!where) return null
  return backup.listBackupDir(where, valid.dir).catch(() => null)
})

ipcMain.handle('backup:remove', async (event, request) => {
  const state = stateOf(event)
  const valid = core.validateBackupRemove(request)
  if (!state || !valid) return false
  const where = await backupWhere(state, 'backup')
  if (!where) return false
  try {
    await backup.removeBackupFile(where, valid.dir, valid.file)
    return true
  } catch {
    return false
  }
})

ipcMain.handle('backup:open-folder', async (event) => {
  const state = stateOf(event)
  if (!state) return false
  const where = await backupWhere(state, 'backup')
  if (!where) return false
  const target = (await backup.resolveDir(where, '', false).catch(() => null)) ?? where.fence
  return (await shell.openPath(target)) === ''
})

// ---------------------------------------------------------------------------
// Home page (src/app/home): the recent files and one "Spreads folder" chosen in a native dialog
// and kept here (userData/home.json). The page gets a list for the window that asked and sends
// back only paths from it; electron/home.cjs checks each one against the recent list or the
// folder (real paths), and lists the folder with depth, count and time limits.
// ---------------------------------------------------------------------------

const homeConfigFile = () => path.join(app.getPath('userData'), 'home.json')
/** @type {string | null} */
let homeFolder = null
let homeConfigLoaded = false

function loadHomeConfig() {
  if (homeConfigLoaded) return
  homeConfigLoaded = true
  try {
    homeFolder = core.parseHomeConfig(JSON.parse(fs.readFileSync(homeConfigFile(), 'utf8'))).folder
  } catch {
    homeFolder = null
  }
}

/** @param {string | null} folder */
function saveHomeConfig(folder) {
  homeFolder = folder
  homeConfigLoaded = true
  try {
    fs.mkdirSync(path.dirname(homeConfigFile()), { recursive: true })
    fs.writeFileSync(homeConfigFile(), JSON.stringify({ folder }))
  } catch (error) {
    recordMainError(error, 'home settings')
  }
}

/** Where Save As starts for a document without a file: the Spreads folder, while it exists. */
function homeSaveFolder() {
  loadHomeConfig()
  if (!homeFolder) return null
  try {
    return fs.statSync(homeFolder).isDirectory() ? homeFolder : null
  } catch {
    return null
  }
}

/** Smoke runs: "Show in Finder" calls, recorded instead of opening Finder. */
const smokeRevealed = /** @type {string[]} */ ([])

ipcMain.handle('home:list', async (event, request) => {
  const state = stateOf(event)
  if (!state) return null
  const { recursive } = core.validateHomeList(request)
  loadHomeConfig()
  const recentFiles = await home.recentInfo(recent)
  if (!homeFolder) return { recent: recentFiles, folder: null, folderFiles: [] }
  const folder = { path: homeFolder, name: path.basename(homeFolder) || homeFolder, display: home.shortenFolder(homeFolder) }
  try {
    const listed = await home.listFolder(homeFolder, { recursive })
    const note = listed.truncated ? `Showing the first ${home.MAX_FILES.toLocaleString('en')} workbooks.` : listed.timedOut ? 'The folder is large: showing what was found in 2 seconds.' : undefined
    return { recent: recentFiles, folder, folderFiles: listed.files, ...(note ? { note } : {}) }
  } catch (error) {
    const code = /** @type {NodeJS.ErrnoException} */ (error).code
    return { recent: recentFiles, folder, folderFiles: [], error: code === 'ENOENT' || code === 'ENOTDIR' ? 'missing' : code === 'EACCES' || code === 'EPERM' ? 'denied' : 'failed' }
  }
})

ipcMain.handle('home:choose-folder', async (event) => {
  const state = stateOf(event)
  if (!state) return null
  loadHomeConfig()
  const result = SMOKE_HOME_FOLDER ? { canceled: false, filePaths: [SMOKE_HOME_FOLDER] } : await dialog.showOpenDialog(state.win, {
    title: 'Choose your Spreads folder',
    message: 'Home lists the workbooks in this folder. Save As starts here for new workbooks.',
    buttonLabel: 'Use This Folder',
    defaultPath: homeFolder ?? app.getPath('documents'),
    properties: ['openDirectory', 'createDirectory'],
  })
  const chosen = result.filePaths[0]
  if (result.canceled || !chosen || !path.isAbsolute(chosen)) return null
  saveHomeConfig(path.normalize(chosen))
  return { path: chosen, name: path.basename(chosen) || chosen }
})

/** @param {'open' | 'reveal' | 'forget'} purpose @param {unknown} request */
function homeTarget(purpose, request) {
  loadHomeConfig()
  return home.allowedHomePath(request, { recent, folder: homeFolder, purpose })
}

ipcMain.handle('home:open', async (event, request) => {
  const state = stateOf(event)
  if (!state) return null
  const file = await homeTarget('open', request)
  if (!file) return null
  state.known.add(file)
  rememberRecent(file)
  return readForPage(file)
})

ipcMain.handle('home:reveal', async (event, request) => {
  const state = stateOf(event)
  if (!state) return false
  const file = await homeTarget('reveal', request)
  if (!file) return false
  if (SMOKE) smokeRevealed.push(file)
  else shell.showItemInFolder(file)
  return true
})

ipcMain.handle('home:forget', async (event, request) => {
  const state = stateOf(event)
  if (!state) return false
  const file = await homeTarget('forget', request)
  if (!file) return false
  recent = core.forgetRecent(recent, file)
  saveRecent()
  scheduleMenu()
  return true
})

ipcMain.handle('app:info', (event) => {
  if (!stateOf(event)) return null
  return { name: APP_NAME, version: app.getVersion(), electron: process.versions.electron, chrome: process.versions.chrome, platform: process.platform }
})

// ---------------------------------------------------------------------------
// Welcome sheet and "Make Spreads the default app for .sheet files". The page asks; the shell
// decides, and changes the default only after its own native confirmation (electron/default-app.cjs).
// ---------------------------------------------------------------------------

ipcMain.handle('welcome:state', (event) => {
  const state = stateOf(event)
  if (!state) return null
  const show = state.welcome
  // Asked once per window: a reload does not bring the sheet back.
  state.welcome = false
  return { show, showAtStart: readWelcome().showAtStart }
})

ipcMain.handle('welcome:set-show-at-start', (event, raw) => {
  if (!stateOf(event) || typeof raw !== 'boolean') return false
  writeWelcome({ ...readWelcome(), seen: true, showAtStart: raw })
  return true
})

ipcMain.on('welcome:open-settings', (event) => {
  if (stateOf(event)) openSettings()
})

/** Smoke runs: what "Make default" would have run, instead of running it. */
let smokeDefaultApp = /** @type {unknown} */ (null)

/**
 * Asks natively, then makes Spreads the default for .sheet (only .sheet). Never runs in smoke runs.
 * @param {BrowserWindow | null} parent
 * @returns {Promise<{ ok: boolean, message: string, cancelled?: boolean }>}
 */
async function makeDefaultApp(parent) {
  const env = { platform: process.platform, packaged: app.isPackaged, exePath: process.execPath, bundleId: 'local.spreadsheet.desktop' }
  if (SMOKE) {
    smokeDefaultApp = defaultApp.defaultAppPlan(env)
    return { ok: false, message: 'Smoke run: nothing was changed.' }
  }
  const plan = defaultApp.defaultAppPlan(env)
  if (!plan.ok) return { ok: false, message: plan.reason }
  const options = {
    type: /** @type {const} */ ('question'),
    buttons: ['Make Default', 'Cancel'],
    defaultId: 0,
    cancelId: 1,
    message: 'Make Spreads the default app for .sheet files?',
    detail: 'Finder will open Spreads workbooks (.sheet) in Spreads. Excel and CSV files keep the app they open in now. You can change it back in Finder with File › Get Info › Open with.',
  }
  const { response } = parent && !parent.isDestroyed() ? await dialog.showMessageBox(parent, options) : await dialog.showMessageBox(options)
  if (response !== 0) return { ok: false, cancelled: true, message: 'Nothing was changed.' }
  return defaultApp.makeDefaultForSheet(env, (file, args) => new Promise((resolve, reject) => {
    execFile(file, args, { timeout: 20_000 }, (error, stdout) => (error ? reject(error) : resolve(String(stdout))))
  }))
}

ipcMain.handle('app:make-default', async (event) => {
  const state = stateOf(event)
  if (!state) return null
  return makeDefaultApp(state.win)
})

ipcMain.on('document:state', (event, raw) => {
  const state = stateOf(event)
  const valid = state && core.validateDocumentState(raw, state.known)
  if (!state || !valid) return
  const changed = valid.dirty !== state.dirty || valid.path !== state.path
  state.title = valid.title
  state.dirty = valid.dirty
  state.path = valid.path
  const win = state.win
  if (isMac) {
    win.setTitle(valid.title)
    win.setRepresentedFilename(valid.path ?? '')
    win.setDocumentEdited(valid.dirty)
  } else {
    win.setTitle(`${valid.dirty ? '• ' : ''}${valid.title} – ${APP_NAME}`)
  }
  if (changed) scheduleMenu()
  if (SMOKE) for (const listener of smokeStateListeners) listener()
})

// ---------------------------------------------------------------------------
// Alerts and schedules (src/alerts, src/schedule). They run in the page; the shell only shows
// native notifications and stops throttling a window's timers while it has something scheduled.
// ---------------------------------------------------------------------------

/** Notifications still on screen, kept referenced so their click handlers survive garbage collection. */
const liveNotifications = new Set()

ipcMain.on('alerts:notify', (event, raw) => {
  const state = stateOf(event)
  const valid = state && core.validateAlertNotification(raw)
  if (!state || !valid || !Notification.isSupported()) return
  const notification = new Notification({ title: valid.title, body: valid.body, silent: false })
  liveNotifications.add(notification)
  const forget = () => liveNotifications.delete(notification)
  notification.on('click', () => {
    forget()
    const win = state.win
    if (win.isDestroyed()) return
    if (win.isMinimized()) win.restore()
    win.show()
    win.focus()
    send(state, 'alerts:activate', valid.id)
  })
  notification.on('close', forget)
  notification.show()
})

ipcMain.on('background:work', (event, raw) => {
  const state = stateOf(event)
  const active = core.validateBackgroundWork(raw)
  if (!state || active === null || state.win.isDestroyed()) return
  // Chromium throttles timers of hidden or minimised windows (to once a minute or less); a window
  // with schedules or alerts keeps its timers while it has some, and only then.
  state.win.webContents.setBackgroundThrottling(!active)
})

ipcMain.on('document:save-result', (event, raw) => {
  const state = stateOf(event)
  if (!state || !raw || typeof raw !== 'object') return
  const { requestId, ok } = /** @type {{ requestId?: unknown, ok?: unknown }} */ (raw)
  if (typeof requestId !== 'number' || typeof ok !== 'boolean') return
  const resolve = state.saveWaiters.get(requestId)
  if (!resolve) return
  state.saveWaiters.delete(requestId)
  resolve(ok)
})

ipcMain.on('menu:commands', (event, raw) => {
  if (!stateOf(event)) return
  const valid = core.validateMenuCommands(raw)
  if (!valid) return
  const key = JSON.stringify(valid)
  if (key === menuCommandsKey) return
  menuCommandsKey = key
  menuCommands = valid
  scheduleMenu()
})

// ---------------------------------------------------------------------------
// Diagnostics: main-process errors go to one window's local error log (src/diagnostics).
// Nothing is sent anywhere; errors from before a window asked for them wait here (capped).
// ---------------------------------------------------------------------------

/** @type {Array<{ message: string, stack?: string }>} */
const mainErrors = []
/** Windows whose page listens for main-process errors. @type {Set<number>} */
const diagnosticsWindows = new Set()

/** @param {unknown} error @param {string} origin */
function recordMainError(error, origin) {
  try {
    const entry = core.mainErrorEntry(error, origin, require('node:os').homedir(), localServer?.secrets() ?? [])
    // The focused window if it listens, else any that does.
    const target = [focusedState(), ...windows.values()].find((state) => state && diagnosticsWindows.has(state.win.webContents.id) && !state.win.isDestroyed())
    if (target) send(target, 'diagnostics:main-error', entry)
    else {
      mainErrors.push(entry)
      if (mainErrors.length > core.MAX_MAIN_ERRORS) mainErrors.shift()
    }
  } catch {
    // Logging must never fail the shell.
  }
}

// A monitor only watches: Electron's own handling of the exception (its error dialog) is unchanged.
process.on('uncaughtExceptionMonitor', (error, origin) => recordMainError(error, origin))
app.on('render-process-gone', (_event, _contents, details) => recordMainError(`window process gone (${details.reason}, exit code ${details.exitCode})`, 'render-process-gone'))
app.on('child-process-gone', (_event, details) => {
  if (details.reason !== 'clean-exit') recordMainError(`${details.type} process gone (${details.reason}, exit code ${details.exitCode})`, 'child-process-gone')
})

ipcMain.on('diagnostics:ready', (event) => {
  const state = stateOf(event)
  if (!state) return
  const id = state.win.webContents.id
  diagnosticsWindows.add(id)
  state.win.once('closed', () => diagnosticsWindows.delete(id))
  for (const entry of mainErrors.splice(0)) send(state, 'diagnostics:main-error', entry)
})

ipcMain.on('window:ready', (event) => {
  const state = stateOf(event)
  if (!state) return
  state.ready = true
  void flushPending(state)
})

// ---------------------------------------------------------------------------
// Spreads › Settings… (electron/settings-window.cjs, electron/settings-store.cjs). Keys are
// encrypted with safeStorage (the Keychain) and reach only the local server's environment.
// ---------------------------------------------------------------------------

/**
 * Smoke runs never touch the Keychain: a stand-in that is reversible but not plain text.
 * SPREADSHEET_SMOKE_NO_ENCRYPTION=1 makes it report that encryption is unavailable.
 * @type {settingsStore.SafeStorageLike}
 */
const fakeSafeStorage = {
  isEncryptionAvailable: () => process.env.SPREADSHEET_SMOKE_NO_ENCRYPTION !== '1',
  encryptString: (text) => Buffer.from(`fake-v1:${Buffer.from(text, 'utf8').toString('hex')}`),
  decryptString: (data) => {
    const text = data.toString('utf8')
    if (!text.startsWith('fake-v1:')) throw new Error('not a smoke-run blob')
    return Buffer.from(text.slice(8), 'hex').toString('utf8')
  },
}

/** @type {ReturnType<typeof settingsStore.createSettingsStore> | null} */
let store = null
function settings() {
  store ??= settingsStore.createSettingsStore({
    dir: app.getPath('userData'),
    safeStorage: SMOKE ? fakeSafeStorage : safeStorage,
    collabDataDir: process.env.COLLAB_DATA_DIR || path.join(app.getPath('userData'), 'collab-data'),
  })
  return store
}

const settingsWindow = createSettingsWindowManager({ dev: DEV, show: !SMOKE, openExternal })
function openSettings() {
  settingsWindow.open()
}

/** Restarts the local server with the current settings, then tells every workbook window. */
let restarting = /** @type {Promise<{ lan: boolean, lanError?: string }> | null} */ (null)
async function restartServer() {
  if (!localServer) return { lan: false }
  // One restart at a time; a change during a restart waits for it, then restarts again.
  while (restarting) await restarting.catch(() => undefined)
  const server = localServer
  restarting = server.restart()
  try {
    const result = await restarting
    for (const state of windows.values()) send(state, 'server:restarted')
    return result
  } finally {
    restarting = null
  }
}

const settingsHandlers = createSettingsHandlers({
  store: settings,
  server: () => localServer,
  restartServer,
  target: () => ({ settingsId: settingsWindow.id(), settingsUrl: settingsWindow.settingsUrl }),
  makeDefault: () => makeDefaultApp(settingsWindow.window()),
})
for (const [channel, handler] of Object.entries(settingsHandlers)) ipcMain.handle(channel, handler)

/**
 * Once, at launch: a `.env.local` with keys and an empty Keychain store → ask to move them into
 * the Keychain. Nothing is imported without the Import click.
 */
async function offerEnvImport() {
  // Smoke runs: no real dialog; each one is printed (SMOKE-DIALOG) and answered with SMOKE_IMPORT_ANSWER.
  /** @param {Electron.MessageBoxOptions} options */
  const showMessageBox = (options) => {
    if (!SMOKE) return dialog.showMessageBox(options)
    console.log(`SMOKE-DIALOG ${JSON.stringify({ type: options.type, message: options.message, detail: options.detail, buttons: options.buttons })}`)
    return Promise.resolve({ response: Math.max(0, ['import', 'later', 'never'].indexOf(SMOKE_IMPORT_ANSWER)), checkboxChecked: false })
  }
  try {
    const s = settings()
    if (s.hasSecrets() || s.importDeclined()) return
    const candidates = [path.join(app.getPath('userData'), '.env.local'), ...(app.isPackaged ? [] : [path.join(APP_ROOT, '.env.local')])]
    const file = candidates.find((f) => {
      try {
        return settingsStore.hasImportableSecrets(fs.readFileSync(f, 'utf8'))
      } catch {
        return false
      }
    })
    if (!file) return
    const names = Object.keys(settingsStore.importableFrom(fs.readFileSync(file, 'utf8')))
    const { response } = await showMessageBox({
      type: 'question',
      buttons: ['Import', 'Not now', "Don't Ask Again"],
      defaultId: 0,
      cancelId: 1,
      message: 'Import your keys into the Keychain?',
      detail: `${file.replace(require('node:os').homedir(), '~')} holds ${names.join(', ')}. Spreads can keep them encrypted in your Mac's Keychain instead and manage them in Spreads › Settings…. The file is then renamed .env.local.imported (other lines stay in .env.local); you can delete the renamed file afterwards.`,
    })
    if (response === 2) s.declineImport()
    if (response !== 0) return
    const imported = s.importEnvFile(file)
    await showMessageBox({ type: 'info', message: imported.length ? 'Imported into the Keychain.' : 'Nothing was imported.', detail: imported.length ? `Imported: ${imported.join(', ')}.` : 'The file had no values Settings could use.' })
  } catch (error) {
    const message = error instanceof settingsStore.SettingsError ? error.message : 'The keys could not be imported; the file was left as it was.'
    await showMessageBox({ type: 'error', message: 'Import failed', detail: message })
  }
}

// ---------------------------------------------------------------------------
// App lifecycle
// ---------------------------------------------------------------------------

app.setName(APP_NAME)
// Smoke runs use a throwaway profile (recent files, autosaves, single-instance lock).
if (SMOKE && process.env.SPREADSHEET_USER_DATA) app.setPath('userData', process.env.SPREADSHEET_USER_DATA)
app.setAboutPanelOptions(aboutOptions())

// One running copy: a second launch (e.g. opening a file from another app) hands its files to this one.
if (!app.requestSingleInstanceLock()) {
  app.quit()
} else {
  app.on('second-instance', (_event, argv, cwd) => {
    const files = core.filesFromArgv(argv, cwd)
    if (!app.isReady()) {
      launchFiles.push(...files)
      return
    }
    if (files.length) files.forEach(openPath)
    else {
      const state = focusedState() ?? windows.values().next().value
      if (state) state.win.focus()
      else createWindow()
    }
  })

  // macOS: files dropped on the Dock icon or opened from Finder (may arrive before ready).
  app.on('open-file', (event, file) => {
    event.preventDefault()
    if (app.isReady() && appOrigin) openPath(file)
    else launchFiles.push(file)
  })

  app.whenReady().then(async () => {
    loadRecent()
    if (!DEV) {
      try {
        if (!SMOKE || SMOKE_IMPORT_ANSWER) await offerEnvImport()
        const server = await startLocalServer({ appRoot: APP_ROOT, userData: app.getPath('userData'), packaged: app.isPackaged, settings: () => settings().serverEnv() })
        localServer = server
        appOrigin = server.origin
      } catch (error) {
        dialog.showErrorBox(APP_NAME, `The app could not start its local server.\n\n${error instanceof Error ? error.message : String(error)}`)
        app.exit(1)
        return
      }
    }
    lockDownSession()
    buildMenu()
    const files = launchFiles.splice(0)
    if (files.length) files.forEach(openPath)
    if (windows.size === 0) createWindow()
    // "A newer build is in /Applications": local files only, never in smoke runs.
    if (app.isPackaged && !SMOKE) {
      try {
        const notice = require('./newer-build.cjs').newerInstalledBuild({ appRoot: APP_ROOT, exePath: app.getPath('exe') })
        if (notice && Notification.isSupported()) new Notification({ title: notice.title, body: notice.body }).show()
      } catch {
        // a missing or unreadable build stamp is not worth a message
      }
    }
    app.on('activate', () => {
      if (windows.size === 0) createWindow()
    })
  })

  app.on('before-quit', (event) => {
    if (quitConfirmed) return
    event.preventDefault()
    if (quitting) return
    quitting = true
    void (async () => {
      try {
        for (const state of [...windows.values()]) {
          if (!(await confirmClose(state))) return
          state.closeConfirmed = true
        }
        quitConfirmed = true
        app.quit()
      } finally {
        quitting = false
      }
    })()
  })

  app.on('window-all-closed', () => {
    if (!isMac) app.quit()
  })

  app.on('will-quit', () => {
    // Window positions noted while windows closed for the quit are written now, not after a delay.
    if (windowStateTimer) {
      clearTimeout(windowStateTimer)
      windowStateTimer = null
      writeWindowState()
    }
    localServer?.stop()
  })

  // A signal (Ctrl+C in the terminal, kill) quits like the Quit menu item: unsaved windows still ask.
  for (const signal of /** @type {const} */ (['SIGINT', 'SIGTERM'])) process.on(signal, () => app.quit())
}

/** Session-wide rules: a strict CSP, no permissions beyond the clipboard, no downloads of remote content. */
function lockDownSession() {
  const ses = session.defaultSession
  // A strict policy on every response from the local server (the page and its workers). With --dev the
  // page comes from Vite, which needs its React Refresh inline script; nothing else is relaxed.
  {
    const policy = core.contentSecurityPolicy(appOrigin, { dev: DEV })
    ses.webRequest.onHeadersReceived({ urls: [`${appOrigin}/*`] }, (details, callback) => {
      // The shell's policy beside the server's; the script sandbox worker keeps its own alone (core.withShellCsp).
      callback({ responseHeaders: core.withShellCsp(details.url, details.responseHeaders ?? {}, policy) })
    })
  }
  // Nothing outside the app and its local server is loaded by the window itself.
  ses.webRequest.onBeforeRequest((details, callback) => {
    const url = details.url
    const allowed = core.isAppUrl(url, appOrigin) || url.startsWith(appOrigin.replace(/^http/, 'ws') + '/') || /^(data|blob|devtools|chrome-extension):/.test(url)
    callback({ cancel: !allowed })
  })
  ses.setPermissionRequestHandler((webContents, permission, callback, details) => {
    callback(core.permissionAllowed(permission, details?.requestingUrl || webContents.getURL(), appOrigin))
  })
  // Without this Electron grants every synchronous permission check (navigator.permissions, device APIs).
  ses.setPermissionCheckHandler((webContents, permission, requestingOrigin) => core.permissionAllowed(permission, requestingOrigin || webContents?.getURL() || '', appOrigin))
  // No USB, HID, serial or Bluetooth devices for the page.
  ses.setDevicePermissionHandler(() => false)
  ses.on('will-download', (event, item) => {
    // Downloads from the page (blob: links) are allowed only for its own content.
    const url = item.getURL()
    if (!url.startsWith('blob:') && !url.startsWith('data:') && !core.isAppUrl(url, appOrigin)) event.preventDefault()
  })
}
