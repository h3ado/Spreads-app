// @ts-check
/**
 * Spreads › Settings… (⌘,): the window, its IPC and its "Test" calls (main process).
 *
 * - The window loads electron/settings/settings.html from the app's own files, in its own
 *   in-memory session (no cookies or storage shared with workbooks) whose requests are limited to
 *   that folder: no network. Context isolation and sandbox on, no Node. Its preload
 *   (electron/settings/preload.cjs) has five calls on `settings:*` channels, which the workbook
 *   windows' preload does not have.
 * - Every `settings:*` call is answered only for that window's top frame showing the settings page
 *   (core.isSettingsSender); anything else gets `{ ok: false }` and nothing is read.
 * - Replies carry booleans and non-secret values only (store.status()). Secrets go one way: in.
 * - Changing anything the server reads restarts it on the same port (electron/server.cjs) and the
 *   workbook windows are told (`server:restarted`), so their AI status refreshes; collaboration
 *   reconnects by itself.
 */
const http = require('node:http')
const path = require('node:path')
const { randomBytes } = require('node:crypto')
const core = require('./core.cjs')
const { MARKET_PROVIDERS, SettingsError } = require('./settings-store.cjs')

const SETTINGS_DIR = path.join(__dirname, 'settings')
const SETTINGS_HTML = path.join(SETTINGS_DIR, 'settings.html')
/** Changing these restarts the server (the relay list is a file the server reads on each use). */
const RESTART_FIELDS = new Set(['aiKey', 'marketKey', 'marketProvider', 'fxProvider', 'secUserAgent', 'lan'])
const TEST_FIELDS = new Set(['ai', 'market'])

/**
 * Calls the local server like the page does (page token in cookie + header, own Origin), from the
 * main process. Only for the status/test endpoints.
 * @param {number} port @param {'GET' | 'POST'} method @param {string} pathname @param {unknown} [body]
 * @returns {Promise<{ status: number, json: any }>}
 */
function serverRequest(port, method, pathname, body) {
  const token = randomBytes(32).toString('base64url')
  const payload = body === undefined ? undefined : JSON.stringify(body)
  return new Promise((resolve, reject) => {
    const req = http.request({
      host: '127.0.0.1',
      port,
      method,
      path: pathname,
      timeout: 20_000,
      headers: {
        host: `127.0.0.1:${port}`,
        origin: `http://127.0.0.1:${port}`,
        cookie: `sa_page=${token}`,
        'x-sa-page': token,
        ...(payload ? { 'content-type': 'application/json', 'content-length': Buffer.byteLength(payload) } : {}),
      },
    }, (res) => {
      const chunks = /** @type {Buffer[]} */ ([])
      res.on('data', (c) => chunks.push(c))
      res.on('end', () => {
        let json = null
        try {
          json = JSON.parse(Buffer.concat(chunks).toString('utf8'))
        } catch {
          json = null
        }
        resolve({ status: res.statusCode ?? 0, json })
      })
    })
    req.on('timeout', () => req.destroy(new Error('timed out')))
    req.on('error', reject)
    if (payload) req.write(payload)
    req.end()
  })
}

/**
 * @typedef {{
 *   port: number,
 *   secrets(): string[],
 *   credentialSource(name: string): string | null,
 * }} ServerHandle
 * @typedef {{ senderId: number, isMainFrame: boolean, url: string }} SenderInfo
 */

/** @param {any} event @returns {SenderInfo} */
function senderOf(event) {
  return {
    senderId: event?.sender?.id ?? -1,
    isMainFrame: !!event?.senderFrame && event.senderFrame === event?.sender?.mainFrame,
    url: typeof event?.senderFrame?.url === 'string' ? event.senderFrame.url : '',
  }
}

/**
 * The `settings:*` handlers. Kept apart from Electron so tests drive them with fake events.
 * @param {{
 *   store: () => ReturnType<typeof import('./settings-store.cjs').createSettingsStore>,
 *   server: () => ServerHandle | null,
 *   restartServer: () => Promise<{ lan: boolean, lanError?: string }>,
 *   target: () => { settingsId: number | null, settingsUrl: string },
 *   request?: typeof serverRequest,
 *   makeDefault?: () => Promise<{ ok: boolean, message: string, cancelled?: boolean }>,
 * }} deps
 */
function createSettingsHandlers(deps) {
  const request = deps.request ?? serverRequest
  /** @param {string} text */
  const scrub = (text) => core.scrubSecretValues(text, deps.server()?.secrets() ?? []).slice(0, 400)

  /** Which credential the AI uses: a name, never a value. */
  async function aiSource() {
    const server = deps.server()
    const kind = server?.credentialSource('ANTHROPIC_API_KEY')
    if (kind) return kind
    if (server?.credentialSource('ANTHROPIC_AUTH_TOKEN')) return 'token'
    if (!server) return 'unknown'
    try {
      // The SDK's own lookup in the server (an `ant auth login` profile); the answer is a boolean.
      const { json } = await request(server.port, 'GET', '/api/ai/status')
      return json?.configured ? 'sign-in' : 'none'
    } catch {
      return 'unknown'
    }
  }

  async function state() {
    const status = deps.store().status()
    return { ...status, providers: MARKET_PROVIDERS, ai: { source: await aiSource() } }
  }

  /** @param {string} field */
  async function afterChange(field) {
    if (!RESTART_FIELDS.has(field)) return {}
    const result = await deps.restartServer()
    return result.lanError ? { warning: true, message: result.lanError } : {}
  }

  /** @param {unknown} error */
  const failure = (error) => ({ ok: false, message: error instanceof SettingsError ? error.message : scrub(`Could not save: ${error instanceof Error ? error.message : 'unknown error'}.`) })

  /** @param {any} event */
  const allowed = (event) => core.isSettingsSender(senderOf(event), deps.target())
  const REFUSED = Object.freeze({ ok: false, message: 'Not allowed.' })

  return {
    /** @param {any} event */
    'settings:get': async (event) => (allowed(event) ? state() : REFUSED),

    /** @param {any} event @param {unknown} raw */
    'settings:set': async (event, raw) => {
      if (!allowed(event)) return REFUSED
      const { field, value } = /** @type {any} */ (raw && typeof raw === 'object' ? raw : {})
      if (typeof field !== 'string') return { ok: false, message: 'Unknown setting.' }
      try {
        deps.store().set(field, value)
      } catch (error) {
        return failure(error)
      }
      try {
        const extra = await afterChange(field)
        return { ok: true, state: await state(), ...extra }
      } catch (error) {
        return { ok: false, message: scrub(`Saved, but the local server did not restart: ${error instanceof Error ? error.message : 'unknown error'}. Quit and reopen Spreads.`) }
      }
    },

    /** @param {any} event @param {unknown} raw */
    'settings:clear': async (event, raw) => {
      if (!allowed(event)) return REFUSED
      const { field } = /** @type {any} */ (raw && typeof raw === 'object' ? raw : {})
      if (typeof field !== 'string') return { ok: false, message: 'Unknown setting.' }
      try {
        deps.store().clear(field)
      } catch (error) {
        return failure(error)
      }
      try {
        const extra = await afterChange(field)
        return { ok: true, state: await state(), ...extra }
      } catch (error) {
        return { ok: false, message: scrub(`Removed, but the local server did not restart: ${error instanceof Error ? error.message : 'unknown error'}. Quit and reopen Spreads.`) }
      }
    },

    /**
     * General › "Make Spreads the default app for .sheet files": the shell asks natively first
     * and changes only .sheet (electron/default-app.cjs).
     * @param {any} event
     */
    'settings:make-default': async (event) => {
      if (!allowed(event)) return REFUSED
      if (!deps.makeDefault) return { ok: false, message: 'Not available here.' }
      try {
        const result = await deps.makeDefault()
        return result.cancelled ? { ok: true, message: result.message } : result
      } catch {
        return { ok: false, message: 'That did not work.' }
      }
    },

    /** @param {any} event @param {unknown} raw */
    'settings:test': async (event, raw) => {
      if (!allowed(event)) return REFUSED
      const { field } = /** @type {any} */ (raw && typeof raw === 'object' ? raw : {})
      if (!TEST_FIELDS.has(field)) return { ok: false, message: 'Unknown test.' }
      const server = deps.server()
      if (!server) return { ok: false, message: 'The local server is not running.' }
      try {
        if (field === 'ai') {
          // A status call: no prompt is sent and nothing is spent.
          const { status, json } = await request(server.port, 'GET', '/api/ai/status')
          if (status !== 200) return { ok: false, message: `The local server answered ${status}.` }
          const source = server.credentialSource('ANTHROPIC_API_KEY') ?? (server.credentialSource('ANTHROPIC_AUTH_TOKEN') ? 'token' : 'sign-in')
          const label = { settings: 'API key in the Keychain', environment: 'API key from the environment', 'env-file': 'API key from .env.local', 'repo-env-file': 'API key from the project .env.local', token: 'auth token', 'sign-in': 'ant auth login' }[source] ?? 'API key'
          return json?.configured
            ? { ok: true, message: `OK — Claude credentials found (${label}). No prompt was sent; Claude checks them on the first request.` }
            : { ok: false, message: 'No Claude credentials found. Save an API key or sign in with ant auth login.' }
        }
        const { json } = await request(server.port, 'POST', '/api/market/test', {})
        if (json?.ok) return { ok: true, message: `OK — ${scrub(String(json.data?.provider ?? 'the provider'))} answered${typeof json.data?.ms === 'number' ? ` in ${Math.round(json.data.ms)} ms` : ''}.` }
        return { ok: false, message: scrub(String(json?.error?.message ?? 'The provider did not answer.')) }
      } catch (error) {
        return { ok: false, message: scrub(`The local server did not answer (${error instanceof Error ? error.message : 'error'}).`) }
      }
    },
  }
}

/**
 * The Settings window itself (one at a time).
 * @param {{ dev: boolean, show?: boolean, openExternal?: (url: string) => void }} options `show: false` keeps it hidden (smoke runs); links go to `openExternal` (the default browser)
 */
function createSettingsWindowManager(options) {
  /** @type {import('electron').BrowserWindow | null} */
  let win = null
  const settingsUrl = require('node:url').pathToFileURL(SETTINGS_HTML).href
  let sessionReady = false

  function settingsSession() {
    const { session } = require('electron')
    // In memory (no `persist:`): nothing is stored on disk and nothing is shared with workbook windows.
    const ses = session.fromPartition('spreads-settings')
    if (sessionReady) return ses
    sessionReady = true
    const folder = require('node:url').pathToFileURL(SETTINGS_DIR).href + '/'
    // Only this folder's files load; there is no network at all.
    ses.webRequest.onBeforeRequest((details, callback) => {
      const ok = details.url.startsWith(folder) || details.url.startsWith('devtools:')
      callback({ cancel: !ok })
    })
    ses.setPermissionRequestHandler((_wc, _permission, callback) => callback(false))
    ses.setPermissionCheckHandler(() => false)
    ses.setDevicePermissionHandler(() => false)
    ses.on('will-download', (event) => event.preventDefault())
    return ses
  }

  return {
    settingsUrl,
    /** The window's webContents id (for the IPC sender check), or null when closed. */
    id: () => (win && !win.isDestroyed() ? win.webContents.id : null),
    window: () => (win && !win.isDestroyed() ? win : null),
    open() {
      if (win && !win.isDestroyed()) {
        if (options.show !== false) win.show()
        win.focus()
        return win
      }
      const { BrowserWindow, shell } = require('electron')
      win = new BrowserWindow({
        width: 640,
        height: 760,
        minWidth: 480,
        minHeight: 400,
        title: 'Settings',
        show: false,
        resizable: true,
        fullscreenable: false,
        webPreferences: {
          preload: path.join(SETTINGS_DIR, 'preload.cjs'),
          session: settingsSession(),
          contextIsolation: true,
          nodeIntegration: false,
          nodeIntegrationInWorker: false,
          sandbox: true,
          webSecurity: true,
          allowRunningInsecureContent: false,
          webviewTag: false,
          spellcheck: false,
          devTools: options.dev,
        },
      })
      const current = win
      current.webContents.setWindowOpenHandler(({ url }) => {
        const external = core.safeExternalUrl(url)
        if (external) (options.openExternal ?? ((url) => void shell.openExternal(url)))(external)
        return { action: 'deny' }
      })
      current.webContents.on('will-navigate', (event) => event.preventDefault())
      current.webContents.on('will-redirect', (event) => event.preventDefault())
      current.webContents.on('will-attach-webview', (event) => event.preventDefault())
      current.on('page-title-updated', (event) => event.preventDefault())
      current.once('ready-to-show', () => {
        // Tall enough for every section without scrolling, as far as the screen allows.
        void fitToContent(current).finally(() => (options.show === false || current.isDestroyed() ? undefined : current.show()))
      })
      current.on('closed', () => {
        if (win === current) win = null
      })
      void current.loadFile(SETTINGS_HTML)
      return current
    },
  }
}

/**
 * Sizes the Settings window to its page: the page's full height, capped to the screen's work
 * area (less a margin), and centred there. Its own content only, read from the settings page.
 * @param {Electron.BrowserWindow} win
 */
async function fitToContent(win) {
  try {
    const { screen } = require('electron')
    const height = Number(await win.webContents.executeJavaScript('Math.ceil(document.documentElement.scrollHeight)', true))
    if (!Number.isFinite(height) || height <= 0 || win.isDestroyed()) return
    const area = screen.getDisplayMatching(win.getBounds()).workArea
    const [width] = win.getContentSize()
    win.setContentSize(width, fittedHeight(height, area.height))
    win.center()
  } catch {
    // Keep the default size.
  }
}

/**
 * The content height for a page of `page` px on a screen whose work area is `available` px tall.
 * @param {number} page @param {number} available
 */
function fittedHeight(page, available) {
  const TITLE_BAR = 28
  const MARGIN = 40
  return Math.max(400, Math.min(Math.ceil(page) + 2, available - TITLE_BAR - MARGIN))
}

module.exports = { fittedHeight, createSettingsHandlers, createSettingsWindowManager, serverRequest, senderOf, SETTINGS_HTML, RESTART_FIELDS }
