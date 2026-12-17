// @ts-check
/**
 * Help › Spreads Help and Help › Open-Source Licences…: static pages in electron/help/, shown in
 * one window of their own. Like Settings (electron/settings-window.cjs) the window has its own
 * in-memory session that loads only files from that folder (no network, no preload, no Node);
 * moving between the two pages is allowed, and every http(s) link goes to the default browser
 * through `openExternal`. Nothing remote is ever shown inside the app.
 */
const path = require('node:path')
const { pathToFileURL } = require('node:url')
const core = require('./core.cjs')

const HELP_DIR = path.join(__dirname, 'help')
const PAGES = Object.freeze({ help: 'help.html', licenses: 'licenses.html' })

/**
 * What a navigation inside the help window does: stay (one of its own pages), open outside
 * (an http/https link) or nothing.
 * @param {string} url @param {string} folderUrl file:// URL of electron/help/ ending in '/'
 * @returns {{ action: 'allow' } | { action: 'external', url: string } | { action: 'deny' }}
 */
function helpNavigation(url, folderUrl) {
  if (typeof url === 'string' && url.startsWith(folderUrl)) {
    const rest = url.slice(folderUrl.length).replace(/[?#].*$/, '')
    if (/** @type {string[]} */ (Object.values(PAGES)).includes(rest)) return { action: 'allow' }
    return { action: 'deny' }
  }
  const external = core.safeExternalUrl(url)
  return external ? { action: 'external', url: external } : { action: 'deny' }
}

/**
 * @param {{ dev: boolean, show?: boolean, openExternal: (url: string) => void }} options
 */
function createHelpWindowManager(options) {
  /** @type {import('electron').BrowserWindow | null} */
  let win = null
  const folderUrl = pathToFileURL(HELP_DIR).href + '/'
  let sessionReady = false

  function helpSession() {
    const { session } = require('electron')
    const ses = session.fromPartition('spreads-help')
    if (sessionReady) return ses
    sessionReady = true
    ses.webRequest.onBeforeRequest((details, callback) => {
      callback({ cancel: !(details.url.startsWith(folderUrl) || details.url.startsWith('devtools:')) })
    })
    ses.setPermissionRequestHandler((_wc, _permission, callback) => callback(false))
    ses.setPermissionCheckHandler(() => false)
    ses.setDevicePermissionHandler(() => false)
    ses.on('will-download', (event) => event.preventDefault())
    return ses
  }

  return {
    folderUrl,
    window: () => (win && !win.isDestroyed() ? win : null),
    /** @param {keyof typeof PAGES} page */
    open(page) {
      const file = path.join(HELP_DIR, PAGES[page])
      if (win && !win.isDestroyed()) {
        void win.loadFile(file)
        if (options.show !== false) win.show()
        win.focus()
        return win
      }
      const { BrowserWindow } = require('electron')
      win = new BrowserWindow({
        width: 820,
        height: 760,
        minWidth: 420,
        minHeight: 320,
        title: 'Spreads Help',
        show: false,
        webPreferences: {
          session: helpSession(),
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
        const where = helpNavigation(url, folderUrl)
        if (where.action === 'external') options.openExternal(where.url)
        else if (where.action === 'allow') void current.loadURL(url)
        return { action: 'deny' }
      })
      current.webContents.on('will-navigate', (event, url) => {
        const where = helpNavigation(url, folderUrl)
        if (where.action === 'allow') return
        event.preventDefault()
        if (where.action === 'external') options.openExternal(where.url)
      })
      current.webContents.on('will-redirect', (event, url) => {
        if (helpNavigation(url, folderUrl).action !== 'allow') event.preventDefault()
      })
      current.webContents.on('will-attach-webview', (event) => event.preventDefault())
      current.once('ready-to-show', () => (options.show === false ? undefined : current.show()))
      current.on('closed', () => {
        if (win === current) win = null
      })
      void current.loadFile(file)
      return current
    },
  }
}

module.exports = { createHelpWindowManager, helpNavigation, HELP_DIR, PAGES }
