// Bridge between the page and the desktop shell. The page gets these functions and nothing
// else: no Node, no ipcRenderer, no file paths it did not get from a dialog or the OS.
const { contextBridge, ipcRenderer } = require('electron')

/** Subscribes to one channel; returns the unsubscribe function. */
function listen(channel, listener) {
  const handler = (_event, payload) => listener(payload)
  ipcRenderer.on(channel, handler)
  return () => ipcRenderer.removeListener(channel, handler)
}

contextBridge.exposeInMainWorld('desktop', {
  openFile: () => ipcRenderer.invoke('file:open'),
  saveFileAs: (request) => ipcRenderer.invoke('file:save-as', request),
  saveFile: (request) => ipcRenderer.invoke('file:save', request),
  renameFile: (request) => ipcRenderer.invoke('file:rename', request),
  readFile: (request) => ipcRenderer.invoke('file:read', request),
  appInfo: () => ipcRenderer.invoke('app:info'),
  /** Backups to a folder chosen in a native dialog; the page names files inside it, never paths (electron/backup.cjs). */
  backup: {
    chooseFolder: (request) => ipcRenderer.invoke('backup:choose-folder', request),
    folder: () => ipcRenderer.invoke('backup:folder'),
    write: (request) => ipcRenderer.invoke('backup:write', request),
    read: (request) => ipcRenderer.invoke('backup:read', request),
    list: (request) => ipcRenderer.invoke('backup:list', request),
    remove: (request) => ipcRenderer.invoke('backup:remove', request),
    openFolder: () => ipcRenderer.invoke('backup:open-folder'),
  },
  /**
   * Start-up and Home's shell calls (src/app/home; named after the first-run welcome sheet Home
   * replaced): whether this window shows Home at start, its "Show Home at start" box, Spreads ›
   * Settings… and "Make Spreads the default app for .sheet files" (the shell asks natively first).
   */
  welcome: {
    state: () => ipcRenderer.invoke('welcome:state'),
    setShowAtStart: (show) => ipcRenderer.invoke('welcome:set-show-at-start', show === true),
    openSettings: () => ipcRenderer.send('welcome:open-settings'),
    makeDefault: () => ipcRenderer.invoke('app:make-default'),
  },
  /**
   * The Home page (src/app/home): the recent files and the Spreads folder the user chose in a
   * native dialog. The page sends back only paths from the list; the shell checks each one.
   */
  home: {
    list: (request) => ipcRenderer.invoke('home:list', request),
    chooseFolder: () => ipcRenderer.invoke('home:choose-folder'),
    open: (request) => ipcRenderer.invoke('home:open', request),
    reveal: (request) => ipcRenderer.invoke('home:reveal', request),
    forget: (request) => ipcRenderer.invoke('home:forget', request),
  },
  setDocumentState: (state) => ipcRenderer.send('document:state', state),
  /** Alerts (src/alerts): a native notification (plain text, checked by the shell); a click comes back as the rule id. */
  alerts: {
    notify: (request) => ipcRenderer.send('alerts:notify', request),
    onActivate: (listener) => listen('alerts:activate', listener),
  },
  /** Something is scheduled (refresh schedules, alert rules): keep timers running while the window is in the background. */
  setBackgroundWork: (active) => ipcRenderer.send('background:work', active),
  setMenuCommands: (commands) => ipcRenderer.send('menu:commands', commands),
  onMenu: (listener) => listen('menu', listener),
  onMenuCommand: (listener) => listen('menu:command', listener),
  /** The local server restarted (Spreads › Settings… changed what it reads): re-check statuses. Carries no data. */
  onServerRestarted: (listener) => listen('server:restarted', () => listener()),
  /** Errors in the shell's main process, for the page's local error log (one window gets each; never sent anywhere). */
  onMainError: (listener) => {
    const stop = listen('diagnostics:main-error', listener)
    ipcRenderer.send('diagnostics:ready')
    return stop
  },
  /** Files the shell opens in this window (Finder, Open Recent, the command line); signals the page is ready for them. */
  onOpenFile: (listener) => {
    const stop = listen('file:opened', listener)
    ipcRenderer.send('window:ready')
    return stop
  },
  /** The shell asks the page to save before closing; reply with whether it saved. */
  onSaveRequest: (listener) =>
    listen('document:save-request', async (requestId) => {
      let ok = false
      try {
        ok = Boolean(await listener())
      } catch {
        ok = false
      }
      ipcRenderer.send('document:save-result', { requestId, ok })
    }),
})
