// Desktop shell: a native window, menu and file dialogs around the same web app.
const { app, BrowserWindow, Menu, dialog, ipcMain, net, protocol, shell } = require('electron')
const fs = require('node:fs/promises')
const path = require('node:path')
const { pathToFileURL } = require('node:url')

const DEV = process.argv.includes('--dev')
const DEV_ORIGIN = 'http://localhost:5173'
const APP_SCHEME = 'app'
const APP_ORIGIN = `${APP_SCHEME}://spreadsheet`
const DIST = path.join(__dirname, '..', 'dist')
const APP_NAME = 'Spreadsheet'
const OPEN_EXTENSIONS = ['sheet', 'xlsx', 'xlsm', 'csv', 'tsv', 'ods', 'parquet']
const FILTER_NAMES = { sheet: 'Spreadsheet', xlsx: 'Excel workbook', csv: 'CSV', ods: 'OpenDocument spreadsheet', md: 'Markdown', html: 'Web page', parquet: 'Parquet file' }

/** @type {BrowserWindow | null} */
let mainWindow = null
let documentDirty = false
let closeConfirmed = false
/** Files the user picked in a dialog. The page may only write to these. */
const writablePaths = new Set()

// The built app is served from app://spreadsheet/ rather than file:// so that
// module workers, fetch and a strict Content-Security-Policy all work.
protocol.registerSchemesAsPrivileged([
  { scheme: APP_SCHEME, privileges: { standard: true, secure: true, supportFetchAPI: true, stream: true } },
])

function serveBuiltApp() {
  protocol.handle(APP_SCHEME, (request) => {
    const { pathname } = new URL(request.url)
    const relative = decodeURIComponent(pathname === '/' ? '/index.html' : pathname)
    const file = path.normalize(path.join(DIST, relative))
    if (!file.startsWith(DIST + path.sep)) return new Response('Forbidden', { status: 403 })
    return net.fetch(pathToFileURL(file).toString())
  })
}

function isTrustedSender(event) {
  const url = event.senderFrame?.url ?? ''
  return url.startsWith(DEV ? `${DEV_ORIGIN}/` : `${APP_ORIGIN}/`)
}

function sendMenu(action) {
  mainWindow?.webContents.send('menu', action)
}

function buildMenu() {
  const isMac = process.platform === 'darwin'
  /** @type {Electron.MenuItemConstructorOptions[]} */
  const template = [
    ...(isMac ? [{ role: 'appMenu' }] : []),
    {
      label: 'File',
      submenu: [
        { label: 'New', accelerator: 'CmdOrCtrl+N', click: () => sendMenu('new') },
        { label: 'Open…', accelerator: 'CmdOrCtrl+O', click: () => sendMenu('open') },
        { type: 'separator' },
        { label: 'Save', accelerator: 'CmdOrCtrl+S', click: () => sendMenu('save') },
        { label: 'Save As…', accelerator: 'CmdOrCtrl+Shift+S', click: () => sendMenu('save-as') },
        {
          label: 'Export',
          submenu: [
            { label: 'Excel Workbook (.xlsx)…', click: () => sendMenu('export-xlsx') },
            { label: 'Current Sheet as CSV…', click: () => sendMenu('export-csv') },
          ],
        },
        { type: 'separator' },
        isMac ? { role: 'close' } : { role: 'quit' },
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
      ],
    },
    {
      label: 'View',
      submenu: [
        { role: 'resetZoom' },
        { role: 'zoomIn' },
        { role: 'zoomOut' },
        { type: 'separator' },
        { role: 'togglefullscreen' },
        ...(DEV ? [{ type: 'separator' }, { role: 'reload' }, { role: 'toggleDevTools' }] : []),
      ],
    },
    { role: 'windowMenu' },
  ]
  Menu.setApplicationMenu(Menu.buildFromTemplate(template))
}

function createWindow() {
  documentDirty = false
  closeConfirmed = false
  mainWindow = new BrowserWindow({
    width: 1440,
    height: 900,
    minWidth: 720,
    minHeight: 480,
    title: APP_NAME,
    webPreferences: {
      preload: path.join(__dirname, 'preload.cjs'),
      contextIsolation: true,
      nodeIntegration: false,
      sandbox: true,
    },
  })

  // Links open in the default browser; the app window never navigates away from the app.
  mainWindow.webContents.setWindowOpenHandler(({ url }) => {
    if (/^https?:\/\//.test(url)) void shell.openExternal(url)
    return { action: 'deny' }
  })
  mainWindow.webContents.on('will-navigate', (event, url) => {
    if (!url.startsWith(DEV ? `${DEV_ORIGIN}/` : `${APP_ORIGIN}/`)) event.preventDefault()
  })

  // Ask before closing a window with unsaved changes.
  mainWindow.on('close', (event) => {
    if (!documentDirty || closeConfirmed) return
    event.preventDefault()
    const window = mainWindow
    void dialog
      .showMessageBox(window, {
        type: 'warning',
        buttons: ['Discard Changes', 'Cancel'],
        defaultId: 1,
        cancelId: 1,
        message: 'You have unsaved changes.',
        detail: 'If you close now, your changes will be lost.',
      })
      .then(({ response }) => {
        if (response !== 0) return
        closeConfirmed = true
        window.close()
      })
  })
  // The page also guards against unloading with unsaved changes; by now the user has already answered.
  mainWindow.webContents.on('will-prevent-unload', (event) => event.preventDefault())
  mainWindow.on('closed', () => {
    mainWindow = null
  })

  void mainWindow.loadURL(DEV ? `${DEV_ORIGIN}/` : `${APP_ORIGIN}/index.html`)
}

// ---------------------------------------------------------------------------
// File access for the page
// ---------------------------------------------------------------------------

async function writeAtomically(file, data) {
  // Write to a sibling temp file, then rename, so a crash never leaves a half-written document.
  const temp = `${file}.${process.pid}.tmp`
  await fs.writeFile(temp, Buffer.from(data))
  await fs.rename(temp, file)
}

ipcMain.handle('file:open', async (event) => {
  if (!isTrustedSender(event) || !mainWindow) return null
  const result = await dialog.showOpenDialog(mainWindow, {
    properties: ['openFile'],
    filters: [{ name: 'Spreadsheets', extensions: OPEN_EXTENSIONS }],
  })
  const file = result.filePaths[0]
  if (result.canceled || !file) return null
  writablePaths.add(file)
  return { path: file, name: path.basename(file), data: await fs.readFile(file) }
})

ipcMain.handle('file:save-as', async (event, request) => {
  if (!isTrustedSender(event) || !mainWindow) return null
  const defaultName = path.basename(String(request?.defaultName ?? 'Untitled.sheet'))
  const extension = path.extname(defaultName).slice(1).toLowerCase()
  const result = await dialog.showSaveDialog(mainWindow, {
    defaultPath: defaultName,
    filters: FILTER_NAMES[extension] ? [{ name: FILTER_NAMES[extension], extensions: [extension] }] : [],
  })
  if (result.canceled || !result.filePath) return null
  await writeAtomically(result.filePath, request.data)
  writablePaths.add(result.filePath)
  return { path: result.filePath, name: path.basename(result.filePath) }
})

ipcMain.handle('file:save', async (event, request) => {
  if (!isTrustedSender(event)) return false
  const file = String(request?.path ?? '')
  if (!writablePaths.has(file)) return false
  await writeAtomically(file, request.data)
  return true
})

ipcMain.on('document:state', (event, state) => {
  if (!isTrustedSender(event) || !mainWindow) return
  documentDirty = Boolean(state?.dirty)
  mainWindow.setTitle(`${String(state?.title ?? 'Untitled')} – ${APP_NAME}`)
  if (process.platform === 'darwin') mainWindow.setDocumentEdited(documentDirty)
})

// ---------------------------------------------------------------------------
// App lifecycle
// ---------------------------------------------------------------------------

app.setName(APP_NAME)

app.whenReady().then(() => {
  if (!DEV) serveBuiltApp()
  buildMenu()
  createWindow()
  app.on('activate', () => {
    if (BrowserWindow.getAllWindows().length === 0) createWindow()
  })
})

app.on('window-all-closed', () => {
  if (process.platform !== 'darwin') app.quit()
})
