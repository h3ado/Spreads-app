// @ts-check
/**
 * Pure helpers for the desktop shell: file types, IPC argument checks, window
 * routing for opened files, the recent-files list, the menu model built from the
 * command palette, and the Content-Security-Policy. Nothing here touches Electron,
 * so it runs (and is unit-tested) in plain Node: tests/desktop/.
 */
const path = require('node:path')

/** Files the app opens, with how each is treated. Only `.sheet` is written back to; the rest are imported. */
const FILE_TYPES = [
  { ext: 'sheet', name: 'Spreads workbook', role: 'Editor', native: true, mime: 'application/json' },
  { ext: 'xlsx', name: 'Excel workbook', role: 'Editor', native: false, mime: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' },
  { ext: 'xlsm', name: 'Excel macro-enabled workbook', role: 'Editor', native: false, mime: 'application/vnd.ms-excel.sheet.macroEnabled.12' },
  { ext: 'csv', name: 'CSV document', role: 'Editor', native: false, mime: 'text/csv' },
  { ext: 'tsv', name: 'Tab-separated values', role: 'Editor', native: false, mime: 'text/tab-separated-values' },
  { ext: 'ods', name: 'OpenDocument spreadsheet', role: 'Editor', native: false, mime: 'application/vnd.oasis.opendocument.spreadsheet' },
  { ext: 'parquet', name: 'Parquet file', role: 'Viewer', native: false, mime: 'application/vnd.apache.parquet' },
]
const OPEN_EXTENSIONS = FILE_TYPES.map((t) => t.ext)

/** Formats the page may write through Save As / Export, with the dialog filter name. */
const SAVE_TYPES = {
  sheet: 'Spreads workbook',
  xlsx: 'Excel workbook',
  xlsm: 'Excel macro-enabled workbook',
  csv: 'CSV',
  ods: 'OpenDocument spreadsheet',
  md: 'Markdown',
  html: 'Web page',
  parquet: 'Parquet file',
  pdf: 'PDF document',
  zip: 'Zip archive',
  pptx: 'PowerPoint presentation',
  docx: 'Word document',
}

/** Largest file the shell reads or writes for the page (the page holds it in memory). */
const MAX_FILE_BYTES = 1024 * 1024 * 1024
const MAX_RECENT = 12

/** @param {string} file */
function extensionOf(file) {
  return path.extname(String(file)).slice(1).toLowerCase()
}

/** How a file is treated, or null if the app does not open it. @param {string} file */
function fileTypeOf(file) {
  if (typeof file !== 'string' || !file) return null
  return FILE_TYPES.find((t) => t.ext === extensionOf(file)) ?? null
}

/** Strips control characters (and bidi overrides, which can disguise a name) and trims. @param {string} text */
function cleanText(text) {
  return text.replace(/[\u0000-\u001f\u007f‪-‮⁦-⁩]/g, '').trim()
}

/** @param {unknown} value @returns {value is Record<string, unknown>} */
const isObject = (value) => typeof value === 'object' && value !== null && !Array.isArray(value)

/** @param {unknown} value @returns {Uint8Array | null} */
function bytesOf(value) {
  if (!(value instanceof Uint8Array)) return null
  if (value.byteLength > MAX_FILE_BYTES) return null
  return value
}

/** @param {unknown} value @param {number} max */
function shortString(value, max) {
  if (typeof value !== 'string' || value.length > max) return null
  return cleanText(value)
}

/**
 * A path the page sent back to the shell: an absolute path to a file, no NUL bytes,
 * normalised. Whether the page may touch it is a separate check (the shell's
 * per-window allow list).
 * @param {unknown} value
 */
function validPath(value) {
  if (typeof value !== 'string' || !value || value.length > 4096 || value.includes('\0')) return null
  if (!path.isAbsolute(value)) return null
  const normal = path.normalize(value)
  return normal === value ? normal : null
}

/**
 * file:save-as: `{ defaultName, data }`. The name only suggests the dialog's file
 * name; its extension must be a format the app writes.
 * @param {unknown} request
 * @returns {{ defaultName: string, extension: string, data: Uint8Array } | null}
 */
function validateSaveAsRequest(request) {
  if (!isObject(request)) return null
  const name = shortString(request.defaultName, 255)
  const data = bytesOf(request.data)
  if (!name || !data) return null
  const defaultName = path.basename(name.replace(/[\\/]/g, '-')).replace(/^\.+/, '')
  const extension = extensionOf(defaultName)
  if (!Object.hasOwn(SAVE_TYPES, extension) || !path.basename(defaultName, `.${extension}`)) return null
  return { defaultName, extension, data }
}

/**
 * file:save: `{ path, data }`, only for a path this window opened or saved through a dialog,
 * and only a native `.sheet` file: imported files (.xlsx, .xlsm, .csv, .ods, …) are never
 * written back to (Save As makes a .sheet instead), even if the page asks.
 * @param {unknown} request
 * @param {ReadonlySet<string>} writable
 * @returns {{ path: string, data: Uint8Array } | null}
 */
function validateSaveRequest(request, writable) {
  if (!isObject(request)) return null
  const file = validPath(request.path)
  const data = bytesOf(request.data)
  if (!file || !data || !writable.has(file) || fileTypeOf(file)?.native !== true) return null
  return { path: file, data }
}

/**
 * A new name for a Spreads workbook, typed by the user: one file name (no folders), `.sheet`
 * added when missing, no hidden names, no control or direction-override characters. Null when
 * the name cannot be used. The page checks the same rule (src/app/file-name.ts) to explain why.
 * @param {unknown} value
 * @returns {string | null}
 */
function workbookFileName(value) {
  if (typeof value !== 'string') return null
  const typed = value.trim()
  if (!typed || cleanText(typed) !== typed) return null
  const name = /\.sheet$/i.test(typed) ? typed : `${typed}.sheet`
  const base = name.slice(0, -'.sheet'.length).trim()
  if (!base || base.startsWith('.') || /[/\\:]/.test(name) || name.length > 200) return null
  return name
}

/**
 * file:rename: `{ path, name }`. Only a Spreads workbook this window opened or saved, and only to
 * another name in the same folder.
 * @param {unknown} request
 * @param {ReadonlySet<string>} owned
 * @returns {{ from: string, to: string } | null}
 */
function validateRenameRequest(request, owned) {
  if (!isObject(request)) return null
  const from = validPath(request.path)
  const name = workbookFileName(request.name)
  if (!from || !name || !owned.has(from) || fileTypeOf(from)?.native !== true) return null
  const to = path.join(path.dirname(from), name)
  if (to === from) return null
  return { from, to }
}

/**
 * file:read (Revert to Saved): a path this window already holds.
 * @param {unknown} request
 * @param {ReadonlySet<string>} readable
 */
function validateReadRequest(request, readable) {
  if (!isObject(request)) return null
  const file = validPath(request.path)
  if (!file || !readable.has(file) || !fileTypeOf(file)) return null
  return { path: file }
}

/**
 * document:state: what the window shows. `path` is ignored unless the window owns it.
 * @param {unknown} state
 * @param {ReadonlySet<string>} known
 * @returns {{ title: string, dirty: boolean, path: string | null } | null}
 */
function validateDocumentState(state, known) {
  if (!isObject(state)) return null
  const title = shortString(state.title, 255)
  if (title === null || typeof state.dirty !== 'boolean') return null
  const file = state.path === null || state.path === undefined ? null : validPath(state.path)
  return { title: title || 'Untitled', dirty: state.dirty, path: file && known.has(file) ? file : null }
}

/**
 * menu:commands: the command palette's list, used to build the Insert/Format/Data/View/Help menus.
 * Invalid entries are dropped; a malformed list is refused.
 * @param {unknown} list
 * @returns {Array<{ id: string, title: string, detail: string, shortcut: string | null }> | null}
 */
function validateMenuCommands(list) {
  if (!Array.isArray(list) || list.length > 5000) return null
  /** @type {Array<{ id: string, title: string, detail: string, shortcut: string | null }>} */
  const out = []
  const seen = new Set()
  for (const entry of list) {
    if (!isObject(entry)) continue
    const id = shortString(entry.id, 300)
    const title = shortString(entry.title, 200)
    if (!id || !title || seen.has(id) || !/^(app|cmd):/.test(id)) continue
    const detail = entry.detail === undefined || entry.detail === null ? '' : shortString(entry.detail, 300)
    const shortcut = entry.shortcut === undefined || entry.shortcut === null ? null : shortString(entry.shortcut, 40)
    if (detail === null) continue
    seen.add(id)
    out.push({ id, title, detail, shortcut: shortcut || null })
  }
  return out
}

/**
 * A link the page wants opened: only http(s) URLs without credentials go to the system browser.
 * @param {unknown} url
 * @returns {string | null} the normalised URL
 */
function safeExternalUrl(url) {
  if (typeof url !== 'string' || url.length > 8192) return null
  let parsed
  try {
    parsed = new URL(url)
  } catch {
    return null
  }
  if (parsed.protocol !== 'http:' && parsed.protocol !== 'https:') return null
  if (parsed.username || parsed.password || !parsed.hostname) return null
  return parsed.href
}

/** Whether a frame URL belongs to the app itself. @param {string} url @param {string} origin */
function isAppUrl(url, origin) {
  if (typeof url !== 'string') return false
  try {
    return new URL(url).origin === origin
  } catch {
    return false
  }
}

/**
 * Where a file the OS or the user asks to open should go.
 * - already open in a window: bring that window forward;
 * - the focused window is an empty untitled document: load it there;
 * - otherwise a new window.
 * @param {string} file
 * @param {Array<{ id: number, path: string | null, pristine: boolean, focused: boolean }>} windows
 * @returns {{ action: 'focus' | 'load', id: number } | { action: 'new-window' }}
 */
function routeOpen(file, windows) {
  const open = windows.find((w) => w.path === file)
  if (open) return { action: 'focus', id: open.id }
  const target = windows.find((w) => w.focused && w.pristine) ?? (windows.length === 1 && windows[0].pristine ? windows[0] : undefined)
  if (target) return { action: 'load', id: target.id }
  return { action: 'new-window' }
}

/**
 * Files named on a command line (first launch or a second instance): existing-looking
 * absolute or relative paths with a type the app opens. Flags and the app's own path are skipped.
 * @param {string[]} argv
 * @param {string} cwd
 */
function filesFromArgv(argv, cwd) {
  /** @type {string[]} */
  const files = []
  for (const arg of argv.slice(1)) {
    if (typeof arg !== 'string' || !arg || arg.startsWith('-')) continue
    if (!fileTypeOf(arg)) continue
    files.push(path.resolve(cwd, arg))
  }
  return files
}

/** Recent files, newest first, without duplicates. @param {string[]} list @param {string} file */
function addRecent(list, file) {
  return [file, ...list.filter((f) => f !== file)].slice(0, MAX_RECENT)
}

/** A stored recent list read back from disk; anything odd is dropped. @param {unknown} stored */
function parseRecent(stored) {
  const list = isObject(stored) && Array.isArray(stored.files) ? stored.files : []
  /** @type {string[]} */
  const out = []
  for (const entry of list) {
    const file = validPath(entry)
    if (file && fileTypeOf(file) && !out.includes(file)) out.push(file)
  }
  return out.slice(0, MAX_RECENT)
}

/**
 * Electron accelerator for a shortcut as the palette shows it (Univer's "⌘+⇧+B" on a
 * Mac, "Ctrl+Shift+B" elsewhere, or the app's own "Ctrl+O"). Null when it has no
 * accelerator form. The shell shows these next to menu items without registering
 * them, so the key still reaches the page, which handles it exactly as on the web.
 * @param {string | null | undefined} display
 */
function acceleratorFor(display) {
  if (!display || typeof display !== 'string') return null
  const parts = display.split('+').map((p) => p.trim()).filter(Boolean)
  if (display.endsWith('++')) parts.push('Plus')
  if (!parts.length) return null
  const keyPart = parts.pop()
  /** @type {string[]} */
  const mods = []
  for (const part of parts) {
    const p = part.toLowerCase()
    if (p === '⌘' || p === 'cmd' || p === 'command' || p === 'ctrl' || p === 'control' || p === 'cmdorctrl') {
      if (!mods.includes('CmdOrCtrl')) mods.push('CmdOrCtrl')
    } else if (p === '⇧' || p === 'shift') mods.push('Shift')
    else if (p === '⌥' || p === 'alt' || p === 'option') mods.push('Alt')
    else if (p === '⌃') mods.push('Ctrl')
    else return null
  }
  /** @type {Record<string, string>} */
  const KEYS = { '←': 'Left', '→': 'Right', '↑': 'Up', '↓': 'Down', del: 'Delete', esc: 'Escape', '=': '=', '-': '-', '.': '.', ',': ',', '\\': '\\', plus: 'Plus', enter: 'Enter', tab: 'Tab', space: 'Space', home: 'Home', end: 'End', backspace: 'Backspace' }
  const raw = keyPart ?? ''
  let key = KEYS[raw.toLowerCase()] ?? null
  if (!key && /^[a-z0-9]$/i.test(raw)) key = raw.toUpperCase()
  if (!key && /^f([1-9]|1[0-9]|2[0-4])$/i.test(raw)) key = raw.toUpperCase()
  if (!key) return null
  return [...mods, key].join('+')
}

/**
 * Which top menu a ribbon tab's commands go in. Tabs not listed get a submenu of
 * their own name under Data (they are all data or analysis tools).
 * `submenu`: the tab gets a submenu of its own name inside that menu; `flatten`: no group submenus.
 * @type {Record<string, { menu: 'edit' | 'view' | 'insert' | 'format' | 'data' | 'help', submenu?: boolean, flatten?: boolean }>}
 */
const TAB_MENUS = {
  Start: { menu: 'format' },
  Home: { menu: 'format' },
  Insert: { menu: 'insert' },
  Formulas: { menu: 'insert', submenu: true },
  Formula: { menu: 'insert', submenu: true },
  'Page Layout': { menu: 'format', submenu: true },
  Data: { menu: 'data' },
  Review: { menu: 'edit' },
  View: { menu: 'view' },
  Others: { menu: 'format' },
  Help: { menu: 'help', flatten: true },
}

/**
 * The palette's command list as menus. Ribbon commands (`cmd:` ids, detail "Tab ›
 * Group ›...") become Menu › Tab group › item; app actions (`app:` ids, detail
 * File/View/Help) are placed by the shell next to its own items.
 *
 * @param {Array<{ id: string, title: string, detail: string, shortcut: string | null }>} commands
 * @returns {Record<'file' | 'edit' | 'view' | 'insert' | 'format' | 'data' | 'help', Array<MenuNode>>}
 *
 * @typedef {{ label: string, id?: string, accelerator?: string | null, submenu?: MenuNode[] }} MenuNode
 */
function buildCommandMenus(commands) {
  /** @type {Record<'file' | 'edit' | 'view' | 'insert' | 'format' | 'data' | 'help', MenuNode[]>} */
  const menus = { file: [], edit: [], view: [], insert: [], format: [], data: [], help: [] }
  /** @type {Map<string, MenuNode>} */
  const groups = new Map()
  /** @param {MenuNode[]} parent @param {string} label @param {string} key */
  const group = (parent, label, key) => {
    let node = groups.get(key)
    if (!node) {
      node = { label, submenu: [] }
      groups.set(key, node)
      parent.push(node)
    }
    return /** @type {MenuNode[]} */ (node.submenu)
  }
  for (const command of commands) {
    const item = { label: command.title, id: command.id, accelerator: acceleratorFor(command.shortcut) }
    if (command.id.startsWith('app:')) {
      const where = command.detail === 'View' ? 'view' : command.detail === 'Help' ? 'help' : command.detail === 'File' ? 'file' : null
      if (where && !menus[where].some((node) => node.label === item.label)) menus[where].push(item)
      continue
    }
    const [tab = '', ...rest] = command.detail.split('›').map((s) => s.trim()).filter(Boolean)
    if (!tab) continue
    const placement = TAB_MENUS[tab]
    const top = placement ? menus[placement.menu] : group(menus.data, tab, `tab:${tab}`)
    // Tabs that share a menu with others (Formulas in Insert) get a submenu of their own.
    const base = placement?.submenu ? group(top, tab, `tab:${tab}`) : top
    let target = base
    let key = `tab:${tab}`
    for (const label of placement?.flatten ? [] : rest) {
      key += `>${label}`
      target = group(target, label, key)
    }
    // The same command reachable twice in one place (an app action and its ribbon button) is listed once.
    if (!target.some((node) => node.label === item.label && !node.submenu)) target.push(item)
  }
  return menus
}

/**
 * Content-Security-Policy the shell adds to every page response: the app's own
 * origin and the local server only (no remote scripts, frames or connections).
 * @param {string} origin e.g. http://127.0.0.1:53111
 * @param {{ dev?: boolean }} [options] `dev`: the page comes from Vite (`--dev`)
 */
function contentSecurityPolicy(origin, options = {}) {
  const ws = origin.replace(/^http/, 'ws')
  return [
    "default-src 'self'",
    // --dev loads the page from Vite, whose React Refresh preamble is one inline script.
    options.dev ? "script-src 'self' 'unsafe-inline' 'wasm-unsafe-eval'" : "script-src 'self' 'wasm-unsafe-eval'",
    "style-src 'self' 'unsafe-inline'",
    "img-src 'self' data: blob:",
    "font-src 'self' data:",
    "worker-src 'self' blob:",
    `connect-src 'self' ${origin} ${ws}`,
    "frame-src 'self' blob: data:",
    "object-src 'none'",
    "base-uri 'self'",
    "form-action 'none'",
  ].join('; ')
}

/**
 * The Content-Security-Policy header values for one response from the local server. The shell's
 * policy is always added; a policy the server sent is kept beside it (browsers enforce every
 * policy, so the stricter rule of each wins). Only the script sandbox worker keeps the server's
 * policy alone, because it needs run-time compilation the shell's policy does not allow
 * (server/sandbox-csp.mjs, which also forbids its connections unless the user allowed them).
 * @param {string} url the response URL
 * @param {Record<string, string[] | string | undefined>} headers the response headers
 * @param {string} policy contentSecurityPolicy(origin)
 * @returns {Record<string, string[]>} the headers with Content-Security-Policy set
 */
function withShellCsp(url, headers, policy) {
  /** @type {Record<string, string[]>} */
  const out = {}
  /** @type {string[]} */
  let server = []
  for (const [key, value] of Object.entries(headers ?? {})) {
    if (value === undefined) continue
    const list = Array.isArray(value) ? value : [value]
    if (key.toLowerCase() === 'content-security-policy') server = server.concat(list)
    else out[key] = list
  }
  let pathname = ''
  try {
    pathname = new URL(url).pathname
  } catch {
    pathname = ''
  }
  const sandbox = /\/script-sandbox[^/]*$/.test(pathname)
  out['Content-Security-Policy'] = sandbox && server.length ? server : [...server, policy]
  return out
}

/** Permissions a page of the app may have: the clipboard (copy/paste) and full screen. Nothing else. */
const ALLOWED_PERMISSIONS = new Set(['clipboard-read', 'clipboard-sanitized-write', 'fullscreen'])

/**
 * Whether a permission request or check is allowed: only the app's own pages, only the permissions
 * above. Used for both Electron handlers: without a check handler Electron answers every synchronous
 * permission check (navigator.permissions.query, device APIs) with "granted".
 * @param {unknown} permission @param {unknown} url the requesting frame or origin @param {string} origin the app's origin
 */
function permissionAllowed(permission, url, origin) {
  return typeof permission === 'string' && ALLOWED_PERMISSIONS.has(permission) && typeof url === 'string' && isAppUrl(url, origin)
}

/** Variables the local server reads from `.env.local` (same set as server/env.mjs). */
const SERVER_ENV = /^\s*(?:export\s+)?((?:ANTHROPIC|AI|MARKET|CONN|COLLAB)_[A-Z0-9_]+|FX_PROVIDER|SEC_USER_AGENT)\s*=\s*(.*?)\s*$/

/**
 * Reads a `.env.local` from the user's config folder: only the server's variables, never
 * the bind address (the desktop server always listens on 127.0.0.1 with its own port).
 * @param {string} text
 * @returns {Record<string, string>}
 */
function parseServerEnv(text) {
  /** @type {Record<string, string>} */
  const out = {}
  for (const line of String(text).split(/\r?\n/)) {
    const match = SERVER_ENV.exec(line)
    if (!match) continue
    const [, name, raw] = match
    if (name === 'AI_ALLOWED_HOSTS' || name === 'COLLAB_ALLOWED_HOSTS') continue
    if (!(name in out)) out[name] = raw.replace(/^(['"])(.*)\1$/, '$2')
  }
  return out
}

/**
 * Environment for the local server process. Precedence, highest first:
 *   1. Spreads › Settings (`fromSettings`: Keychain secrets, settings.json values);
 *   2. the shell's own environment (`base`, e.g. a variable exported in the terminal);
 *   3. `userData/.env.local` (`fromConfig`);
 *   4. the repo's `.env.local`, read by the server itself (server/env.mjs), only when not
 *      packaged: `packaged` sets SPREADS_SKIP_REPO_ENV=1 so a packed app never reads it.
 * Anything that would widen who can reach the server is dropped, and the address and port are fixed.
 * @param {Record<string, string | undefined>} base process.env
 * @param {Record<string, string>} fromConfig parseServerEnv of the user's .env.local
 * @param {{ port: number, dataDir: string, fromSettings?: Record<string, string>, packaged?: boolean }} options
 */
function serverEnvironment(base, fromConfig, options) {
  /** @type {Record<string, string>} */
  const env = {}
  for (const [key, value] of Object.entries(base)) if (typeof value === 'string') env[key] = value
  for (const [key, value] of Object.entries(fromConfig)) if (env[key] === undefined) env[key] = value
  for (const [key, value] of Object.entries(options.fromSettings ?? {})) if (SETTINGS_VARIABLE.test(key) && typeof value === 'string' && value) env[key] = value
  for (const key of ['HOST', 'AI_ALLOWED_HOSTS', 'COLLAB_ALLOWED_HOSTS', 'ELECTRON_RUN_AS_NODE', 'NODE_OPTIONS', 'SPREADS_SKIP_REPO_ENV']) delete env[key]
  env.HOST = '127.0.0.1'
  env.PORT = String(options.port)
  // The server is the desktop app's: keys come from Spreads › Settings (Keychain), never from the page (server/settings-keys.mjs).
  env.SPREADS_DESKTOP = '1'
  if (!env.COLLAB_DATA_DIR) env.COLLAB_DATA_DIR = options.dataDir
  if (options.packaged) env.SPREADS_SKIP_REPO_ENV = '1'
  return env
}

/** Variables Settings may set on the server (electron/settings-store.cjs). */
const SETTINGS_VARIABLE = /^(ANTHROPIC_API_KEY|MARKET_API_KEY|MARKET_PROVIDER|FX_PROVIDER|SEC_USER_AGENT|COLLAB_LAN)$/

/** Variables whose values are secrets: never logged, never shown. */
const SECRET_VARIABLE = /^(ANTHROPIC_API_KEY|ANTHROPIC_AUTH_TOKEN|MARKET_API_KEY|RELAY_ADMIN_TOKEN|CONN_[A-Z0-9_]+_(?:URL|TOKEN|HEADERS))$/

/** The secret values in a server environment, for scrubbing output. @param {Record<string, string | undefined>} env */
function secretValuesOf(env) {
  return Object.entries(env).filter(([key, value]) => SECRET_VARIABLE.test(key) && typeof value === 'string' && value.length >= 4).map(([, value]) => /** @type {string} */ (value))
}

/**
 * Replaces every known secret (and its URL-encoded form) in a line of text, plus anything shaped
 * like an Anthropic key. For the server's output and main-process errors.
 * @param {unknown} text @param {string[]} secrets
 */
function scrubSecretValues(text, secrets) {
  let out = String(text ?? '')
  for (const secret of secrets) {
    if (typeof secret !== 'string' || secret.length < 4) continue
    for (const form of new Set([secret, encodeURIComponent(secret)])) out = out.split(form).join('[redacted]')
  }
  return out.replace(/\bsk-ant-[A-Za-z0-9_-]{8,}/g, '[redacted]')
}

/**
 * Whether an IPC message comes from the Settings window's own page: that window's webContents,
 * its top frame, and the settings page itself. Everything else (workbook windows, frames,
 * another page loaded in the window) is refused.
 * @param {{ senderId: number, isMainFrame: boolean, url: string }} sender
 * @param {{ settingsId: number | null, settingsUrl: string }} expected
 */
function isSettingsSender(sender, expected) {
  if (expected.settingsId === null || sender.senderId !== expected.settingsId) return false
  if (!sender.isMainFrame) return false
  try {
    const url = new URL(sender.url)
    const want = new URL(expected.settingsUrl)
    return url.protocol === 'file:' && want.protocol === 'file:' && url.pathname === want.pathname
  } catch {
    return false
  }
}

/** Main-process errors kept for a window that has not asked for them yet. */
const MAX_MAIN_ERRORS = 50

/**
 * A main-process error as sent to the page's local error log (src/diagnostics): message and
 * stack only, trimmed, with the home folder replaced by "~" (the page scrubs it fully before
 * storing). `origin` is Node's ('uncaughtException', 'unhandledRejection') or a short label.
 * @param {unknown} error @param {string} origin @param {string} [home] @param {string[]} [secrets] values never to pass on
 * @returns {{ message: string, stack?: string }}
 */
function mainErrorEntry(error, origin, home = '', secrets = []) {
  /** @param {string} text */
  const clean = (text) => scrubSecretValues(home ? text.split(home).join('~') : text, secrets)
  let message = 'Unknown error'
  let stack
  try {
    if (error instanceof Error) {
      message = `${error.name && error.name !== 'Error' ? `${error.name}: ` : ''}${error.message}`
      stack = typeof error.stack === 'string' ? error.stack : undefined
    } else if (typeof error === 'string') message = error
    else if (typeof error === 'number' || typeof error === 'boolean') message = String(error)
    else message = `[${Object.prototype.toString.call(error).slice(8, -1).toLowerCase()}]`
  } catch {
    message = '[unreadable]'
  }
  const entry = { message: clean(`${origin ? `${origin}: ` : ''}${message}`).slice(0, 2000) }
  if (stack) return { ...entry, stack: clean(stack).slice(0, 4000) }
  return entry
}

// ---------------------------------------------------------------------------
// Backups to a chosen folder (src/backup). The page names files by `dir` + `file`, one
// name each, inside `<chosen folder>/Spreadsheet Backups/`; it never sends a path. Every name
// must be one the page's own layout could have produced (src/backup/layout.ts
// `isSafeSegment`, kept in step by tests/backup/layout.test.ts), and electron/backup.cjs
// resolves real paths so nothing is read or written outside the chosen folder.
// ---------------------------------------------------------------------------

const BACKUP_ROOT = 'Spreadsheet Backups'
const BACKUP_MAX_SEGMENT = 160
/** Largest backup file read for the page. */
const MAX_BACKUP_READ = 512 * 1024 * 1024
const WINDOWS_RESERVED = /^(con|prn|aux|nul|com[0-9¹²³]|lpt[0-9¹²³])(\..*)?$/i
// eslint-disable-next-line no-control-regex
const BACKUP_UNSAFE = /[<>:"/\\|?*\u0000-\u001f\u007f\u0080-\u009f‎‏‪-‮⁦-⁩]/

/**
 * One name inside the backup folder: a workbook folder (`dir`) or a file with an extension the
 * app writes (.sheet, .json, .txt). No separators, `..`, leading dots, trailing dots or spaces,
 * reserved characters or Windows device names; NFC; short.
 * @param {unknown} segment @param {'dir' | 'file'} kind
 */
function validBackupSegment(segment, kind) {
  if (typeof segment !== 'string' || !segment || segment.length > BACKUP_MAX_SEGMENT) return false
  if (segment === '.' || segment === '..' || segment.startsWith('.') || /[.\s]$/.test(segment)) return false
  if (segment.normalize('NFC') !== segment) return false
  if (BACKUP_UNSAFE.test(segment) || WINDOWS_RESERVED.test(segment)) return false
  if (kind === 'file' && !/\.(sheet|json|txt)$/.test(segment)) return false
  return true
}

/** `dir` is '' (the backup root) or a workbook folder name. @param {unknown} dir */
const backupDir = (dir) => (dir === '' ? '' : validBackupSegment(dir, 'dir') ? /** @type {string} */ (dir) : null)
/** @param {unknown} root @returns {'backup' | 'restore' | null} */
const backupRootName = (root) => (root === 'backup' || root === 'restore' ? root : null)

/**
 * backup:write `{ dir, file, data }`.
 * @param {unknown} request
 * @returns {{ dir: string, file: string, data: Uint8Array } | null}
 */
function validateBackupWrite(request) {
  if (!isObject(request)) return null
  const dir = backupDir(request.dir)
  const data = bytesOf(request.data)
  if (dir === null || !validBackupSegment(request.file, 'file') || !data) return null
  return { dir, file: /** @type {string} */ (request.file), data }
}

/**
 * backup:read `{ root, dir, file, maxBytes }`.
 * @param {unknown} request
 * @returns {{ root: 'backup' | 'restore', dir: string, file: string, maxBytes: number } | null}
 */
function validateBackupRead(request) {
  if (!isObject(request)) return null
  const root = backupRootName(request.root)
  const dir = backupDir(request.dir)
  const maxBytes = request.maxBytes
  if (!root || dir === null || !validBackupSegment(request.file, 'file')) return null
  if (typeof maxBytes !== 'number' || !Number.isSafeInteger(maxBytes) || maxBytes < 1) return null
  return { root, dir, file: /** @type {string} */ (request.file), maxBytes: Math.min(maxBytes, MAX_BACKUP_READ) }
}

/**
 * backup:list `{ root, dir }`.
 * @param {unknown} request
 * @returns {{ root: 'backup' | 'restore', dir: string } | null}
 */
function validateBackupList(request) {
  if (!isObject(request)) return null
  const root = backupRootName(request.root)
  const dir = backupDir(request.dir)
  if (!root || dir === null) return null
  return { root, dir }
}

/**
 * backup:remove `{ dir, file }`: only version files (.sheet) in a workbook folder, never the
 * index, manifest or README, never in the restore folder.
 * @param {unknown} request
 * @returns {{ dir: string, file: string } | null}
 */
function validateBackupRemove(request) {
  if (!isObject(request)) return null
  const dir = backupDir(request.dir)
  if (!dir || !validBackupSegment(request.file, 'file') || !String(request.file).endsWith('.sheet')) return null
  return { dir, file: /** @type {string} */ (request.file) }
}

/** backup:choose-folder `{ purpose }`. @param {unknown} request @returns {'backup' | 'restore' | null} */
function validateChooseFolder(request) {
  if (!isObject(request)) return null
  return request.purpose === 'backup' || request.purpose === 'restore' ? request.purpose : null
}

/**
 * Whether `candidate` is `folder` or inside it. Both must already be real paths (symlinks
 * resolved); compared by path parts, so `/a/bc` is not inside `/a/b`.
 * @param {string} folder @param {string} candidate
 */
function isInsideFolder(folder, candidate) {
  if (typeof folder !== 'string' || typeof candidate !== 'string' || !path.isAbsolute(folder) || !path.isAbsolute(candidate)) return false
  const relative = path.relative(folder, candidate)
  return relative === '' || (!!relative && !relative.startsWith('..') && !path.isAbsolute(relative))
}

/** userData/backup.json read back: the chosen folder, if it is a valid absolute path. @param {unknown} stored */
function parseBackupConfig(stored) {
  const folder = isObject(stored) ? validPath(stored.folder) : null
  return { folder }
}

// ---------------------------------------------------------------------------
// Home page (src/app/home, electron/home.cjs): recent files and the Spreads folder.
// ---------------------------------------------------------------------------

/**
 * home:open / home:reveal / home:forget `{ path }`: an absolute, normalised path of a type the
 * app opens. Whether the page was shown it is checked after this (electron/home.cjs `allowedHomePath`).
 * @param {unknown} request @returns {{ path: string } | null}
 */
function validateHomePath(request) {
  if (!isObject(request)) return null
  const file = validPath(request.path)
  if (!file || !fileTypeOf(file)) return null
  return { path: file }
}

/** home:list `{ recursive }`: only the subfolder switch. @param {unknown} request */
function validateHomeList(request) {
  return { recursive: isObject(request) && request.recursive === true }
}

/** userData/home.json read back: the Spreads folder, if it is a valid absolute path. @param {unknown} stored */
function parseHomeConfig(stored) {
  return { folder: isObject(stored) ? validPath(stored.folder) : null }
}

/** Removes one file from the recent list. @param {readonly string[]} list @param {string} file */
function forgetRecent(list, file) {
  return list.filter((f) => f !== file)
}

// ---------------------------------------------------------------------------
// Alerts (src/alerts): native notifications and background timers.
// ---------------------------------------------------------------------------

const ALERT_TITLE_MAX = 120
const ALERT_BODY_MAX = 300
const ALERT_ID = /^[A-Za-z0-9_-]{1,64}$/

/** Plain one-line text, at most `max` characters: control characters and bidi overrides become spaces. @param {string} text @param {number} max */
function oneLine(text, max) {
  const flat = text.replace(/[\u0000-\u001f\u007f-\u009f\u200e\u200f\u202a-\u202e\u2066-\u2069]+/g, ' ').replace(/\s+/g, ' ').trim()
  const chars = [...flat]
  return chars.length > max ? chars.slice(0, max - 1).join('') + '…' : flat
}

/**
 * alerts:notify: `{ title, body, id }`, all strings. Oversized input is refused outright (the
 * page caps its own text far below these limits), the rest is flattened to one line.
 * @param {unknown} request
 * @returns {{ title: string, body: string, id: string } | null}
 */
function validateAlertNotification(request) {
  if (!isObject(request)) return null
  const { title, body, id } = request
  if (typeof title !== 'string' || typeof body !== 'string' || typeof id !== 'string') return null
  if (title.length > ALERT_TITLE_MAX * 2 || body.length > ALERT_BODY_MAX * 2 || !ALERT_ID.test(id)) return null
  const cleanTitle = oneLine(title, ALERT_TITLE_MAX)
  const cleanBody = oneLine(body, ALERT_BODY_MAX)
  if (!cleanTitle) return null
  return { title: cleanTitle, body: cleanBody, id }
}

/** background:work: a plain boolean. @param {unknown} value @returns {boolean | null} */
function validateBackgroundWork(value) {
  return typeof value === 'boolean' ? value : null
}

module.exports = {
  ALERT_TITLE_MAX,
  ALERT_BODY_MAX,
  validateAlertNotification,
  validateBackgroundWork,
  MAX_MAIN_ERRORS,
  mainErrorEntry,
  parseServerEnv,
  serverEnvironment,
  secretValuesOf,
  scrubSecretValues,
  isSettingsSender,
  FILE_TYPES,
  OPEN_EXTENSIONS,
  SAVE_TYPES,
  MAX_FILE_BYTES,
  MAX_RECENT,
  extensionOf,
  fileTypeOf,
  validateSaveAsRequest,
  validateSaveRequest,
  validateRenameRequest,
  workbookFileName,
  validateReadRequest,
  validateDocumentState,
  validateMenuCommands,
  safeExternalUrl,
  isAppUrl,
  routeOpen,
  filesFromArgv,
  addRecent,
  parseRecent,
  acceleratorFor,
  buildCommandMenus,
  contentSecurityPolicy,
  withShellCsp,
  permissionAllowed,
  BACKUP_ROOT,
  MAX_BACKUP_READ,
  validBackupSegment,
  validateBackupWrite,
  validateBackupRead,
  validateBackupList,
  validateBackupRemove,
  validateChooseFolder,
  isInsideFolder,
  parseBackupConfig,
  validateHomePath,
  validateHomeList,
  parseHomeConfig,
  forgetRecent,
}
