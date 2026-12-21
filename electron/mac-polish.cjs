// @ts-check
/**
 * Pure helpers for the desktop shell's Mac polish (docs/standalone-app-plan.md S3), kept apart
 * from Electron so tests/desktop/mac-polish.test.ts can drive them:
 * - window state (size, position, maximised, full screen) per window slot, clamped to the
 *   displays that exist now;
 * - the About panel (version, build commit from an optional build-info.json, "Personal use");
 * - the Dock menu (New Window and the recent files);
 * - whether Home shows at start (userData/welcome.json).
 */
const path = require('node:path')

// ---------------------------------------------------------------------------
// Window state (userData/window-state.json)
// ---------------------------------------------------------------------------

/**
 * @typedef {{ x: number, y: number, width: number, height: number }} Rect
 * @typedef {{ x: number, y: number, width: number, height: number, maximized: boolean, fullScreen: boolean }} SavedWindow
 */

const DEFAULT_SIZE = Object.freeze({ width: 1440, height: 900 })
const MIN_SIZE = Object.freeze({ width: 720, height: 480 })
/** How many window slots are remembered (the first windows of a launch get them in order). */
const MAX_SLOTS = 8
/** How much of a window must stay on a display to count as visible there (its title bar can be grabbed). */
const MIN_VISIBLE = Object.freeze({ width: 160, height: 60 })

const finite = (/** @type {unknown} */ n) => typeof n === 'number' && Number.isFinite(n)

/**
 * One saved window, or null when the entry is unusable.
 * @param {unknown} raw @returns {SavedWindow | null}
 */
function parseSavedWindow(raw) {
  if (!raw || typeof raw !== 'object') return null
  const r = /** @type {Record<string, unknown>} */ (raw)
  if (![r.x, r.y, r.width, r.height].every(finite)) return null
  const width = Math.round(/** @type {number} */ (r.width))
  const height = Math.round(/** @type {number} */ (r.height))
  if (width < 100 || height < 100 || width > 100_000 || height > 100_000) return null
  return { x: Math.round(/** @type {number} */ (r.x)), y: Math.round(/** @type {number} */ (r.y)), width, height, maximized: r.maximized === true, fullScreen: r.fullScreen === true }
}

/**
 * The file's slots; a broken file gives none. Entries may be null (a slot never used).
 * @param {unknown} raw @returns {Array<SavedWindow | null>}
 */
function parseWindowState(raw) {
  if (!raw || typeof raw !== 'object' || !Array.isArray(/** @type {any} */ (raw).windows)) return []
  return /** @type {unknown[]} */ (/** @type {any} */ (raw).windows).slice(0, MAX_SLOTS).map(parseSavedWindow)
}

/** @param {Array<SavedWindow | null>} slots */
function serializeWindowState(slots) {
  return { version: 1, windows: slots.slice(0, MAX_SLOTS).map((s) => s ?? null) }
}

/** @param {Rect} a @param {Rect} b */
function overlap(a, b) {
  const w = Math.min(a.x + a.width, b.x + b.width) - Math.max(a.x, b.x)
  const h = Math.min(a.y + a.height, b.y + b.height) - Math.max(a.y, b.y)
  return w > 0 && h > 0 ? { width: w, height: h } : { width: 0, height: 0 }
}

/**
 * Where a saved window goes on the displays there are now: on the display it overlaps most when
 * enough of it shows there, else centred on the primary display (the first); never larger than
 * that display's work area, and moved so it lies wholly inside it (a display that was unplugged,
 * a smaller screen, a menu bar that moved). Null when there is nothing to restore.
 * @param {SavedWindow | null | undefined} saved
 * @param {Array<{ workArea: Rect }>} displays primary first
 * @param {{ width: number, height: number }} [min]
 * @returns {SavedWindow | null}
 */
function clampWindowState(saved, displays, min = MIN_SIZE) {
  if (!saved || !displays.length) return null
  let best = /** @type {{ area: Rect, size: number } | null} */ (null)
  for (const display of displays) {
    const o = overlap(saved, display.workArea)
    if (o.width < Math.min(MIN_VISIBLE.width, saved.width) || o.height < Math.min(MIN_VISIBLE.height, saved.height)) continue
    const size = o.width * o.height
    if (!best || size > best.size) best = { area: display.workArea, size }
  }
  const area = best?.area ?? displays[0].workArea
  const width = Math.max(Math.min(saved.width, area.width), Math.min(min.width, area.width))
  const height = Math.max(Math.min(saved.height, area.height), Math.min(min.height, area.height))
  let x = best ? saved.x : area.x + Math.round((area.width - width) / 2)
  let y = best ? saved.y : area.y + Math.round((area.height - height) / 2)
  x = Math.min(Math.max(x, area.x), area.x + area.width - width)
  y = Math.min(Math.max(y, area.y), area.y + area.height - height)
  return { x: Math.round(x), y: Math.round(y), width: Math.round(width), height: Math.round(height), maximized: saved.maximized, fullScreen: saved.fullScreen }
}

/**
 * The slot a new window takes: the lowest one no open window holds.
 * @param {Iterable<number>} taken @returns {number}
 */
function freeSlot(taken) {
  const used = new Set(taken)
  let slot = 0
  while (used.has(slot)) slot++
  return slot
}

// ---------------------------------------------------------------------------
// About panel
// ---------------------------------------------------------------------------

/**
 * The build's commit from build-info.json (written at pack time), else "dev".
 * @param {unknown} raw parsed build-info.json, or undefined
 * @param {string | undefined} [env] SPREADS_BUILD_COMMIT
 * @returns {{ commit: string, builtAt: string | null }}
 */
function parseBuildInfo(raw, env) {
  const commitOk = (/** @type {unknown} */ c) => typeof c === 'string' && /^[0-9a-f]{7,40}(-dirty)?$/.test(c)
  if (commitOk(env)) return { commit: /** @type {string} */ (env), builtAt: null }
  if (raw && typeof raw === 'object') {
    const r = /** @type {Record<string, unknown>} */ (raw)
    if (commitOk(r.commit)) {
      const builtAt = typeof r.builtAt === 'string' && !Number.isNaN(Date.parse(r.builtAt)) ? new Date(r.builtAt).toISOString() : null
      return { commit: /** @type {string} */ (r.commit), builtAt }
    }
  }
  return { commit: 'dev', builtAt: null }
}

/** Where build-info.json may be: the app's root (the packed app's staged root), then beside the shell. @param {string} appRoot */
const buildInfoCandidates = (appRoot) => [path.join(appRoot, 'build-info.json'), path.join(appRoot, 'electron', 'build-info.json')]

/**
 * Options for app.setAboutPanelOptions.
 * @param {{ name: string, version: string, commit: string, builtAt?: string | null, versions: { electron: string, chrome: string, node: string } }} info
 */
function aboutPanelOptions(info) {
  const build = info.commit === 'dev' ? 'dev' : info.commit.slice(0, 12)
  return {
    applicationName: info.name,
    applicationVersion: info.version,
    version: build === 'dev' ? 'dev build' : `build ${build}`,
    copyright: 'Personal use',
    credits: [
      `Electron ${info.versions.electron} · Chromium ${info.versions.chrome} · Node ${info.versions.node}`,
      info.builtAt ? `Built ${info.builtAt.slice(0, 10)}.` : null,
      'Open-source licences: Help › Open-Source Licences….',
      'No automatic updates: this app never checks the network for new versions.',
    ].filter(Boolean).join('\n'),
  }
}

// ---------------------------------------------------------------------------
// Dock menu
// ---------------------------------------------------------------------------

/** Recent files shown in the Dock menu. */
const DOCK_RECENT = 10

/**
 * The Dock menu: New Window, then the recent files.
 * @param {string[]} recent newest first
 * @param {{ newWindow: () => void, open: (file: string) => void }} actions
 */
function dockMenuTemplate(recent, actions) {
  const files = recent.slice(0, DOCK_RECENT)
  return [
    { id: 'dock-new-window', label: 'New Window', click: () => actions.newWindow() },
    ...(files.length ? [{ type: /** @type {const} */ ('separator') }] : []),
    ...files.map((file) => ({ label: path.basename(file), toolTip: file, click: () => actions.open(file) })),
  ]
}

// ---------------------------------------------------------------------------
// Home at start (userData/welcome.json; the file kept its name from the first-run welcome sheet,
// which the Home page replaced on 2026-12-21)
// ---------------------------------------------------------------------------

/** @typedef {{ seen: boolean, showAtStart: boolean }} WelcomeState */

/**
 * Reads welcome.json. "Show Home at start" is stored as `homeAtStart` and is on unless the user
 * turned it off; the welcome sheet's old `showAtStart` (off by default) is no longer read.
 * @param {unknown} raw @returns {WelcomeState}
 */
function parseWelcome(raw) {
  const r = /** @type {Record<string, unknown>} */ (raw && typeof raw === 'object' ? raw : {})
  return { seen: r.seen === true, showAtStart: r.homeAtStart !== false }
}

/** What welcome.json holds for a state. @param {WelcomeState} state */
function serializeWelcome(state) {
  return { seen: state.seen === true, homeAtStart: state.showAtStart !== false }
}

/**
 * Whether a window shows Home at start: the first window of a launch, opened without a file,
 * on the first launch of the profile or while "Show Home at start" is on.
 * @param {WelcomeState} state @param {{ firstWindow: boolean, hasFiles: boolean, shownThisLaunch: boolean }} context
 */
function shouldShowWelcome(state, context) {
  if (!context.firstWindow || context.hasFiles || context.shownThisLaunch) return false
  return !state.seen || state.showAtStart
}

module.exports = {
  DEFAULT_SIZE,
  MIN_SIZE,
  MAX_SLOTS,
  parseSavedWindow,
  parseWindowState,
  serializeWindowState,
  clampWindowState,
  freeSlot,
  parseBuildInfo,
  buildInfoCandidates,
  aboutPanelOptions,
  DOCK_RECENT,
  dockMenuTemplate,
  parseWelcome,
  serializeWelcome,
  shouldShowWelcome,
}
