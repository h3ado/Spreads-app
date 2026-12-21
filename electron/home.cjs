// @ts-check
/**
 * The Home page's file work on behalf of the page (src/app/home): the recent files and the one
 * "Spreads folder" the user chose, listed with name, folder, modified time and size; and the
 * check that a path the page asks to open, reveal or forget is one it was shown.
 *
 * Plain Node (no Electron), so tests/desktop/home.test.ts runs it against temporary folders.
 *
 * Rules:
 * - The page never names a folder: the Spreads folder comes from a native dialog and is kept by
 *   the shell (userData/home.json); the page only sends back paths from the list it was given.
 * - A path is allowed when it is in the recent list (exactly), or when its real path (symlinks
 *   resolved) is inside the real path of the Spreads folder; and only for types the app opens.
 * - Listing reads one level by default; with subfolders, at most MAX_DEPTH levels and MAX_FILES
 *   files, within a time limit, never following links, skipping hidden folders, macOS packages
 *   (app bundles, libraries, …) and node_modules. Partial results come back with a note.
 */
const fsp = require('node:fs/promises')
const os = require('node:os')
const path = require('node:path')
const core = require('./core.cjs')

const MAX_DEPTH = 3
const MAX_FILES = 2000
const TIME_LIMIT_MS = 2000

/** Folder extensions macOS shows as one item (packages): never listed into. */
const PACKAGE_EXTENSIONS = new Set([
  'app', 'appex', 'bundle', 'framework', 'plugin', 'kext', 'prefpane', 'qlgenerator', 'mdimporter', 'xpc', 'pkg', 'mpkg',
  'photoslibrary', 'musiclibrary', 'tvlibrary', 'imovielibrary', 'photolibrary', 'aplibrary', 'fcpbundle', 'logicx', 'band',
  'xcodeproj', 'xcworkspace', 'xcarchive', 'playground', 'dsym', 'rtfd', 'pages', 'numbers', 'key', 'sparsebundle', 'sparseimage', 'workflow', 'lproj', 'nib', 'scptd',
])

/**
 * Whether a folder is left out of the listing: hidden (dot) folders, node_modules and packages.
 * The page's own walker (src/app/home/walk.ts) uses the same rule.
 * @param {string} name
 */
function skipFolder(name) {
  if (!name || name.startsWith('.') || name === 'node_modules' || name === '__MACOSX') return true
  const dot = name.lastIndexOf('.')
  return dot > 0 && PACKAGE_EXTENSIONS.has(name.slice(dot + 1).toLowerCase())
}

/**
 * A folder for display: the home folder shown as ~ (`/Users/me/Documents/Spreads` → `~/Documents/Spreads`).
 * @param {string} folder @param {string} [home]
 */
function shortenFolder(folder, home = os.homedir()) {
  if (!home || home === path.sep) return folder
  if (folder === home) return '~'
  return folder.startsWith(home + path.sep) ? `~${folder.slice(home.length)}` : folder
}

/**
 * @typedef {{ path: string, name: string, ext: string, folder: string, modified: number | null, size: number | null, exists: boolean }} FileInfo
 */

/** @param {string} file @param {import('node:fs').Stats | null} stat @param {string} [home] @returns {FileInfo} */
function infoOf(file, stat, home) {
  return {
    path: file,
    name: path.basename(file),
    ext: core.extensionOf(file),
    folder: shortenFolder(path.dirname(file), home),
    modified: stat ? Math.round(stat.mtimeMs) : null,
    size: stat ? stat.size : null,
    exists: !!stat,
  }
}

/**
 * The recent files with what is on disk now; files that are gone come back with `exists: false`.
 * @param {string[]} recent @param {string} [home] @returns {Promise<FileInfo[]>}
 */
async function recentInfo(recent, home) {
  return Promise.all(recent.map(async (file) => {
    const stat = await fsp.stat(file).catch(() => null)
    return infoOf(file, stat?.isFile() ? stat : null, home)
  }))
}

/** Newest first, then by name. @param {FileInfo[]} files */
function sortByModified(files) {
  return files.sort((a, b) => (b.modified ?? 0) - (a.modified ?? 0) || a.name.localeCompare(b.name))
}

/**
 * Lists the workbooks in `folder`: its own files, or with `recursive` up to `maxDepth` levels.
 * Never throws for a folder inside; a missing or unreadable top folder throws (the caller says so).
 * @param {string} folder
 * @param {{ recursive?: boolean, maxDepth?: number, maxFiles?: number, timeLimitMs?: number, now?: () => number, home?: string }} [options]
 * @returns {Promise<{ files: FileInfo[], truncated: boolean, timedOut: boolean }>}
 */
async function listFolder(folder, options = {}) {
  const maxDepth = options.recursive ? Math.min(options.maxDepth ?? MAX_DEPTH, MAX_DEPTH) : 1
  const maxFiles = Math.min(options.maxFiles ?? MAX_FILES, MAX_FILES)
  const now = options.now ?? Date.now
  const deadline = now() + (options.timeLimitMs ?? TIME_LIMIT_MS)
  /** @type {FileInfo[]} */
  const files = []
  let truncated = false
  let timedOut = false
  /** @type {Array<{ dir: string, depth: number }>} */
  const queue = [{ dir: folder, depth: 1 }]
  let first = true
  while (queue.length) {
    const { dir, depth } = /** @type {{ dir: string, depth: number }} */ (queue.shift())
    if (now() > deadline) {
      timedOut = true
      break
    }
    /** @type {import('node:fs').Dirent[]} */
    let entries
    try {
      entries = await fsp.readdir(dir, { withFileTypes: true })
    } catch (error) {
      if (first) throw error
      continue
    }
    first = false
    entries.sort((a, b) => a.name.localeCompare(b.name))
    for (const entry of entries) {
      // Links are never followed (a link could lead out of the folder); hidden files are skipped.
      if (entry.isSymbolicLink() || entry.name.startsWith('.')) continue
      const full = path.join(dir, entry.name)
      if (entry.isDirectory()) {
        if (depth < maxDepth && !skipFolder(entry.name)) queue.push({ dir: full, depth: depth + 1 })
        continue
      }
      if (!entry.isFile() || !core.fileTypeOf(entry.name)) continue
      if (files.length >= maxFiles) {
        truncated = true
        break
      }
      if (now() > deadline) {
        timedOut = true
        break
      }
      const stat = await fsp.stat(full).catch(() => null)
      if (stat?.isFile()) files.push(infoOf(full, stat, options.home))
    }
    if (truncated || timedOut) break
  }
  return { files: sortByModified(files), truncated, timedOut }
}

/**
 * Checks a path the page sends to home:open / home:reveal / home:forget against what it was
 * shown: the recent list (exact path) or the Spreads folder (real path inside the folder's
 * real path, so a link inside the folder cannot lead out). Returns the path to use (the real
 * path for folder files), or null. `forget` only accepts recent entries; missing recent files
 * are allowed for it (removing a file that is gone is the point).
 * @param {unknown} request
 * @param {{ recent: readonly string[], folder: string | null, purpose: 'open' | 'reveal' | 'forget' }} allowed
 * @returns {Promise<string | null>}
 */
async function allowedHomePath(request, allowed) {
  const valid = core.validateHomePath(request)
  if (!valid) return null
  const file = valid.path
  if (allowed.purpose === 'forget') return allowed.recent.includes(file) ? file : null
  let real
  try {
    real = await fsp.realpath(file)
    const stat = await fsp.stat(real)
    if (!stat.isFile()) return null
  } catch {
    return null
  }
  // The real file must still be a type the app opens (a link named x.sheet to /etc/passwd is not).
  if (!core.fileTypeOf(real)) return null
  if (allowed.recent.includes(file)) return real
  if (!allowed.folder) return null
  const fence = await fsp.realpath(allowed.folder).catch(() => null)
  return fence && core.isInsideFolder(fence, real) ? real : null
}

module.exports = {
  MAX_DEPTH,
  MAX_FILES,
  TIME_LIMIT_MS,
  PACKAGE_EXTENSIONS,
  skipFolder,
  shortenFolder,
  recentInfo,
  listFolder,
  allowedHomePath,
}
