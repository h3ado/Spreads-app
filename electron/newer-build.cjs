// @ts-check
/**
 * "A newer build is in /Applications": whether the copy of Spreads that is running is older than
 * the one installed (scripts/install-mac.mjs). Both builds carry `build-info.json` at the root of
 * app.asar ({ version, commit, date, dirty }, scripts/lib/release.mjs). No network: only the
 * installed app's own file is read (Electron's fs reads inside another app's app.asar).
 *
 * Not wired into electron/main.cjs yet (see docs/standalone-app-plan.md S4). To wire it, after the
 * first window opens:
 *   const notice = require('./newer-build.cjs').newerInstalledBuild({ appRoot: APP_ROOT, exePath: app.getPath('exe') })
 *   if (notice) new Notification({ title: notice.title, body: notice.body }).show()
 */
const fs = require('node:fs')
const path = require('node:path')

const INSTALLED_APP = '/Applications/Spreads.app'

/**
 * @typedef {{ version: string, commit: string | null, date: string, dirty: boolean }} BuildInfo
 */

/** @param {string} file @param {(file: string) => string} read @returns {BuildInfo | null} */
function readBuildInfo(file, read = (f) => fs.readFileSync(f, 'utf8')) {
  try {
    const info = JSON.parse(read(file))
    if (typeof info?.version !== 'string' || typeof info?.date !== 'string' || Number.isNaN(Date.parse(info.date))) return null
    return { version: info.version, commit: typeof info.commit === 'string' ? info.commit : null, date: info.date, dirty: info.dirty === true }
  } catch {
    return null
  }
}

/** Negative when a < b; pre-release suffixes are ignored. @param {string} a @param {string} b */
function compareVersions(a, b) {
  const parts = (/** @type {string} */ v) => v.split(/[-+]/)[0].split('.').map((n) => Number(n) || 0)
  const [x, y] = [parts(a), parts(b)]
  for (let i = 0; i < 3; i++) if ((x[i] ?? 0) !== (y[i] ?? 0)) return (x[i] ?? 0) - (y[i] ?? 0)
  return 0
}

/**
 * Whether `installed` is a newer build than `running`: a higher version, or the same version built
 * later from a different commit (or with uncommitted changes).
 * @param {BuildInfo} running @param {BuildInfo} installed
 */
function isNewerBuild(running, installed) {
  const byVersion = compareVersions(installed.version, running.version)
  if (byVersion !== 0) return byVersion > 0
  if (installed.commit === running.commit && !installed.dirty && !running.dirty) return false
  return Date.parse(installed.date) > Date.parse(running.date)
}

/**
 * The notice to show, or null: only when this copy is not the installed one and the installed one
 * is newer.
 * @param {{ appRoot: string, exePath: string, installedApp?: string, read?: (file: string) => string }} options
 * @returns {{ title: string, body: string, running: BuildInfo, installed: BuildInfo } | null}
 */
function newerInstalledBuild({ appRoot, exePath, installedApp = INSTALLED_APP, read }) {
  if (exePath.startsWith(`${installedApp}/`)) return null
  const running = readBuildInfo(path.join(appRoot, 'build-info.json'), read)
  const installed = readBuildInfo(path.join(installedApp, 'Contents', 'Resources', 'app.asar', 'build-info.json'), read)
  if (!running || !installed || !isNewerBuild(running, installed)) return null
  const label = (/** @type {BuildInfo} */ b) => `${b.version}${b.commit ? ` (${b.commit})` : ''}`
  return {
    title: 'A newer build of Spreads is in Applications',
    body: `This copy is ${label(running)}; ${installedApp} is ${label(installed)}, built ${installed.date.slice(0, 10)}. Quit and open that one instead.`,
    running,
    installed,
  }
}

module.exports = { newerInstalledBuild, isNewerBuild, readBuildInfo, compareVersions, INSTALLED_APP }
