// @ts-check
/**
 * Which data folder (userData) the desktop app uses. The app was called "Spreadsheet" until
 * 2026-12-16; its data folder (recent files, backup settings, the page's own storage and
 * autosaves) is kept so the rename to "Spreads" loses nothing:
 * - a profile given with --user-data-dir (scripts/packed-smoke.mjs, tests) always wins;
 * - otherwise `<appData>/Spreadsheet` when it exists;
 * - otherwise Electron's default (`<appData>/Spreads`).
 * Tested in tests/desktop/data-folder.test.ts; the packed app in scripts/packed-smoke.mjs.
 */
const path = require('node:path')

const LEGACY_FOLDER = 'Spreadsheet'

/**
 * The folder to set as userData, or null to keep Electron's choice (the override or the default).
 * @param {{ hasOverride: boolean, appData: string, exists: (dir: string) => boolean }} options
 * @returns {string | null}
 */
function legacyUserData({ hasOverride, appData, exists }) {
  if (hasOverride) return null
  const legacy = path.join(appData, LEGACY_FOLDER)
  return exists(legacy) ? legacy : null
}

module.exports = { legacyUserData, LEGACY_FOLDER }
