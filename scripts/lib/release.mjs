// Helpers of the one-command Mac release (scripts/release-mac.mjs), the build stamp written into
// the package (scripts/desktop-stage.mjs) and the install script (scripts/install-mac.mjs).
// Pure where possible; tested in tests/desktop/release.test.ts.
import { spawnSync } from 'node:child_process'
import { createHash } from 'node:crypto'
import { createReadStream } from 'node:fs'

/**
 * The build stamp, `build-info.json` at the root of app.asar (next to package.json), read by the
 * About panel and the "newer build" check:
 *   { "version": "0.1.0", "commit": "18f408f", "date": "2026-12-16T20:41:00.000Z", "dirty": false }
 * `commit` is the short hash of HEAD (null outside git); `dirty` is true when the working tree had
 * uncommitted changes to tracked or new files (ignored files such as node_modules/ do not count).
 * @typedef {{ version: string, commit: string | null, date: string, dirty: boolean }} BuildInfo
 */

/** @param {string} cwd @param {string[]} args */
function git(cwd, args) {
  const result = spawnSync('git', args, { cwd, encoding: 'utf8' })
  return result.status === 0 ? result.stdout.trim() : null
}

/**
 * @param {string} root the project folder
 * @param {string} version from package.json
 * @param {Date} [now]
 * @returns {BuildInfo}
 */
export function buildInfo(root, version, now = new Date()) {
  const commit = git(root, ['rev-parse', '--short', 'HEAD'])
  const status = commit ? git(root, ['status', '--porcelain']) : null
  return { version, commit, date: now.toISOString(), dirty: !!status }
}

/**
 * `major.minor.patch` → the next patch or minor version (a pre-release suffix is dropped).
 * @param {string} version @param {'patch' | 'minor'} kind
 */
export function bumpVersion(version, kind) {
  const m = /^(\d+)\.(\d+)\.(\d+)(?:[-+].*)?$/.exec(version)
  if (!m) throw new Error(`Not a version: ${version}`)
  const [major, minor, patch] = [Number(m[1]), Number(m[2]), Number(m[3])]
  if (kind === 'minor') return `${major}.${minor + 1}.0`
  if (kind === 'patch') return `${major}.${minor}.${patch + 1}`
  throw new Error(`--bump takes patch or minor, not ${kind}`)
}

/**
 * The release script's options.
 * @param {string[]} argv
 * @returns {{ bump: 'patch' | 'minor' | null, skipTests: boolean }}
 */
export function parseReleaseArgs(argv) {
  let bump = /** @type {'patch' | 'minor' | null} */ (null)
  let skipTests = false
  for (let i = 0; i < argv.length; i++) {
    const arg = argv[i]
    if (arg === '--skip-tests') skipTests = true
    else if (arg === '--bump' || arg.startsWith('--bump=')) {
      const value = arg === '--bump' ? argv[++i] : arg.slice(7)
      if (value !== 'patch' && value !== 'minor') throw new Error(`--bump takes patch or minor, not ${value ?? 'nothing'}`)
      bump = value
    } else throw new Error(`Unknown option ${arg}. Options: --bump patch|minor, --skip-tests`)
  }
  return { bump, skipTests }
}

/**
 * The changes since the previous release tag (`v*`), or the last `limit` commits without one.
 * @param {string} root @param {number} [limit]
 * @returns {{ since: string | null, commits: Array<{ hash: string, subject: string }> }}
 */
export function changesSinceLastRelease(root, limit = 50) {
  const since = git(root, ['describe', '--tags', '--abbrev=0', '--match', 'v[0-9]*'])
  const range = since ? [`${since}..HEAD`] : ['-n', String(limit), 'HEAD']
  const out = git(root, ['log', '--no-merges', '--format=%h%x09%s', ...range]) ?? ''
  const commits = out.split('\n').filter(Boolean).map((line) => {
    const [hash, ...subject] = line.split('\t')
    return { hash, subject: subject.join('\t') }
  })
  return { since, commits }
}

/**
 * release/CHANGES.md.
 * @param {{ version: string, info: BuildInfo, since: string | null, commits: Array<{ hash: string, subject: string }>, limit?: number, skippedTests?: boolean }} options
 */
export function changesMarkdown({ version, info, since, commits, limit = 50, skippedTests = false }) {
  const lines = [
    `# Spreads ${version}`,
    '',
    `Built ${info.date.slice(0, 10)} (UTC) from commit ${info.commit ?? 'unknown'}${info.dirty ? ' with uncommitted changes' : ''}.`,
  ]
  if (skippedTests) lines.push('', '**Built with --skip-tests: the tests and the packed-app checks did not run.**')
  lines.push('', since ? `## Changes since ${since}` : `## Last ${limit} changes (no earlier release tag)`, '')
  if (!commits.length) lines.push('- No changes.')
  for (const c of commits) lines.push(`- ${c.subject} (${c.hash})`)
  return `${lines.join('\n')}\n`
}

/**
 * SHA-256 of a file, as hex.
 * @param {string} file
 * @returns {Promise<string>}
 */
export function sha256File(file) {
  return new Promise((resolve, reject) => {
    const hash = createHash('sha256')
    createReadStream(file).on('data', (chunk) => hash.update(chunk)).on('error', reject).on('end', () => resolve(hash.digest('hex')))
  })
}

/**
 * release/SHA256SUMS.txt, in the format `shasum -a 256 -c SHA256SUMS.txt` checks.
 * @param {Array<{ name: string, sha256: string }>} files
 */
export function sha256Sums(files) {
  return files.map((f) => `${f.sha256}  ${f.name}`).join('\n') + '\n'
}

/**
 * release/CHECKLIST.txt: what only a person can check on the built app.
 * @param {{ version: string, info: BuildInfo }} options
 */
export function checklistText({ version, info }) {
  return `Spreads ${version} (commit ${info.commit ?? 'unknown'}${info.dirty ? ', uncommitted changes' : ''}, built ${info.date.slice(0, 10)} UTC)
Hand checks for the installed app. Tick each box when it passes.

Install first: npm run install:mac   (copies release/mac-arm64/Spreads.app to /Applications)

[ ] 1. First open: in Finder, right-click Spreads in Applications › Open, then Open in the
       warning. (The app is ad-hoc signed, not notarised; a double-click the first time is refused.)
       After that, a normal double-click works.
[ ] 2. Double-click a .sheet file in Finder: it opens in Spreads (not another app), in a new window,
       with its name in the title.
[ ] 3. Keychain: the first time Spreads stores or reads a key, macOS asks:
         "Spreads wants to use your confidential information stored in "Spreads Safe Storage" in
         your keychain."
       Check the wording names Spreads and "Spreads Safe Storage", type your login password and
       choose Always Allow. It should not ask again on the next launch.
[ ] 4. Spreads › Settings… (⌘,): enter your own Claude API key (and market data key if you use
       one) yourself, Save, then press each Test button: both say OK. "In use" shows
       "API key in the Keychain".
[ ] 5. Quit with unsaved work: type in a cell, press ⌘Q. Spreads asks to save; Cancel keeps the
       window, Don't Save quits.
[ ] 6. Dock menu: right-click the Dock icon: New Window and recent files are there and work.
       Spreads › About Spreads shows the version (${version}) and commit (${info.commit ?? 'unknown'}).
[ ] 7. No offline badge: the desktop app has no service worker, so the web app's
       "Available offline" badge never appears in the status bar.
`
}
