// `npm run install:mac`: copies the built app (release/mac-arm64/Spreads.app) into /Applications,
// or into `--target <folder>`. Run it only when you want to install; nothing calls it for you.
//
// - Refuses while the installed copy is running (pgrep for its executable's path).
// - Replaces the old copy safely: the new one is copied next to it under a temporary name, the old
//   one is renamed "Spreads (previous).app", the new one renamed into place; the previous copy is
//   deleted only then. If anything fails, the previous copy is put back.
// - Never touches your data (~/Library/Application Support/Spreads or the older Spreadsheet
//   folder, the Keychain item, your workbooks).
// - Removes the quarantine mark from the copied app only (see the note it prints).
//
// Options: --target <folder> (default /Applications), --app <path.app> (default the release build).
import { execFileSync, spawnSync } from 'node:child_process'
import { existsSync, renameSync, rmSync, statSync } from 'node:fs'
import { basename, dirname, join, resolve } from 'node:path'
import { fileURLToPath } from 'node:url'

const root = resolve(dirname(fileURLToPath(import.meta.url)), '..')
const NAME = 'Spreads'

/** @param {string} text */
const escapeRegExp = (text) => text.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')

/**
 * The pids running the app at `appPath` (its main executable).
 * @param {string} appPath
 */
export function runningPids(appPath) {
  const exe = join(appPath, 'Contents', 'MacOS', basename(appPath, '.app'))
  const result = spawnSync('pgrep', ['-f', escapeRegExp(exe)], { encoding: 'utf8' })
  return result.stdout.split('\n').filter(Boolean).map(Number).filter((pid) => pid !== process.pid)
}

/**
 * Installs `source` as `<target>/Spreads.app`.
 * @param {{ source: string, target: string, log?: (line: string) => void, beforeSwap?: () => void }} options
 *   `beforeSwap` is for tests (a failure between moving the old copy aside and moving the new one in).
 * @returns {{ app: string, replaced: boolean }}
 */
export function installApp({ source, target, log = console.log, beforeSwap }) {
  if (!existsSync(source)) throw new Error(`${source} does not exist: build it first with \`npm run release:mac\` (or \`npm run desktop:pack\`).`)
  if (!existsSync(target) || !statSync(target).isDirectory()) throw new Error(`The target folder ${target} does not exist.`)
  const app = join(target, `${NAME}.app`)
  const previous = join(target, `${NAME} (previous).app`)
  const incoming = join(target, `.${NAME}.app.installing-${process.pid}`)

  const pids = runningPids(app)
  if (pids.length) throw new Error(`${NAME} is running from ${app} (pid ${pids.join(', ')}). Quit it first (${NAME} › Quit ${NAME}), then run this again.`)

  rmSync(incoming, { recursive: true, force: true })
  log(`Copying ${source} → ${incoming}`)
  // ditto keeps the bundle exactly (symlinks inside the frameworks, permissions, the signature).
  execFileSync('ditto', [source, incoming])

  const replaced = existsSync(app)
  try {
    if (replaced) {
      rmSync(previous, { recursive: true, force: true })
      renameSync(app, previous)
    }
    beforeSwap?.()
    renameSync(incoming, app)
  } catch (error) {
    rmSync(incoming, { recursive: true, force: true })
    if (replaced && !existsSync(app) && existsSync(previous)) renameSync(previous, app)
    throw error
  }
  if (replaced) rmSync(previous, { recursive: true, force: true })

  // A copy of the app that came from a download, AirDrop or a disk image another Mac made carries
  // com.apple.quarantine, and macOS then refuses to open an app that is not notarised. An app built
  // on this Mac normally has no such mark; this removes it from the installed copy only, if it is
  // there, and from nothing else.
  spawnSync('xattr', ['-dr', 'com.apple.quarantine', app], { stdio: 'ignore' })
  return { app, replaced }
}

if (process.argv[1] && resolve(process.argv[1]) === fileURLToPath(import.meta.url)) {
  const argv = process.argv.slice(2)
  const option = (/** @type {string} */ name) => {
    const i = argv.indexOf(name)
    if (i < 0) return undefined
    const value = argv[i + 1]
    if (!value || value.startsWith('--')) throw new Error(`${name} needs a value`)
    return value
  }
  try {
    for (const arg of argv) if (arg.startsWith('--') && !['--target', '--app'].includes(arg)) throw new Error(`Unknown option ${arg}. Options: --target <folder>, --app <path.app>`)
    const source = resolve(option('--app') ?? join(root, 'release', 'mac-arm64', `${NAME}.app`))
    const target = resolve(option('--target') ?? '/Applications')
    const { app, replaced } = installApp({ source, target })
    const verify = spawnSync('codesign', ['--verify', '--deep', '--strict', app], { encoding: 'utf8' })
    if (verify.status !== 0) throw new Error(`The installed copy fails its signature check:\n${verify.stderr}`)
    const version = spawnSync('plutil', ['-extract', 'CFBundleShortVersionString', 'raw', join(app, 'Contents', 'Info.plist')], { encoding: 'utf8' }).stdout.trim()
    console.log(`
Installed ${NAME} ${version || ''} at ${app}${replaced ? ' (replaced the old copy)' : ''}.
Your data was not touched: workbooks, settings and keys stay where they were.
The quarantine mark was removed from this copy only (an app built on this Mac usually has none;
a downloaded or AirDropped copy would, and macOS refuses to open it without notarisation).

First open: the app is ad-hoc signed, not notarised. The first time, in Finder right-click
${NAME} › Open, then click Open in the warning. After that it opens normally.`)
  } catch (error) {
    console.error(`install:mac: ${error instanceof Error ? error.message : String(error)}`)
    process.exit(1)
  }
}
