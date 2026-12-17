// `npm run desktop:pack` (after `vite build`): the self-contained Mac app in release/.
//
// 1. release/icon.icns (scripts/desktop-icon.mjs, macOS's own sips + iconutil).
// 2. .desktop-stage/ with only what runs (scripts/desktop-stage.mjs).
// 3. electron-builder --dir from the local Electron (`electronDist`): asar + asarUnpack, English
//    only, ad-hoc signature (`identity: "-"`), no notarisation. Every download electron-builder
//    could try is pointed at a closed local port, so a missing tool fails the build instead of
//    fetching anything.
// 4. release/Spreads-<version>-arm64.zip with ditto and release/Spreads-<version>-arm64.dmg with
//    hdiutil, both built into macOS. (electron-builder's own `zip` and `dmg` targets would first
//    download its 7-Zip and dmgbuild toolsets.)
// 5. A size report: release/pack-report.json and the console.
import { execFileSync, spawnSync } from 'node:child_process'
import { existsSync, mkdtempSync, readFileSync, rmSync, statSync, symlinkSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { dirname, join, resolve } from 'node:path'
import { fileURLToPath } from 'node:url'
import { stage } from './desktop-stage.mjs'

const root = resolve(dirname(fileURLToPath(import.meta.url)), '..')
const pkg = JSON.parse(readFileSync(join(root, 'package.json'), 'utf8'))
const name = pkg.build.productName
const app = join(root, 'release', 'mac-arm64', `${name}.app`)
const skipArchives = process.argv.includes('--no-archives')

/** @param {string} cmd @param {string[]} args @param {import('node:child_process').SpawnSyncOptions} [options] */
function run(cmd, args, options = {}) {
  const result = spawnSync(cmd, args, { cwd: root, stdio: 'inherit', ...options })
  if (result.status !== 0) throw new Error(`${cmd} ${args.join(' ')} failed (${result.status ?? result.signal})`)
}

/** Kilobytes on disk (du -sk). @param {string} path */
const kb = (path) => Number(execFileSync('du', ['-sk', path], { encoding: 'utf8' }).split('\t')[0])
const mb = (/** @type {number} */ k) => Math.round(k / 1024)

run(process.execPath, [join(root, 'scripts', 'desktop-icon.mjs')])
const { packages } = stage()
console.log(`staged ${packages.length} runtime packages: ${packages.join(', ')}`)

// No network: a closed port for every mirror electron-builder and @electron/get read.
const blocked = 'https://127.0.0.1:9/no-downloads/'
const env = { ...process.env, ELECTRON_BUILDER_BINARIES_MIRROR: blocked, ELECTRON_MIRROR: blocked, npm_config_electron_builder_binaries_mirror: blocked }
// Never a real signing identity, whatever the shell has.
for (const key of ['CSC_LINK', 'CSC_NAME', 'CSC_KEY_PASSWORD', 'APPLE_ID', 'APPLE_APP_SPECIFIC_PASSWORD', 'APPLE_TEAM_ID']) delete env[key]
rmSync(join(root, 'release', 'mac-arm64'), { recursive: true, force: true })
run(join(root, 'node_modules', '.bin', 'electron-builder'), ['--mac', '--dir', '--arm64', '--publish', 'never'], { env })
if (!existsSync(app)) throw new Error(`${app} was not built.`)

// The ad-hoc signature: electron-builder's (identity "-"), or codesign's if it left the app unsigned.
const signature = () => spawnSync('codesign', ['-dv', app], { encoding: 'utf8' }).stderr
if (!/Signature=adhoc/.test(signature())) run('codesign', ['--force', '--deep', '-s', '-', app])
run('codesign', ['--verify', '--deep', '--strict', app])
if (!/Signature=adhoc/.test(signature())) throw new Error('The app is not ad-hoc signed.')

const resources = join(app, 'Contents', 'Resources')
const frameworks = join(app, 'Contents', 'Frameworks')
const report = {
  app: app.slice(root.length + 1),
  appMB: mb(kb(app)),
  parts: {
    'Electron Framework': mb(kb(join(frameworks, 'Electron Framework.framework'))),
    'other frameworks and helpers': mb(kb(frameworks) - kb(join(frameworks, 'Electron Framework.framework'))),
    'app.asar': mb(kb(join(resources, 'app.asar'))),
    'app.asar.unpacked (WASM, DuckDB extensions)': mb(kb(join(resources, 'app.asar.unpacked'))),
  },
  runtimePackages: packages,
  /** @type {Record<string, number>} */
  archivesMB: {},
}

if (!skipArchives) {
  const base = join(root, 'release', `${name}-${pkg.version}-arm64`)
  rmSync(`${base}.zip`, { force: true })
  rmSync(`${base}.dmg`, { force: true })
  run('ditto', ['-c', '-k', '--sequesterRsrc', '--keepParent', app, `${base}.zip`])
  // The disk image: the app plus a link to /Applications to drag it onto.
  const folder = mkdtempSync(join(tmpdir(), 'spreads-dmg-'))
  try {
    run('ditto', [app, join(folder, `${name}.app`)])
    symlinkSync('/Applications', join(folder, 'Applications'))
    run('hdiutil', ['create', '-quiet', '-volname', name, '-srcfolder', folder, '-fs', 'HFS+', '-format', 'UDZO', '-ov', `${base}.dmg`])
  } finally {
    rmSync(folder, { recursive: true, force: true })
  }
  for (const ext of ['zip', 'dmg']) report.archivesMB[`${name}-${pkg.version}-arm64.${ext}`] = Math.round(statSync(`${base}.${ext}`).size / 1024 / 1024)
}

writeFileSync(join(root, 'release', 'pack-report.json'), `${JSON.stringify(report, null, 2)}\n`)
console.log(JSON.stringify(report, null, 2))
