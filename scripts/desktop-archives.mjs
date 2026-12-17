// The downloadable archives of the packed app: release/Spreads-<version>-arm64.zip (ditto) and
// release/Spreads-<version>-arm64.dmg (hdiutil), both built into macOS. desktop-pack.mjs makes them
// right after packing; release:mac makes them last instead (with `desktop-pack --no-archives`), so
// they hold the app as checked and fused. Run on its own, it also updates release/pack-report.json.
import { spawnSync } from 'node:child_process'
import { existsSync, mkdtempSync, readFileSync, rmSync, statSync, symlinkSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { dirname, join, resolve } from 'node:path'
import { fileURLToPath } from 'node:url'

const root = resolve(dirname(fileURLToPath(import.meta.url)), '..')

/** @param {string} cmd @param {string[]} args */
function run(cmd, args) {
  const result = spawnSync(cmd, args, { cwd: root, stdio: 'inherit' })
  if (result.status !== 0) throw new Error(`${cmd} ${args.join(' ')} failed (${result.status ?? result.signal})`)
}

/** Makes both archives of release/mac-arm64/<name>.app; returns their sizes in MB by file name. */
export function makeArchives() {
  const pkg = JSON.parse(readFileSync(join(root, 'package.json'), 'utf8'))
  const name = pkg.build.productName
  const app = join(root, 'release', 'mac-arm64', `${name}.app`)
  if (!existsSync(app)) throw new Error(`${app} does not exist: run the pack step first.`)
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
  /** @type {Record<string, number>} */
  const sizes = {}
  for (const ext of ['zip', 'dmg']) sizes[`${name}-${pkg.version}-arm64.${ext}`] = Math.round(statSync(`${base}.${ext}`).size / 1024 / 1024)
  return sizes
}

if (process.argv[1] && resolve(process.argv[1]) === fileURLToPath(import.meta.url)) {
  const sizes = makeArchives()
  const reportFile = join(root, 'release', 'pack-report.json')
  if (existsSync(reportFile)) {
    const report = JSON.parse(readFileSync(reportFile, 'utf8'))
    report.archivesMB = sizes
    writeFileSync(reportFile, `${JSON.stringify(report, null, 2)}\n`)
  }
  console.log(JSON.stringify(sizes, null, 2))
}
