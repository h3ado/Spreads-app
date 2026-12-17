// `npm run release:mac`: builds, checks and packs Spreads for this Mac in one command, stopping at
// the first failure. There is no update server: a new release is this command run again, then
// `npm run install:mac`.
//
//  1. typecheck                      (tsc --noEmit)
//  2. unit tests                     (vitest run --maxWorkers=2)
//  3. vite build                     (dist/)
//  4. desktop smoke                  (scripts/desktop-smoke.mjs: the unpacked shell, file + Settings flows)
//  5. pack                           (scripts/desktop-pack.mjs --no-archives: release/mac-arm64/Spreads.app,
//                                     build-info.json inside the package)
//  6. packed dependencies            (scripts/packed-deps-check.mjs)
//  7. packed-app smoke               (scripts/packed-smoke.mjs)
//  8. fuses                          (scripts/desktop-fuses.mjs: after 6 and 7, which need RunAsNode and
//                                     --inspect; ad-hoc signed again)
//  9. fused-app smoke                (scripts/packed-smoke.mjs --fused: runs A and B on the fused app)
// 10. archives                       (scripts/desktop-archives.mjs: .zip and .dmg of the fused app)
// 11. no key in the package          (scripts/ai-check-dist.mjs --packed)
// then writes release/SHA256SUMS.txt, release/CHANGES.md (git log since the previous `v*` tag, or
// the last 50 commits) and release/CHECKLIST.txt (the hand checks).
//
// Options:
//   --bump patch|minor   raise the version in package.json first (default: keep it)
//   --skip-tests         quick local build: skips steps 1, 2, 4, 7 and 9 (never for an app you keep)
//
// It never creates git commits or tags; it prints the tag command to run yourself.
import { spawnSync } from 'node:child_process'
import { existsSync, readFileSync, writeFileSync } from 'node:fs'
import { dirname, join, resolve } from 'node:path'
import { fileURLToPath } from 'node:url'
import { changesMarkdown, changesSinceLastRelease, checklistText, bumpVersion, parseReleaseArgs, sha256File, sha256Sums } from './lib/release.mjs'

const root = resolve(dirname(fileURLToPath(import.meta.url)), '..')
const release = join(root, 'release')
const bin = (/** @type {string} */ name) => join(root, 'node_modules', '.bin', name)

let options
try {
  options = parseReleaseArgs(process.argv.slice(2))
} catch (error) {
  console.error(`release:mac: ${error instanceof Error ? error.message : String(error)}`)
  process.exit(2)
}

const pkgFile = join(root, 'package.json')
if (options.bump) {
  const text = readFileSync(pkgFile, 'utf8')
  const current = JSON.parse(text).version
  const next = bumpVersion(current, options.bump)
  // Only the version line changes, so the file keeps its formatting.
  writeFileSync(pkgFile, text.replace(/("version"\s*:\s*")[^"]+(")/, `$1${next}$2`))
  console.log(`release:mac: version ${current} → ${next} (package.json; commit it yourself)`)
}
const version = JSON.parse(readFileSync(pkgFile, 'utf8')).version
const name = JSON.parse(readFileSync(pkgFile, 'utf8')).build.productName
console.log(`release:mac: Spreads ${version}`)

if (options.skipTests) {
  const bar = '!'.repeat(78)
  console.warn(`\n${bar}\n!! --skip-tests: typecheck, unit tests, desktop smoke and packed-app smoke are SKIPPED.\n!! This build is for a quick local look only. Do not install it as your everyday app.\n${bar}\n`)
}

/** @type {Array<{ step: string, cmd: string, args: string[], test?: boolean }>} */
const steps = [
  { step: 'typecheck', cmd: bin('tsc'), args: ['--noEmit'], test: true },
  { step: 'unit tests', cmd: bin('vitest'), args: ['run', '--maxWorkers=2'], test: true },
  { step: 'vite build', cmd: bin('vite'), args: ['build'] },
  { step: 'desktop smoke', cmd: process.execPath, args: [join(root, 'scripts', 'desktop-smoke.mjs')], test: true },
  { step: 'pack', cmd: process.execPath, args: [join(root, 'scripts', 'desktop-pack.mjs'), '--no-archives'] },
  { step: 'packed dependencies', cmd: process.execPath, args: [join(root, 'scripts', 'packed-deps-check.mjs')] },
  { step: 'packed-app smoke', cmd: process.execPath, args: [join(root, 'scripts', 'packed-smoke.mjs')], test: true },
  { step: 'fuses', cmd: process.execPath, args: [join(root, 'scripts', 'desktop-fuses.mjs')] },
  { step: 'fused-app smoke', cmd: process.execPath, args: [join(root, 'scripts', 'packed-smoke.mjs'), '--fused'], test: true },
  { step: 'archives', cmd: process.execPath, args: [join(root, 'scripts', 'desktop-archives.mjs')] },
  { step: 'no key in the package', cmd: process.execPath, args: [join(root, 'scripts', 'ai-check-dist.mjs'), '--packed'] },
]

/** @type {Array<{ step: string, seconds: number | null }>} */
const timings = []
for (const { step, cmd, args, test } of steps) {
  if (test && options.skipTests) {
    timings.push({ step, seconds: null })
    continue
  }
  console.log(`\n=== release:mac: ${step} ===`)
  const started = Date.now()
  const result = spawnSync(cmd, args, { cwd: root, stdio: 'inherit' })
  const seconds = Math.round((Date.now() - started) / 100) / 10
  timings.push({ step, seconds })
  if (result.status !== 0) {
    console.error(`\nrelease:mac: FAILED at "${step}" (${result.status ?? result.signal}) after ${seconds} s. Nothing after it ran.`)
    process.exit(1)
  }
}

const base = `${name}-${version}-arm64`
const archives = [`${base}.dmg`, `${base}.zip`]
for (const file of archives) if (!existsSync(join(release, file))) throw new Error(`release/${file} was not made by the pack step.`)
const info = JSON.parse(readFileSync(join(root, '.desktop-stage', 'build-info.json'), 'utf8'))

const sums = []
for (const file of archives) sums.push({ name: file, sha256: await sha256File(join(release, file)) })
writeFileSync(join(release, 'SHA256SUMS.txt'), sha256Sums(sums))
const { since, commits } = changesSinceLastRelease(root)
writeFileSync(join(release, 'CHANGES.md'), changesMarkdown({ version, info, since, commits, skippedTests: options.skipTests }))
writeFileSync(join(release, 'CHECKLIST.txt'), checklistText({ version, info }))

console.log(`\n=== release:mac: done ===`)
for (const t of timings) console.log(`  ${t.seconds === null ? 'SKIPPED' : `${String(t.seconds).padStart(6)} s`}  ${t.step}`)
console.log(`
Spreads ${version} (commit ${info.commit ?? 'unknown'}${info.dirty ? ', with uncommitted changes' : ''})
  release/mac-arm64/${name}.app
  release/${archives[0]}
  release/${archives[1]}
  release/SHA256SUMS.txt   (check: cd release && shasum -a 256 -c SHA256SUMS.txt)
  release/CHANGES.md       (${commits.length} commit${commits.length === 1 ? '' : 's'} ${since ? `since ${since}` : 'listed; no earlier release tag'})
  release/CHECKLIST.txt    (hand checks)

Install:  npm run install:mac
Tag it:   ${info.dirty ? 'commit your changes first, then ' : ''}git tag -a v${version} -m "Spreads ${version}"${options.skipTests ? '\n\nBuilt with --skip-tests: run it again without that before you install it for everyday use.' : ''}`)
