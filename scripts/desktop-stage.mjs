// Stages exactly what the packed desktop app needs at run time into `.desktop-stage/`, which
// electron-builder packs (package.json `build.directories.app`). Run by `npm run desktop:pack`
// after `vite build`.
//
// - package.json: a small one, with only the server's runtime dependencies.
// - electron/: the shell.
// - server/: the local server, without the Vite plugin, the development fakes and fixtures, the
//   relay (`npm run relay`, its own program) and docs. None of them is reachable from
//   server/index.mjs in production (the fakes need `dev: true`, which only the Vite plugin passes).
// - dist/: the built web app, without source maps.
// - build-info.json: the build stamp { version, commit, date, dirty } (scripts/lib/release.mjs),
//   read by the About panel.
// - node_modules/: real copies (never links) of RUNTIME_DEPENDENCIES and everything they depend on,
//   found by Node's own lookup from each package's folder; optional dependencies that are not
//   installed are skipped.
//
// scripts/packed-deps-check.mjs checks the packed result: every import of every server and
// shell file resolves inside the app.
import { cpSync, existsSync, mkdirSync, readFileSync, realpathSync, rmSync, writeFileSync } from 'node:fs'
import { dirname, join, relative, resolve, sep } from 'node:path'
import { fileURLToPath } from 'node:url'
import { buildInfo } from './lib/release.mjs'

const root = resolve(dirname(fileURLToPath(import.meta.url)), '..')
export const STAGE = join(root, '.desktop-stage')

/** What server/** imports by name (checked by scripts/packed-deps-check.mjs). `pg` is loaded on first use. */
export const RUNTIME_DEPENDENCIES = ['@anthropic-ai/sdk', 'pg', 'ws']

/** Server files and folders that are for development or tests only, relative to server/. */
export const SERVER_EXCLUDES = [
  'vite-plugin.mjs',
  'fake.mjs',
  'fake-actions.mjs',
  'fake-review.mjs',
  'fake-tasks.mjs',
  'fake-variance.mjs',
  'edgar/fake.mjs',
  'edgar/fixtures',
  'market/providers/fake.mjs',
  'market/providers/fixtures',
  'relay',
]

/** Never in the package, wherever they are. */
const NEVER = [/\.map$/, /(^|\/)\.env(\.|$)/, /\.md$/i, /(^|\/)\.DS_Store$/, /\.test\.[cm]?[jt]sx?$/, /\.spec\.[cm]?[jt]sx?$/]

/** @param {string} rel path relative to the copied folder, with `/` */
const keep = (rel) => !NEVER.some((re) => re.test(rel))

/** @param {string} from @param {string} to @param {(rel: string) => boolean} [filter] */
function copyTree(from, to, filter = () => true) {
  cpSync(from, to, {
    recursive: true,
    dereference: true,
    filter: (src) => {
      const rel = relative(from, src).split(sep).join('/')
      return rel === '' || (keep(rel) && filter(rel))
    },
  })
}

/**
 * The folder of package `name` as Node would find it from `fromDir`: the nearest
 * `node_modules/<name>` going up. Null when it is not installed.
 * @param {string} name @param {string} fromDir
 */
function findPackage(name, fromDir) {
  let dir = fromDir
  for (;;) {
    const candidate = join(dir, 'node_modules', name)
    if (existsSync(join(candidate, 'package.json'))) return candidate
    const up = dirname(dir)
    if (up === dir) return null
    dir = up
  }
}

/**
 * Every package the runtime dependencies need, as `{ name, dir }` with `dir` the folder Node
 * finds from the project (top level) or from inside another package (nested copies come along
 * with their parent's folder).
 */
export function dependencyClosure() {
  /** @type {Map<string, { name: string, dir: string }>} keyed by the found folder */
  const found = new Map()
  /** @type {Array<{ name: string, from: string, optional: boolean }>} */
  const queue = RUNTIME_DEPENDENCIES.map((name) => ({ name, from: root, optional: false }))
  while (queue.length) {
    const { name, from, optional } = /** @type {{ name: string, from: string, optional: boolean }} */ (queue.shift())
    const dir = findPackage(name, from)
    if (!dir) {
      if (optional) continue
      throw new Error(`Runtime dependency "${name}" (needed from ${relative(root, from) || '.'}) is not installed.`)
    }
    if (found.has(dir)) continue
    found.set(dir, { name, dir })
    const pkg = JSON.parse(readFileSync(join(dir, 'package.json'), 'utf8'))
    const real = realpathSync(dir)
    for (const dep of Object.keys(pkg.dependencies ?? {})) queue.push({ name: dep, from: real, optional: false })
    for (const dep of Object.keys(pkg.optionalDependencies ?? {})) queue.push({ name: dep, from: real, optional: true })
  }
  return [...found.values()]
}

export function stage() {
  const dist = join(root, 'dist')
  if (!existsSync(join(dist, 'index.html'))) throw new Error('dist/ is missing: run `vite build` first.')
  rmSync(STAGE, { recursive: true, force: true })
  mkdirSync(STAGE, { recursive: true })

  const pkg = JSON.parse(readFileSync(join(root, 'package.json'), 'utf8'))
  /** @type {Record<string, string>} */
  const dependencies = {}
  for (const name of RUNTIME_DEPENDENCIES) dependencies[name] = pkg.dependencies[name]
  writeFileSync(join(STAGE, 'package.json'), `${JSON.stringify({
    name: pkg.name,
    productName: pkg.build?.productName,
    version: pkg.version,
    description: pkg.description,
    author: pkg.author ?? 'Spreads',
    license: 'UNLICENSED',
    private: true,
    type: pkg.type,
    main: pkg.main,
    dependencies,
  }, null, 2)}\n`)

  writeFileSync(join(STAGE, 'build-info.json'), `${JSON.stringify(buildInfo(root, pkg.version), null, 2)}\n`)

  copyTree(join(root, 'electron'), join(STAGE, 'electron'))
  copyTree(join(root, 'server'), join(STAGE, 'server'), (rel) => !SERVER_EXCLUDES.some((ex) => rel === ex || rel.startsWith(`${ex}/`)))
  copyTree(dist, join(STAGE, 'dist'))

  const modules = join(STAGE, 'node_modules')
  const packages = dependencyClosure()
  for (const { dir } of packages) {
    // Nested copies (`a/node_modules/b`) come with their parent's folder.
    const real = realpathSync(dir)
    const marker = `${sep}node_modules${sep}`
    const rel = real.slice(real.indexOf(marker) + marker.length)
    if (rel.includes(marker)) continue
    copyTree(real, join(modules, rel), (r) => !/\.[cm]?ts$/.test(r))
  }
  return { packages: packages.map((p) => p.name).sort() }
}

if (process.argv[1] && resolve(process.argv[1]) === fileURLToPath(import.meta.url)) {
  const { packages } = stage()
  console.log(`staged ${relative(root, STAGE)}/ with ${packages.length} runtime packages: ${packages.join(', ')}`)
}
