// @ts-check
/**
 * Builds the hand-written service worker (src/sw/sw.ts) into dist/sw.js at the end of a
 * production build, once every other file is written, so it knows the build's files:
 *
 * - `__SW_PRECACHE__`: the app shell, cached on install: index.html, the start-up chunks (the
 *   entry and the grid with their static imports, from scripts/build-stats.mjs) and the formula
 *   worker, the files those import, every CSS file (small), the manifest and the icons.
 * - `__SW_WARM__`: the rest of the app's own JavaScript (lazily loaded dialogs, panels, file
 *   importers, the sandbox worker…), fetched into the runtime cache after activation, in the
 *   background. The big optional engines (Monaco, DuckDB, HiGHS, SheetJS, WebAssembly) are cached
 *   the first time they are used instead.
 * - `__SW_VERSION__`: a hash of every file name in the build plus the content of the files that
 *   are not content-hashed, so any change to the build gives a new worker (and an update toast).
 *
 * Used as a Vite plugin (vite.config.ts); `node scripts/sw-build.mjs` rebuilds dist/sw.js from an
 * existing build.
 */
import { createHash } from 'node:crypto'
import { existsSync, readdirSync, readFileSync, statSync } from 'node:fs'
import { dirname, join, relative, resolve, sep } from 'node:path'
import { fileURLToPath } from 'node:url'
import { readStats, startupFiles } from './build-stats.mjs'

const root = resolve(dirname(fileURLToPath(import.meta.url)), '..')

/** Every file under `dir`, as paths relative to it with forward slashes. @param {string} dir */
function walk(dir, base = dir) {
  /** @type {string[]} */
  const out = []
  for (const name of readdirSync(dir)) {
    const path = join(dir, name)
    if (statSync(path).isDirectory()) out.push(...walk(path, base))
    else out.push(relative(base, path).split(sep).join('/'))
  }
  return out
}

/** Relative imports of a built JavaScript file (`from"./x.js"`, `import("./x.js")`, `import"./x.js"`). @param {string} code */
function relativeImports(code, { dynamic = false } = {}) {
  const out = new Set()
  const re = dynamic ? /(?:\bfrom\s*|\bimport\s*\(?\s*)["'](\.\.?\/[^"'?#]+\.js)["']/g : /(?:\bfrom\s*|\bimport\s*)["'](\.\.?\/[^"'?#]+\.js)["']/g
  for (const m of code.matchAll(re)) out.add(m[1])
  return [...out]
}

/**
 * The precache and warm lists and the version for the build in `dist`.
 * @param {string} dist
 */
export function serviceWorkerLists(dist) {
  const files = walk(dist).filter((f) => !f.startsWith('.vite/') && f !== 'sw.js' && !f.endsWith('.map'))
  const has = new Set(files)
  const stats = readStats(join(dist, '.vite', 'chunk-stats.json'))
  /** Adds a JS file and, transitively, the files it imports statically. @param {Set<string>} set @param {string} file */
  const withImports = (set, file) => {
    const queue = [file]
    while (queue.length) {
      const next = /** @type {string} */ (queue.pop())
      if (set.has(next) || !has.has(next)) continue
      set.add(next)
      if (!next.endsWith('.js')) continue
      const code = readFileSync(join(dist, next), 'utf8')
      for (const rel of relativeImports(code)) queue.push(join(dirname(next), rel).split(sep).join('/'))
    }
  }
  const precache = new Set(['index.html'])
  for (const file of startupFiles(join(dist, '.vite', 'chunk-stats.json'))) withImports(precache, file)
  for (const f of files) {
    if (/^assets\/[^/]+\.css$/.test(f) || /^icons\/[\w.-]+$/.test(f) || f === 'manifest.webmanifest') precache.add(f)
  }
  // The rest of the app's own code (dialogs, panels, file importers, charts, the script and plugin
  // sandbox…), fetched in the background after install so the whole app works offline. Left to
  // runtime caching on first use: the big optional engines (Monaco and its TypeScript worker,
  // DuckDB, HiGHS, SheetJS) and every WebAssembly file.
  const HEAVY = /^monaco-editor|^@duckdb\/|^highs$|^xlsx$/
  const warm = new Set()
  for (const chunk of stats.chunks) {
    if (!Object.keys(chunk.modules).some((m) => HEAVY.test(m))) withImports(warm, chunk.file)
  }
  // The plugin directory's packages (small), so Browse Plugins… installs offline too.
  for (const f of files) if (/^plugins\/[\w.-]+\.saplugin\.json$/.test(f)) warm.add(f)
  for (const worker of stats.workers) {
    if (!/^(ts|editor|duckdb-[\w-]+)\.worker-/.test(worker.file)) withImports(warm, `assets/${worker.file}`)
  }
  for (const f of precache) warm.delete(f)
  const hash = createHash('sha256')
  for (const f of [...files].sort()) {
    hash.update(f)
    hash.update('\0')
    // Content-hashed files are identified by their names; the rest by their bytes.
    if (!/^assets\//.test(f) || !/-[A-Za-z0-9_-]{8,}\.[a-z0-9]+$/.test(f)) hash.update(readFileSync(join(dist, f)))
  }
  // The worker's own code too, so a change to it gives new cache names.
  for (const f of readdirSync(join(root, 'src', 'sw')).sort()) hash.update(readFileSync(join(root, 'src', 'sw', f)))
  const version = hash.digest('hex').slice(0, 16)
  return { precache: [...precache].sort(), warm: [...warm].sort(), version }
}

/** Builds dist/sw.js from src/sw/sw.ts with the lists filled in. @param {string} dist */
export async function buildServiceWorker(dist) {
  const { precache, warm, version } = serviceWorkerLists(dist)
  const { build } = await import('vite')
  await build({
    configFile: false,
    logLevel: 'warn',
    root,
    define: {
      __SW_VERSION__: JSON.stringify(version),
      __SW_PRECACHE__: JSON.stringify(precache),
      __SW_WARM__: JSON.stringify(warm),
    },
    build: {
      outDir: dist,
      emptyOutDir: false,
      copyPublicDir: false,
      target: 'es2020',
      minify: true,
      sourcemap: false,
      lib: { entry: join(root, 'src', 'sw', 'sw.ts'), formats: ['iife'], name: 'saServiceWorker', fileName: () => 'sw.js' },
    },
  })
  return { precache, warm, version }
}

/** @returns {import('vite').Plugin} */
export function serviceWorker() {
  /** @type {string} */
  let outDir = join(root, 'dist')
  return {
    name: 'service-worker',
    apply: 'build',
    configResolved(config) {
      outDir = resolve(config.root, config.build.outDir)
    },
    async closeBundle() {
      // Only the app's own build (it writes the chunk stats); not the nested builds of workers.
      if (!existsSync(join(outDir, '.vite', 'chunk-stats.json')) || !existsSync(join(outDir, 'index.html'))) return
      const { precache, warm, version } = await buildServiceWorker(outDir)
      const bytes = precache.reduce((sum, f) => sum + statSync(join(outDir, f)).size, 0)
      console.log(`service worker  sw.js  version ${version}: ${precache.length} files precached (${(bytes / 1048576).toFixed(2)} MB), ${warm.length} warmed after install`)
    },
  }
}

if (process.argv[1] && resolve(process.argv[1]) === fileURLToPath(import.meta.url)) {
  const result = await buildServiceWorker(join(root, 'dist'))
  console.log(`dist/sw.js version ${result.version}: ${result.precache.length} precached, ${result.warm.length} warm`)
}
