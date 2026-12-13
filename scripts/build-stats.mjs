// @ts-check
/**
 * Build size statistics (docs/performance.md).
 *
 * As a Vite plugin (`buildStats()` in vite.config.ts) it writes `dist/.vite/chunk-stats.json` after every
 * production build: each JavaScript chunk with its size, whether it is the entry, the chunks it imports
 * statically and dynamically, and the bytes each source module contributes. Worker bundles are built
 * separately by Vite and are listed by file size only.
 *
 * As a script it prints a summary of that file and checks the size budget:
 *
 *   node scripts/build-stats.mjs            # summary + budget check (exit 1 when over budget)
 *   node scripts/build-stats.mjs --modules  # also the 40 biggest modules of the startup chunks
 *
 * "Start-up JavaScript" is what the browser must download and run before the grid is editable: the entry
 * chunk (the app shell) and its static imports, plus the grid chunk (the one holding src/univer/setup.ts,
 * which the shell imports at once) and its static imports. The budgets below fail the build when the entry
 * chunk, the start-up JavaScript or the formula worker grows past them (docs/performance.md).
 */
import { existsSync, readdirSync, readFileSync, statSync } from 'node:fs'
import { dirname, join, resolve } from 'node:path'
import { fileURLToPath } from 'node:url'

/** Entry chunk (index-*.js, the app shell) alone. */
export const ENTRY_BUDGET = 3 * 1024 * 1024
/** All JavaScript needed before the grid is editable (see above). */
export const STARTUP_BUDGET = 9 * 1024 * 1024
/** The formula worker bundle (src/univer/worker.ts), started in parallel with the grid. */
export const WORKER_BUDGET = 4 * 1024 * 1024
/** The module that starts the grid; its chunk is loaded by the shell straight away. */
const GRID_MODULE = 'src/univer/setup.ts'

const root = resolve(dirname(fileURLToPath(import.meta.url)), '..')
const STATS = join(root, 'dist', '.vite', 'chunk-stats.json')

/** Shortens a module id to a readable package or source path. @param {string} id */
function shortId(id) {
  const clean = id.replace(/\?.*$/, '').replace(/^\0/, '')
  const nm = clean.lastIndexOf('node_modules/')
  if (nm >= 0) {
    const rest = clean.slice(nm + 'node_modules/'.length).split('/')
    return rest[0].startsWith('@') ? `${rest[0]}/${rest[1]}` : rest[0]
  }
  return clean.startsWith(root) ? clean.slice(root.length + 1) : clean
}

/** @returns {import('vite').Plugin} */
export function buildStats() {
  return {
    name: 'build-stats',
    apply: 'build',
    generateBundle(_options, bundle) {
      /** @type {any[]} */
      const chunks = []
      for (const item of Object.values(bundle)) {
        if (item.type !== 'chunk') continue
        /** @type {Record<string, number>} */
        const modules = {}
        for (const [id, info] of Object.entries(item.modules)) {
          if (!info.renderedLength) continue
          const key = shortId(id)
          modules[key] = (modules[key] ?? 0) + info.renderedLength
        }
        chunks.push({
          file: item.fileName,
          size: Buffer.byteLength(item.code),
          isEntry: item.isEntry,
          isDynamicEntry: item.isDynamicEntry,
          imports: item.imports,
          dynamicImports: item.dynamicImports,
          modules,
        })
      }
      // Worker bundles and other assets are only known by name here; their sizes are read from disk afterwards.
      this.emitFile({ type: 'asset', fileName: '.vite/chunk-stats.json', source: JSON.stringify({ chunks }, null, 1) })
    },
  }
}

/** @param {number} n */
const mb = (n) => `${(n / 1024 / 1024).toFixed(2)} MB`

/** Reads the stats of the last build: chunks, the startup set, worker bundles. */
export function readStats(file = STATS) {
  if (!existsSync(file)) throw new Error(`${file} not found: run \`npm run build\` first.`)
  /** @type {{ chunks: Array<{ file: string; size: number; isEntry: boolean; isDynamicEntry: boolean; imports: string[]; dynamicImports: string[]; modules: Record<string, number> }> }} */
  const stats = JSON.parse(readFileSync(file, 'utf8'))
  const byFile = new Map(stats.chunks.map((c) => [c.file, c]))
  const entry = stats.chunks.find((c) => c.isEntry && /(^|\/)index-[\w-]+\.js$/.test(c.file)) ?? stats.chunks.find((c) => c.isEntry)
  if (!entry) throw new Error('No entry chunk in the build stats.')
  /** The entry and the grid chunk with everything they import statically, transitively. */
  const grid = stats.chunks.find((c) => GRID_MODULE in c.modules)
  const startup = new Set()
  const queue = [entry.file, ...(grid ? [grid.file] : [])]
  while (queue.length) {
    const next = /** @type {string} */ (queue.pop())
    if (startup.has(next)) continue
    startup.add(next)
    queue.push(...(byFile.get(next)?.imports ?? []))
  }
  const assets = join(dirname(dirname(file)), 'assets')
  const files = existsSync(assets) ? readdirSync(assets) : []
  const sizeOf = (/** @type {string} */ name) => statSync(join(assets, name)).size
  // Worker bundles are built apart from the main graph: JavaScript files that are not chunks of it.
  const chunkFiles = new Set(stats.chunks.map((c) => c.file.replace(/^assets\//, '')))
  const workers = files.filter((f) => f.endsWith('.js') && !chunkFiles.has(f)).map((f) => ({ file: f, size: sizeOf(f) }))
  const totalJs = files.filter((f) => f.endsWith('.js')).reduce((sum, f) => sum + sizeOf(f), 0)
  const startupChunks = [...startup].map((f) => /** @type {typeof entry} */ (byFile.get(f)))
  return {
    chunks: stats.chunks,
    entry,
    grid: grid ?? null,
    startup: startupChunks,
    startupSize: startupChunks.reduce((sum, c) => sum + c.size, 0),
    workers,
    formulaWorker: workers.find((w) => /^worker-[\w-]+\.js$/.test(w.file)) ?? null,
    totalJs,
  }
}

/**
 * Files the service worker must precache for the app to start offline whatever their size (paths as in
 * the precache manifest, e.g. `assets/setup-AbC.js`): the start-up chunks and the formula worker.
 */
export function startupFiles(file = STATS) {
  const stats = readStats(file)
  return new Set([...stats.startup.map((c) => c.file), ...(stats.formulaWorker ? [`assets/${stats.formulaWorker.file}`] : [])])
}

/** Budget failures for the last build (empty when it is within budget). */
export function budgetProblems(stats = readStats()) {
  const problems = []
  if (stats.entry.size > ENTRY_BUDGET) problems.push(`entry chunk ${stats.entry.file} is ${mb(stats.entry.size)} (budget ${mb(ENTRY_BUDGET)})`)
  if (stats.startupSize > STARTUP_BUDGET) problems.push(`start-up JavaScript (shell + grid chunks) is ${mb(stats.startupSize)} (budget ${mb(STARTUP_BUDGET)})`)
  if (!stats.grid) problems.push(`no chunk contains ${GRID_MODULE}`)
  if (stats.formulaWorker && stats.formulaWorker.size > WORKER_BUDGET) problems.push(`formula worker ${stats.formulaWorker.file} is ${mb(stats.formulaWorker.size)} (budget ${mb(WORKER_BUDGET)})`)
  return problems
}

if (process.argv[1] && resolve(process.argv[1]) === fileURLToPath(import.meta.url)) {
  const stats = readStats()
  console.log(`entry chunk     ${stats.entry.file}  ${mb(stats.entry.size)}`)
  console.log(`start-up chunks ${stats.startup.length} files  ${mb(stats.startupSize)} (shell + grid, before the grid is editable)`)
  for (const c of stats.startup.filter((c) => c !== stats.entry).sort((a, b) => b.size - a.size)) console.log(`                ${c.file}  ${mb(c.size)}`)
  console.log(`all JavaScript  ${mb(stats.totalJs)} (${stats.chunks.length} chunks + ${stats.workers.length} files of worker builds)`)
  if (stats.formulaWorker) console.log(`formula worker  ${stats.formulaWorker.file}  ${mb(stats.formulaWorker.size)}`)
  for (const w of stats.workers.sort((a, b) => b.size - a.size).slice(0, 6)) if (w !== stats.formulaWorker) console.log(`worker build    ${w.file}  ${mb(w.size)}`)
  if (process.argv.includes('--modules')) {
    /** @type {Map<string, number>} */
    const sizes = new Map()
    for (const c of stats.startup) for (const [id, n] of Object.entries(c.modules)) sizes.set(id, (sizes.get(id) ?? 0) + n)
    const groups = new Map()
    for (const [id, n] of sizes) {
      const key = id.startsWith('src/') ? id.split('/').slice(0, 2).join('/') : id
      groups.set(key, (groups.get(key) ?? 0) + n)
    }
    console.log('\nbiggest contributors to the startup chunks (rendered, before minification):')
    for (const [id, n] of [...groups].sort((a, b) => b[1] - a[1]).slice(0, 40)) console.log(`  ${mb(n).padStart(9)}  ${id}`)
  }
  const problems = budgetProblems(stats)
  if (problems.length) {
    console.error(`\nSize budget exceeded:\n  ${problems.join('\n  ')}`)
    process.exit(1)
  }
  console.log('\nWithin the size budget.')
}
