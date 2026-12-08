#!/usr/bin/env node
/**
 * Downloads the DuckDB extensions the data features need (parquet, json) into
 * `public/duckdb-extensions`, so the app serves them from its own origin.
 *
 *   node scripts/fetch-duckdb-extensions.mjs
 *
 * Why: Parquet and JSON support are not compiled into DuckDB-WASM. The database
 * loads them on demand, by default from https://extensions.duckdb.org. When the
 * files are present under `public/duckdb-extensions/<duckdb version>/<platform>/`,
 * `src/data/db/engine.ts` points the database at this app's origin instead and
 * nothing is fetched from elsewhere at runtime.
 *
 * The files are DuckDB's own signed builds for the DuckDB version inside the
 * installed `@duckdb/duckdb-wasm`; the database verifies the signature when it
 * loads them. Re-run this after upgrading that package (the version is part of
 * the path, so a stale copy is simply not found and the default is used again).
 */
import { mkdir, writeFile } from 'node:fs/promises'
import { createRequire } from 'node:module'
import path from 'node:path'
import { fileURLToPath } from 'node:url'

const repo = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..')
const require = createRequire(import.meta.url)
const dist = path.dirname(require.resolve('@duckdb/duckdb-wasm/dist/duckdb-node-blocking.cjs'))
const duckdb = require('@duckdb/duckdb-wasm/dist/duckdb-node-blocking.cjs')

// Ask the installed build which DuckDB it is, rather than guessing from the package version.
const db = await duckdb.createDuckDB({
  mvp: { mainModule: path.join(dist, 'duckdb-mvp.wasm'), mainWorker: '' },
  eh: { mainModule: path.join(dist, 'duckdb-eh.wasm'), mainWorker: '' },
}, new duckdb.VoidLogger(), duckdb.NODE_RUNTIME)
await db.instantiate()
db.open({})
const connection = db.connect()
const version = String(connection.query('SELECT version() AS v').getChildAt(0).get(0))
connection.close()

const EXTENSIONS = ['parquet', 'json']
// The browser picks one of these two builds depending on WebAssembly exception support.
const PLATFORMS = ['wasm_eh', 'wasm_mvp']
const WASM_MAGIC = [0x00, 0x61, 0x73, 0x6d]

let failed = false
for (const platform of PLATFORMS) {
  for (const name of EXTENSIONS) {
    const relative = `${version}/${platform}/${name}.duckdb_extension.wasm`
    const url = `https://extensions.duckdb.org/${relative}`
    const target = path.join(repo, 'public', 'duckdb-extensions', relative)
    try {
      const response = await fetch(url)
      if (!response.ok) throw new Error(`HTTP ${response.status}`)
      const bytes = new Uint8Array(await response.arrayBuffer())
      if (!WASM_MAGIC.every((byte, i) => bytes[i] === byte)) throw new Error('not a WebAssembly file')
      await mkdir(path.dirname(target), { recursive: true })
      await writeFile(target, bytes)
      console.log(`${(bytes.length / 1e6).toFixed(1).padStart(6)} MB  public/duckdb-extensions/${relative}`)
    } catch (error) {
      failed = true
      console.error(`FAILED  ${url}: ${error.message}`)
    }
  }
}
process.exit(failed ? 1 : 0)
