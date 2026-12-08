#!/usr/bin/env node
/**
 * Generates sales-like test data for the big-data features: one CSV and, when the
 * Parquet extension can be loaded, the same rows as Parquet.
 *
 *   node scripts/make-test-data.mjs [--rows 5000000] [--out <folder>] [--no-parquet]
 *
 * Columns: date, region, product, rep, qty, price, amount, id.
 * The rows are deterministic (a seeded generator), so two runs give identical files
 * and totals can be compared between runs.
 *
 * Output goes to a folder OUTSIDE the repository (the system temp folder by default).
 * Generated data must never be committed.
 *
 * The Parquet file is written by DuckDB's Node build. Parquet support is not
 * compiled into DuckDB-WASM: the database downloads its `parquet` extension from
 * extensions.duckdb.org the first time, so that step needs a network connection.
 * Pass --no-parquet to skip it.
 */
import { createWriteStream } from 'node:fs'
import { mkdir, stat } from 'node:fs/promises'
import { createRequire } from 'node:module'
import os from 'node:os'
import path from 'node:path'
import { fileURLToPath } from 'node:url'

const args = process.argv.slice(2)
const option = (name, fallback) => {
  const at = args.indexOf(`--${name}`)
  return at >= 0 && args[at + 1] ? args[at + 1] : fallback
}
const rows = Number(option('rows', '5000000'))
const out = path.resolve(option('out', path.join(os.tmpdir(), 'spreadsheet-app-test-data')))
const wantParquet = !args.includes('--no-parquet')

const repo = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..')
if (out === repo || out.startsWith(repo + path.sep)) {
  console.error(`Refusing to write test data inside the repository (${out}). Choose a folder outside it with --out.`)
  process.exit(1)
}
if (!Number.isInteger(rows) || rows < 1) {
  console.error('--rows must be a positive whole number.')
  process.exit(1)
}

const REGIONS = ['North', 'South', 'East', 'West', 'Central']
const PRODUCTS = ['Widget', 'Gadget', 'Gizmo', 'Doohickey', 'Thingamajig', 'Whatsit', 'Sprocket', 'Flange', 'Bracket', 'Coupling', 'Gasket', 'Valve']
const PRICES = [9.99, 24.5, 13.25, 49, 7.75, 19.99, 3.5, 88, 5.25, 31.4, 2.1, 64.99]
const REPS = Array.from({ length: 40 }, (_, i) => `Rep ${String(i + 1).padStart(2, '0')}`)
const START = Date.UTC(2021, 0, 1)
const DAYS = 1461 // 2021-01-01 .. 2024-12-31

// mulberry32: small, fast and good enough for test data.
let seed = 0x5a1e5
function random() {
  seed = (seed + 0x6d2b79f5) | 0
  let t = Math.imul(seed ^ (seed >>> 15), 1 | seed)
  t = (t + Math.imul(t ^ (t >>> 7), 61 | t)) ^ t
  return ((t ^ (t >>> 14)) >>> 0) / 4294967296
}
const pick = (n) => Math.floor(random() * n)

await mkdir(out, { recursive: true })
const name = rows === 5_000_000 ? 'sales_5m' : `sales_${rows}`
const csvPath = path.join(out, `${name}.csv`)

const started = Date.now()
const stream = createWriteStream(csvPath)
const write = (text) => new Promise((resolve) => (stream.write(text) ? resolve() : stream.once('drain', resolve)))
await write('date,region,product,rep,qty,price,amount,id\n')
let totalAmount = 0
let buffer = ''
for (let i = 0; i < rows; i++) {
  const date = new Date(START + pick(DAYS) * 86_400_000).toISOString().slice(0, 10)
  const product = pick(PRODUCTS.length)
  const qty = 1 + pick(20)
  const price = PRICES[product]
  const amount = Math.round(qty * price * 100) / 100
  totalAmount += amount
  buffer += `${date},${REGIONS[pick(REGIONS.length)]},${PRODUCTS[product]},${REPS[pick(REPS.length)]},${qty},${price},${amount},ORD-${String(i + 1).padStart(8, '0')}\n`
  if (buffer.length > 1 << 20) {
    await write(buffer)
    buffer = ''
  }
}
await write(buffer)
await new Promise((resolve) => stream.end(resolve))
const csvSize = (await stat(csvPath)).size
console.log(`CSV      ${csvPath}  ${(csvSize / 1e6).toFixed(1)} MB, ${rows.toLocaleString('en-US')} rows, sum(amount) = ${totalAmount.toFixed(2)}  (${((Date.now() - started) / 1000).toFixed(1)} s)`)

if (wantParquet) {
  const t = Date.now()
  try {
    const require = createRequire(import.meta.url)
    const dist = path.dirname(require.resolve('@duckdb/duckdb-wasm/dist/duckdb-node-blocking.cjs'))
    const duckdb = require('@duckdb/duckdb-wasm/dist/duckdb-node-blocking.cjs')
    const db = await duckdb.createDuckDB({
      mvp: { mainModule: path.join(dist, 'duckdb-mvp.wasm'), mainWorker: '' },
      eh: { mainModule: path.join(dist, 'duckdb-eh.wasm'), mainWorker: '' },
    }, new duckdb.VoidLogger(), duckdb.NODE_RUNTIME)
    await db.instantiate()
    db.open({})
    const connection = db.connect()
    connection.query('LOAD parquet')
    db.registerFileURL('in.csv', csvPath, duckdb.DuckDBDataProtocol.NODE_FS, false)
    // In Node the database writes straight to the real file system, so the target is the final path.
    const parquetPath = path.join(out, `${name}.parquet`)
    connection.query(`COPY (SELECT * FROM read_csv('in.csv')) TO '${parquetPath.replace(/'/g, "''")}' (FORMAT parquet, COMPRESSION zstd)`)
    const bytes = { length: (await stat(parquetPath)).size }
    connection.close()
    console.log(`Parquet  ${parquetPath}  ${(bytes.length / 1e6).toFixed(1)} MB  (${((Date.now() - t) / 1000).toFixed(1)} s)`)
  } catch (error) {
    console.warn(`Parquet  not written: ${String(error?.message ?? error).split('\n')[0]}`)
    console.warn('         (DuckDB needs to download its parquet extension; check the network, or pass --no-parquet.)')
  }
}
process.exit(0)
