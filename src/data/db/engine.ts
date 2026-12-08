/**
 * The DuckDB-WASM instance: one database in its own Web Worker, started the first
 * time a data feature is used. This module is only ever reached through the lazy
 * runtime chunk, so neither the library nor the WebAssembly binary is in the
 * initial bundle.
 *
 * The worker script and the binary are imported with Vite's `?url`, which copies
 * them next to the app's own assets: they are served from this origin, as the
 * Content-Security-Policy requires, and no CDN is involved.
 *
 * Parquet and JSON are not compiled into DuckDB-WASM; they are extensions the
 * database loads on demand. `ensureExtension` loads them from this origin when the
 * app ships them (`public/duckdb-extensions`, see scripts/fetch-duckdb-extensions.mjs)
 * and otherwise from DuckDB's own extension repository. Automatic loading is switched
 * off, so nothing else is ever fetched, whatever a query asks for.
 */
import * as duckdb from '@duckdb/duckdb-wasm'
import ehWorker from '@duckdb/duckdb-wasm/dist/duckdb-browser-eh.worker.js?url'
import mvpWorker from '@duckdb/duckdb-wasm/dist/duckdb-browser-mvp.worker.js?url'
import ehWasm from '@duckdb/duckdb-wasm/dist/duckdb-eh.wasm?url'
import mvpWasm from '@duckdb/duckdb-wasm/dist/duckdb-mvp.wasm?url'
import type { CellScalar, Column } from '../model'
import { kindOfType } from '../model'
import { columnsOf, type QueryResult, rowsOf, toResult } from './rows'
import { inline, type Sql, sql } from './sql'

export type Connection = duckdb.AsyncDuckDBConnection

export type ExtensionName = 'parquet' | 'json'

export interface ProgressInfo {
  /** 0..1, or null when the database has not reported yet. */
  fraction: number | null
}

/** Where on-demand extensions came from, for the UI and for honest reporting. */
export type ExtensionOrigin = 'local' | 'remote'

const EXTENSION_FOLDER = 'duckdb-extensions'
const WASM_MAGIC = [0x00, 0x61, 0x73, 0x6d]

export class Engine {
  private readonly progressListeners = new Set<(info: ProgressInfo) => void>()
  private readonly extensions = new Map<ExtensionName, Promise<ExtensionOrigin>>()
  private fileSeq = 0
  private disposed = false

  private constructor(
    private readonly db: duckdb.AsyncDuckDB,
    private readonly worker: Worker,
    /** Connection for the engine's own bookkeeping statements. */
    private readonly main: Connection,
    readonly version: string,
    readonly platform: string,
  ) {
    // DuckDB reports query progress from the worker; the library keeps the listener list
    // internal, so it is reached through the instance.
    const handlers = (db as unknown as { _onExecutionProgress?: Array<(entry: { percentage: string | number }) => void> })._onExecutionProgress
    handlers?.push((entry) => {
      const percentage = Number(entry.percentage)
      const fraction = Number.isFinite(percentage) && percentage >= 0 ? Math.min(1, percentage / 100) : null
      this.progressListeners.forEach((listener) => listener({ fraction }))
    })
  }

  static async start(): Promise<Engine> {
    const bundle = await duckdb.selectBundle({
      mvp: { mainModule: mvpWasm, mainWorker: mvpWorker },
      eh: { mainModule: ehWasm, mainWorker: ehWorker },
    })
    // `?url` gives a path relative to the page in production builds; the worker needs absolute ones.
    const worker = new Worker(new URL(bundle.mainWorker!, document.baseURI))
    const db = new duckdb.AsyncDuckDB(new duckdb.VoidLogger(), worker)
    await db.instantiate(new URL(bundle.mainModule, document.baseURI).href)
    await db.open({
      // 64-bit integers and decimals arrive as doubles: cells are doubles anyway.
      query: { castBigIntToDouble: true, castDecimalToDouble: true },
    })
    const main = await db.connect()
    // Nothing is fetched unless this code asks for it by name.
    await main.query('SET autoinstall_known_extensions = false')
    await main.query('SET autoload_known_extensions = false')
    const info = await main.query('SELECT version() AS v')
    const version = String(info.getChildAt(0)?.get(0) ?? '')
    const platformRow = await main.query('PRAGMA platform')
    const platform = String(platformRow.getChildAt(0)?.get(0) ?? 'wasm_eh')
    return new Engine(db, worker, main, version, platform)
  }

  async dispose(): Promise<void> {
    if (this.disposed) return
    this.disposed = true
    this.progressListeners.clear()
    try {
      await this.db.terminate()
    } catch {
      this.worker.terminate()
    }
  }

  connect(): Promise<Connection> {
    return this.db.connect()
  }

  onProgress(listener: (info: ProgressInfo) => void): () => void {
    this.progressListeners.add(listener)
    return () => this.progressListeners.delete(listener)
  }

  // ---------------------------------------------------------------- queries

  /** Runs a statement and returns all of its rows. Meant for results known to be small. */
  async query(statement: Sql, connection: Connection = this.main): Promise<QueryResult> {
    if (statement.params.length === 0) return toResult(await connection.query(statement.text))
    const prepared = await connection.prepare(statement.text)
    try {
      return toResult(await prepared.query(...statement.params))
    } finally {
      await prepared.close()
    }
  }

  async exec(statement: Sql, connection: Connection = this.main): Promise<void> {
    await this.query(statement, connection)
  }

  /**
   * Runs a statement and hands its rows over batch by batch, so a large result is
   * never held as one JS array. Stops early when `onBatch` returns false.
   */
  async stream(statement: Sql, onBatch: (rows: CellScalar[][], columns: Column[]) => boolean | void | Promise<boolean | void>, connection: Connection = this.main): Promise<void> {
    const reader = await connection.send(inline(statement), true)
    try {
      for await (const batch of reader) {
        const keepGoing = await onBatch(rowsOf(batch), columnsOf(batch))
        if (keepGoing === false) {
          await connection.cancelSent()
          break
        }
      }
    } finally {
      await reader.cancel().catch(() => {})
    }
  }

  /**
   * Runs a long statement (an import) so that it can be cancelled: the database
   * works on it in slices and looks at its inbox in between.
   */
  async runCancellable(statement: Sql, connection: Connection, signal?: AbortSignal): Promise<void> {
    if (signal?.aborted) throw new DOMException('Cancelled', 'AbortError')
    const abort = () => void connection.cancelSent().catch(() => {})
    signal?.addEventListener('abort', abort)
    try {
      const reader = await connection.send(inline(statement), false)
      // Drain the (one-row) result so the statement completes.
      for await (const _batch of reader) void _batch
    } catch (error) {
      if (signal?.aborted) throw new DOMException('Cancelled', 'AbortError')
      throw error
    } finally {
      signal?.removeEventListener('abort', abort)
    }
    if (signal?.aborted) throw new DOMException('Cancelled', 'AbortError')
  }

  /** Column names and DuckDB types of a table or view. */
  async describe(relation: Sql, connection: Connection = this.main): Promise<Column[]> {
    const result = await this.query(sql`DESCRIBE SELECT * FROM ${relation}`, connection)
    return result.rows.map((row) => ({ name: String(row[0]), type: String(row[1]), kind: kindOfType(String(row[1])) }))
  }

  async count(relation: Sql, connection: Connection = this.main): Promise<number> {
    const result = await this.query(sql`SELECT CAST(count(*) AS DOUBLE) FROM ${relation}`, connection)
    return Number(result.rows[0]?.[0] ?? 0)
  }

  // ------------------------------------------------------------------ files

  /** A name for a registered file that cannot collide with another one. */
  fileName(extension: string): string {
    return `__file_${++this.fileSeq}.${extension.replace(/[^a-z0-9]/gi, '')}`
  }

  /** Makes a browser `File` readable by the database, in place: nothing is copied into memory. */
  async registerFile(name: string, file: File): Promise<void> {
    await this.db.registerFileHandle(name, file, duckdb.DuckDBDataProtocol.BROWSER_FILEREADER, true)
  }

  async registerBuffer(name: string, bytes: Uint8Array): Promise<void> {
    await this.db.registerFileBuffer(name, bytes)
  }

  async registerText(name: string, text: string): Promise<void> {
    await this.db.registerFileText(name, text)
  }

  /** Reads back a file the database wrote (an export). */
  async readFile(name: string): Promise<Uint8Array> {
    return this.db.copyFileToBuffer(name)
  }

  async dropFile(name: string): Promise<void> {
    try {
      await this.db.dropFile(name)
    } catch {
      // Not registered (any more).
    }
  }

  // ------------------------------------------------------------- extensions

  /**
   * Loads an on-demand extension once. Prefers a copy shipped with the app; falls
   * back to DuckDB's repository (the library's default) when there is none.
   */
  ensureExtension(name: ExtensionName): Promise<ExtensionOrigin> {
    let loading = this.extensions.get(name)
    if (!loading) {
      loading = this.loadExtension(name)
      this.extensions.set(name, loading)
      // A failed load (offline, blocked) may succeed later.
      loading.catch(() => this.extensions.delete(name))
    }
    return loading
  }

  /** Where each loaded extension came from. */
  async extensionOrigins(): Promise<Partial<Record<ExtensionName, ExtensionOrigin>>> {
    const out: Partial<Record<ExtensionName, ExtensionOrigin>> = {}
    for (const [name, loading] of this.extensions) {
      try {
        out[name] = await loading
      } catch {
        // Not loaded.
      }
    }
    return out
  }

  private async loadExtension(name: ExtensionName): Promise<ExtensionOrigin> {
    const repository = new URL(`${EXTENSION_FOLDER}`, document.baseURI).href
    const local = await this.hasLocalExtension(`${repository}/${this.version}/${this.platform}/${name}.duckdb_extension.wasm`)
    if (local) await this.main.query(inline(sql`SET custom_extension_repository = ${repository}`))
    else await this.main.query('RESET custom_extension_repository')
    // LOAD takes a bare name, which cannot be bound; `name` is one of two literals.
    await this.main.query(name === 'parquet' ? 'LOAD parquet' : 'LOAD json')
    return local ? 'local' : 'remote'
  }

  /** True when the app serves this extension itself (a dev server answers unknown paths with the page, so the content is checked). */
  private async hasLocalExtension(url: string): Promise<boolean> {
    try {
      const response = await fetch(url, { headers: { Range: 'bytes=0-3' }, cache: 'no-store' })
      if (!response.ok || !response.body) return false
      const reader = response.body.getReader()
      const { value } = await reader.read()
      void reader.cancel().catch(() => {})
      return !!value && WASM_MAGIC.every((byte, i) => value[i] === byte)
    } catch {
      return false
    }
  }
}
