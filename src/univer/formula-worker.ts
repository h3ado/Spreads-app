/**
 * The formula Web Worker (./worker.ts), started as early as possible: the app shell calls
 * `startFormulaWorker()` while the grid's chunk is still downloading, so the worker's own bundle
 * (Univer's formula engine and every function) downloads and starts in parallel instead of after
 * the grid (docs/performance.md). Univer's RPC handshake is started by the UI thread
 * (`ChannelClient` asks the worker to announce itself), so a worker that is ready first loses nothing.
 */
import { watchWorker } from '../diagnostics'

let early: Worker | null = null

function create(): Worker {
  const worker = new Worker(new URL('./worker.ts', import.meta.url), { type: 'module' })
  // Its `error` and `messageerror` events go to the local error log (src/diagnostics).
  watchWorker(worker)
  return worker
}

/** Starts the worker now (once); the grid takes it over with `takeFormulaWorker`. */
export function startFormulaWorker(): void {
  if (typeof Worker !== 'undefined') early ??= create()
}

/** The worker started early, or a new one. Each call after the first gives a new worker. */
export function takeFormulaWorker(): Worker {
  const worker = early ?? create()
  early = null
  return worker
}
