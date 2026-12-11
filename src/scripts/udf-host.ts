/**
 * The sandbox worker that holds a workbook's custom functions, on the UI
 * thread. Loading replaces the worker (a clean global scope each time the
 * source changes); a call that runs too long terminates it, and the next call
 * starts a fresh one with the same scripts.
 */
import type { MainToWorker, ScriptError, UdfInfo, UdfValue, WorkerToMain } from './protocol'
import type { WorkerFactory, WorkerLike } from './runner'

export interface UdfHostOptions {
  /** Per call; default 10 000 ms. */
  callTimeoutMs?: number
  /** A call failed: shown to the user. */
  onError?: (name: string, message: string) => void
}

export interface LoadResult {
  functions: UdfInfo[]
  errors: ScriptError[]
}

export class UdfHost {
  private worker: WorkerLike | null = null
  private scripts: Array<{ name: string; source: string }> = []
  private allowNetwork = false
  private ready: Promise<LoadResult> | null = null
  private requestId = 0
  private callId = 0
  private readonly calls = new Map<number, { name: string; resolve(value: UdfValue): void; reject(error: Error): void; timer: ReturnType<typeof setTimeout> }>()
  private readonly loads = new Map<number, (result: LoadResult) => void>()
  /** Last error message per function, for the editor and tooltips. */
  readonly lastErrors = new Map<string, string>()

  constructor(private readonly createWorker: WorkerFactory, private readonly options: UdfHostOptions = {}) {}

  /** Loads these scripts' custom functions into a fresh sandbox. */
  load(scripts: Array<{ name: string; source: string }>, allowNetwork: boolean): Promise<LoadResult> {
    this.scripts = scripts
    this.allowNetwork = allowNetwork
    this.lastErrors.clear()
    return this.start()
  }

  private start(): Promise<LoadResult> {
    this.stopWorker('The custom functions were reloaded.')
    if (!this.scripts.length) {
      this.ready = Promise.resolve({ functions: [], errors: [] })
      return this.ready
    }
    const worker = this.createWorker({ allowNetwork: this.allowNetwork })
    this.worker = worker
    worker.addEventListener('message', (event: MessageEvent<WorkerToMain>) => {
      if (this.worker !== worker) return
      const message = event.data
      if (message.type === 'udf-defined') {
        this.loads.get(message.requestId)?.({ functions: message.functions, errors: message.errors })
        this.loads.delete(message.requestId)
      } else if (message.type === 'udf-result') {
        const entry = this.calls.get(message.callId)
        if (!entry) return
        this.calls.delete(message.callId)
        clearTimeout(entry.timer)
        if (message.ok) entry.resolve(message.value)
        else {
          this.lastErrors.set(entry.name, message.error)
          this.options.onError?.(entry.name, message.error)
          entry.reject(new Error(message.error))
        }
      }
    })
    worker.addEventListener('error', (event: ErrorEvent) => {
      event.preventDefault?.()
      if (this.worker === worker) this.stopWorker(`The custom-function sandbox failed: ${event.message || 'unknown error'}`)
    })
    const requestId = ++this.requestId
    this.ready = new Promise<LoadResult>((resolve) => {
      this.loads.set(requestId, resolve)
      worker.postMessage({ type: 'udf-define', requestId, scripts: this.scripts, allowNetwork: this.allowNetwork } satisfies MainToWorker)
    })
    return this.ready
  }

  private stopWorker(reason: string): void {
    this.worker?.terminate()
    this.worker = null
    for (const [id, entry] of this.calls) {
      clearTimeout(entry.timer)
      entry.reject(new Error(reason))
      this.calls.delete(id)
    }
    for (const resolve of this.loads.values()) resolve({ functions: [], errors: [{ message: reason }] })
    this.loads.clear()
  }

  /** Runs one function in the sandbox. */
  async call(name: string, args: UdfValue[]): Promise<UdfValue> {
    if (!this.worker) await this.start()
    else await this.ready
    const worker = this.worker
    if (!worker) throw new Error('Custom functions are not loaded.')
    const timeoutMs = this.options.callTimeoutMs ?? 10_000
    return new Promise<UdfValue>((resolve, reject) => {
      const callId = ++this.callId
      const timer = setTimeout(() => {
        const message = `${name} took longer than ${Math.round(timeoutMs / 1000)} s and was stopped.`
        this.lastErrors.set(name, message)
        this.options.onError?.(name, message)
        this.calls.delete(callId)
        reject(new Error(message))
        // The function may be stuck in a loop: start over with a fresh worker on the next call.
        this.stopWorker(message)
      }, timeoutMs)
      this.calls.set(callId, { name, resolve, reject, timer })
      worker.postMessage({ type: 'udf-call', callId, name, args } satisfies MainToWorker)
    })
  }

  dispose(): void {
    this.stopWorker('Closed.')
    this.scripts = []
  }
}
