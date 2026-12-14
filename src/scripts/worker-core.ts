/**
 * The script sandbox's side of the conversation with the main thread: runs a
 * script against the workbook client, loads and calls custom functions.
 * `scope` is the worker's global (a `vm` context in tests), `post` sends to
 * the main thread. Lockdown happens before the first user code runs.
 */
import { createPluginRuntime, type PluginRuntimeInWorker } from '../plugins/worker'
import { Workbook, type Transport } from './client'
import { formatValue, javascriptLanguage, type ScriptConsole, ScriptFailure, type LoadedFunctions, type ScriptLanguage } from './languages'
import type { MainToWorker, WorkerToMain } from './protocol'
import { type Compiler, lockdown } from './sandbox'

/** Output lines one run may send; more are dropped with a note. */
const MAX_CONSOLE_LINES = 5000

interface Pending {
  promise: TrackedPromise<unknown>
  resolve(value: unknown): void
  reject(error: unknown): void
  stack?: string
}

/** A promise that knows whether the script ever looked at it (awaited, then, catch). */
class TrackedPromise<T> extends Promise<T> {
  observed = false
  failed: unknown = null
  /** Set while the sandbox itself attaches a handler, which is not the script looking. */
  static quiet = false
  static get [Symbol.species]() {
    return Promise
  }
  override then<A = T, B = never>(onfulfilled?: ((value: T) => A | PromiseLike<A>) | null, onrejected?: ((reason: unknown) => B | PromiseLike<B>) | null): Promise<A | B> {
    if (!TrackedPromise.quiet) this.observed = true
    return super.then(onfulfilled, onrejected)
  }
}

export function startSandbox(scope: typeof globalThis, post: (message: WorkerToMain) => void): { receive(message: MainToWorker): void } {
  let language: ScriptLanguage | null = null
  let compiler: Compiler | null = null
  const ensureLanguage = (allowNetwork: boolean) => {
    // Lockdown happens once per worker, with the network choice of the first message.
    compiler ??= lockdown(scope as never, { allowNetwork })
    language ??= javascriptLanguage(compiler)
    return language
  }
  let plugin: PluginRuntimeInWorker | null = null
  let nextId = 0
  const pending = new Map<number, Pending>()
  const calls: TrackedPromise<unknown>[] = []
  let drained: (() => void) | null = null
  let lines = 0
  let functions: LoadedFunctions | null = null

  const makeConsole = (): ScriptConsole => {
    const send = (level: 'log' | 'info' | 'warn' | 'error') => (...args: unknown[]) => {
      lines++
      if (lines > MAX_CONSOLE_LINES) {
        if (lines === MAX_CONSOLE_LINES + 1) post({ type: 'console', level: 'warn', text: `More than ${MAX_CONSOLE_LINES} lines of output; the rest is not shown.` })
        return
      }
      post({ type: 'console', level, text: args.map(formatValue).join(' ') })
    }
    return { log: send('log'), info: send('info'), warn: send('warn'), error: send('error') }
  }

  const transport: Transport = {
    bind(token, spec, stack) {
      post({ type: 'bind', token, spec, stack })
    },
    call(op, target, args, stack) {
      const id = ++nextId
      let resolve!: (value: unknown) => void
      let reject!: (error: unknown) => void
      const promise = new TrackedPromise<unknown>((res, rej) => {
        resolve = res
        reject = rej
      })
      pending.set(id, { promise, resolve, reject, stack })
      calls.push(promise)
      post({ type: 'call', id, op, target, args, stack })
      return promise
    },
  }

  const settle = (id: number, ok: boolean, value: unknown) => {
    const entry = pending.get(id)
    if (!entry) return
    pending.delete(id)
    if (ok) entry.resolve(value)
    else {
      const error = new Error(String(value)) as Error & { scriptStack?: string }
      error.scriptStack = entry.stack
      entry.promise.failed = error
      // Rejections nobody awaited are reported at the end of the run, not as unhandled rejections.
      TrackedPromise.quiet = true
      try {
        entry.promise.then(undefined, () => {})
      } finally {
        TrackedPromise.quiet = false
      }
      entry.reject(error)
    }
    if (!pending.size && drained) drained()
  }

  const allSettled = () => (pending.size ? new Promise<void>((resolve) => { drained = resolve }) : Promise.resolve())

  /** Plugins: waits for the calls made so far; the first failed one nobody looked at, or null. */
  let checkedCalls = 0
  const settleCalls = async (): Promise<unknown> => {
    await allSettled()
    const fresh = calls.slice(checkedCalls)
    checkedCalls = calls.length
    // Keep the list from growing for the life of a long-lived plugin worker.
    if (calls.length > 10_000) {
      calls.length = 0
      checkedCalls = 0
    }
    return fresh.find((call) => call.failed && !call.observed)?.failed ?? null
  }

  const run = async (message: Extract<MainToWorker, { type: 'run' }>) => {
    const lang = ensureLanguage(message.allowNetwork)
    const console = makeConsole()
    const workbook = new Workbook(transport)
    try {
      const result = await lang.run({ name: message.name, source: message.source }, { workbook, console })
      await allSettled()
      // A write the script did not await can still have failed.
      const missed = calls.find((call) => call.failed && !call.observed)
      if (missed) throw missed.failed
      post({ type: 'done', runId: message.runId, ok: true, result })
    } catch (error) {
      await allSettled()
      const detail = error instanceof ScriptFailure ? error.detail : lang.describeError(error, message.name)
      post({ type: 'done', runId: message.runId, ok: false, error: detail })
    }
  }

  return {
    receive(message) {
      switch (message.type) {
        case 'run':
          void run(message)
          break
        case 'result':
          settle(message.id, message.ok, message.ok ? message.value : message.error)
          break
        case 'udf-define': {
          const lang = ensureLanguage(message.allowNetwork)
          void lang.loadFunctions(message.scripts, { console: makeConsole() }).then((loaded) => {
            functions = loaded
            post({ type: 'udf-defined', requestId: message.requestId, functions: loaded.infos, errors: loaded.errors })
          }, (error) => post({ type: 'udf-defined', requestId: message.requestId, functions: [], errors: [{ message: String(error) }] }))
          break
        }
        case 'plugin-load': {
          if (plugin) {
            post({ type: 'plugin-loaded', requestId: message.requestId, functions: [], errors: [], failed: { message: 'This sandbox already holds a plugin.' } })
            break
          }
          const lang = ensureLanguage(message.allowNetwork)
          plugin = createPluginRuntime({
            compiler: compiler!,
            post,
            makeConsole,
            newWorkbook: () => new Workbook(transport),
            settle: settleCalls,
            describeError: (error, name) => lang.describeError(error, name),
          })
          void plugin.load(message.plugin).then((loaded) => {
            functions = loaded.functions
            post({ type: 'plugin-loaded', requestId: message.requestId, functions: loaded.functions.infos, errors: loaded.errors })
          }, (error) => post({ type: 'plugin-loaded', requestId: message.requestId, functions: [], errors: [], failed: error instanceof ScriptFailure ? error.detail : { message: String(error) } }))
          break
        }
        case 'plugin-invoke': {
          const runtime = plugin
          if (!runtime) {
            post({ type: 'plugin-done', invokeId: message.invokeId, ok: false, error: { message: 'The plugin is not loaded.' } })
            break
          }
          void runtime.invoke(message.kind, message.target, message.event).then((outcome) => post({ type: 'plugin-done', invokeId: message.invokeId, ...outcome }))
          break
        }
        case 'udf-call': {
          const loaded = functions
          if (!loaded) {
            post({ type: 'udf-result', callId: message.callId, ok: false, error: 'Custom functions are not loaded.' })
            break
          }
          loaded.call(message.name, message.args).then(
            (value) => post({ type: 'udf-result', callId: message.callId, ok: true, value: value as never }),
            (error) => post({ type: 'udf-result', callId: message.callId, ok: false, error: error instanceof Error ? error.message : String(error) }),
          )
          break
        }
      }
    },
  }
}
