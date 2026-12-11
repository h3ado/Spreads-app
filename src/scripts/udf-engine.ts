/**
 * Custom functions written in scripts (`@customfunction`), as the formula
 * engine sees them. Loaded on both threads like every custom function (see
 * src/functions/index.ts), so this file stays free of DOM and UI imports.
 *
 * The functions themselves never run here: each call is sent to the script
 * sandbox (a separate worker owned by the UI thread, src/scripts/udf-host.ts).
 * The formula worker reaches the UI thread over a private MessagePort, as
 * =AI() does (src/ai/formula.ts); the UI thread forwards to the sandbox.
 *
 * Sync or async: UDFs are registered as ASYNC functions. Univer's engine
 * awaits async functions during a calculation (FunctionNode.executeAsync), so
 * a formula shows its result in the same recalculation, with no
 * #GETTING_DATA step and no cache to go stale. The cost is a round trip per
 * call (formula worker -> UI thread -> sandbox and back, well under a
 * millisecond each); thousands of UDF cells take a second or two to
 * recalculate. A call that takes longer than the per-call limit, or throws,
 * gives #VALUE! and the message is shown to the user by the UI thread.
 */
import type { BaseValueObject, FunctionVariantType } from '@univerjs/engine-formula'
import { AstTreeBuilder, AsyncObject, BaseFunction, IFunctionService } from '@univerjs/engine-formula'
import type { FUniver, IDisposable, Injector } from '@univerjs/presets'
import { cells, error, ErrorType, fromPrimitive, grid, isError } from '../functions/helpers'
import type { UdfInfo, UdfValue } from './protocol'

const PORT_MESSAGE = 'spreadsheet-app.udf.port'

type PortMessage =
  | { type: 'define'; functions: UdfInfo[] }
  | { type: 'defined'; names: string[]; clashes: string[] }
  | { type: 'call'; callId: number; name: string; args: UdfValue[] }
  | { type: 'result'; callId: number; ok: true; value: UdfValue }
  | { type: 'result'; callId: number; ok: false; error: string }

export type UdfCaller = (name: string, args: UdfValue[]) => Promise<UdfValue>

/** How this thread reaches the sandbox: directly on the UI thread, over the port in the formula worker. */
let caller: UdfCaller | null = null

/** The class every script function is registered as; one instance per name. */
export class ScriptFunction extends BaseFunction {
  override minParams = 0
  override maxParams = 255

  constructor(name: string, info?: UdfInfo) {
    super(name as never)
    if (info) {
      const variadic = info.params.some((p) => p.type === 'any[]' && p.optional)
      this.minParams = info.params.filter((p) => !p.optional).length
      this.maxParams = variadic ? 255 : info.params.length
    }
  }

  override isAsync(): boolean {
    return true
  }

  override calculate(...variants: FunctionVariantType[]): BaseValueObject {
    const args: UdfValue[] = []
    for (const variant of variants) {
      const rows = cells(variant)
      for (const row of rows) for (const value of row) if (isError(value) && rows.length === 1 && row.length === 1) return value
      const plain = rows.map((row) => row.map((value) => {
        if (value.isNull()) return null
        if (value.isError()) return String(value.getValue())
        const v = value.getValue()
        return typeof v === 'number' || typeof v === 'string' || typeof v === 'boolean' ? v : String(v)
      }))
      args.push(plain.length === 1 && plain[0].length === 1 ? plain[0][0] : plain)
    }
    const call = caller
    if (!call) return error(ErrorType.VALUE)
    const promise = call(String(this.name), args).then(toValueObject, () => error(ErrorType.VALUE))
    return new AsyncObject(promise) as unknown as BaseValueObject
  }
}

function toValueObject(value: UdfValue): BaseValueObject {
  if (Array.isArray(value)) return grid(value)
  if (typeof value === 'string' && /^#(?:NULL!|DIV\/0!|VALUE!|REF!|NAME\?|NUM!|N\/A|CALC!|SPILL!)$/.test(value)) {
    return error(value as ErrorType)
  }
  return fromPrimitive(value)
}

/** The script functions registered on this thread, by spreadsheet name. */
const registered = new Map<string, IDisposable>()

/**
 * Makes exactly these functions known to this thread's engine (adds, replaces,
 * removes). A name a built-in or another custom function already uses is left
 * alone and reported as a clash. Clears cached parse trees so formulas typed
 * before the function existed stop showing #NAME?.
 */
export function defineScriptFunctions(univerAPI: FUniver, functions: UdfInfo[], describe?: (info: UdfInfo) => IDisposable): { names: string[]; clashes: string[] } {
  const injector = (univerAPI as unknown as { _injector: Injector })._injector
  const service = injector.get(IFunctionService)
  const wanted = new Map(functions.map((f) => [f.name, f]))
  for (const [name, disposable] of [...registered]) {
    if (wanted.has(name)) continue
    disposable.dispose()
    registered.delete(name)
  }
  const names: string[] = []
  const clashes: string[] = []
  for (const info of functions) {
    if (!registered.has(info.name) && service.hasExecutor(info.name)) {
      clashes.push(info.name)
      continue
    }
    registered.get(info.name)?.dispose()
    service.registerExecutors(new ScriptFunction(info.name, info) as never)
    const description = describe?.(info)
    registered.set(info.name, {
      dispose: () => {
        service.unregisterExecutors(info.name as never)
        description?.dispose()
      },
    })
    names.push(info.name)
  }
  // Formulas parsed while a name was unknown keep a #NAME? tree; drop every cached tree.
  try {
    const cache = (injector.get(AstTreeBuilder) as unknown as { cacheService?: { _asts?: { clear(): void }; _lexerTrees?: { clear(): void } } }).cacheService
    cache?._asts?.clear()
    cache?._lexerTrees?.clear()
  } catch {
    // Cache layout changed in a newer Univer: functions still work after the next edit.
  }
  return { names, clashes }
}

/** For tests and the UI thread: answers calls on this thread. */
export function setScriptFunctionCaller(next: UdfCaller | null): void {
  caller = next
}

// ------------------------------------------------------------------ formula worker side

let port: MessagePort | null = null
let nextCallId = 0
const waiting = new Map<number, { resolve(value: UdfValue): void; reject(error: Error): void }>()

/** Formula worker: accepts the port the UI thread posts and defines functions as told. */
export function installScriptFunctionWorkerBridge(univerAPI: FUniver): void {
  const scope = globalThis as unknown as { addEventListener?: (type: 'message', listener: (event: MessageEvent) => void) => void }
  scope.addEventListener?.('message', (event) => {
    const data = event.data as { type?: unknown } | null
    if (data?.type !== PORT_MESSAGE || !event.ports[0]) return
    port?.close()
    for (const entry of waiting.values()) entry.reject(new Error('The script functions were reloaded.'))
    waiting.clear()
    const next = event.ports[0]
    port = next
    caller = (name, args) => new Promise<UdfValue>((resolve, reject) => {
      const callId = ++nextCallId
      waiting.set(callId, { resolve, reject })
      next.postMessage({ type: 'call', callId, name, args } satisfies PortMessage)
    })
    next.onmessage = (message: MessageEvent<PortMessage>) => {
      const m = message.data
      if (m.type === 'define') {
        const result = defineScriptFunctions(univerAPI, m.functions)
        next.postMessage({ type: 'defined', ...result } satisfies PortMessage)
      } else if (m.type === 'result') {
        const entry = waiting.get(m.callId)
        if (!entry) return
        waiting.delete(m.callId)
        if (m.ok) entry.resolve(m.value)
        else entry.reject(new Error(m.error))
      }
    }
  })
}

/**
 * UI thread: opens the channel to the formula worker. `call` runs a function
 * in the sandbox. Returns `define`, which registers functions in the worker
 * and resolves once they are in place.
 */
export function attachScriptFunctionWorker(worker: Worker, call: UdfCaller): { define(functions: UdfInfo[]): Promise<{ names: string[]; clashes: string[] }>; dispose(): void } {
  const channel = new MessageChannel()
  const mine = channel.port1
  let defined: Array<(result: { names: string[]; clashes: string[] }) => void> = []
  mine.onmessage = (event: MessageEvent<PortMessage>) => {
    const m = event.data
    if (m.type === 'call') {
      call(m.name, m.args).then(
        (value) => mine.postMessage({ type: 'result', callId: m.callId, ok: true, value } satisfies PortMessage),
        (err: unknown) => mine.postMessage({ type: 'result', callId: m.callId, ok: false, error: err instanceof Error ? err.message : String(err) } satisfies PortMessage),
      )
    } else if (m.type === 'defined') {
      const waiters = defined
      defined = []
      for (const resolve of waiters) resolve({ names: m.names, clashes: m.clashes })
    }
  }
  worker.postMessage({ type: PORT_MESSAGE }, [channel.port2])
  return {
    define(functions) {
      return new Promise((resolve) => {
        defined.push(resolve)
        mine.postMessage({ type: 'define', functions } satisfies PortMessage)
      })
    },
    dispose() {
      mine.close()
    },
  }
}
