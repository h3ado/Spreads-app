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
  | { type: 'define'; requestId: number; owner: string; functions: UdfInfo[] }
  | { type: 'defined'; requestId: number; names: string[]; clashes: string[] }
  | { type: 'call'; callId: number; owner: string; name: string; args: UdfValue[] }
  | { type: 'result'; callId: number; ok: true; value: UdfValue }
  | { type: 'result'; callId: number; ok: false; error: string }

export type UdfCaller = (name: string, args: UdfValue[]) => Promise<UdfValue>

/**
 * Who defined a set of functions: the workbook's scripts (`scripts`) or one plugin
 * (`plugin:<id>`, src/plugins). Each owner has its own sandbox and its own names; a name
 * another owner (or a built-in) already uses is refused as a clash.
 */
export const SCRIPTS_OWNER = 'scripts'

/** How this thread reaches each owner's sandbox on the UI thread. */
const callers = new Map<string, UdfCaller>()
/** In the formula worker: the port to the UI thread, for every owner. */
let portCall: ((owner: string, name: string, args: UdfValue[]) => Promise<UdfValue>) | null = null

function callerFor(owner: string): UdfCaller | null {
  const direct = callers.get(owner)
  if (direct) return direct
  const viaPort = portCall
  return viaPort ? (name, args) => viaPort(owner, name, args) : null
}

/** The class every script function is registered as; one instance per name. */
export class ScriptFunction extends BaseFunction {
  override minParams = 0
  override maxParams = 255

  constructor(name: string, info?: UdfInfo, private readonly owner: string = SCRIPTS_OWNER) {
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
    const call = callerFor(this.owner)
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

/** The script functions registered on this thread, by owner, then by spreadsheet name. */
const registeredByOwner = new Map<string, Map<string, IDisposable>>()

/**
 * Makes exactly these functions known to this thread's engine for one owner (adds,
 * replaces, removes that owner's). A name a built-in, another owner or another custom
 * function already uses is left alone and reported as a clash. Clears cached parse trees
 * so formulas typed before the function existed stop showing #NAME? (and formulas using a
 * removed one show it).
 */
export function defineScriptFunctions(univerAPI: FUniver, functions: UdfInfo[], describe?: (info: UdfInfo) => IDisposable, owner: string = SCRIPTS_OWNER): { names: string[]; clashes: string[] } {
  const injector = (univerAPI as unknown as { _injector: Injector })._injector
  const service = injector.get(IFunctionService)
  let registered = registeredByOwner.get(owner)
  if (!registered) registeredByOwner.set(owner, (registered = new Map()))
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
    service.registerExecutors(new ScriptFunction(info.name, info, owner) as never)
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

/** For tests and the UI thread: answers one owner's calls on this thread. */
export function setScriptFunctionCaller(next: UdfCaller | null, owner: string = SCRIPTS_OWNER): void {
  if (next) callers.set(owner, next)
  else callers.delete(owner)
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
    portCall = (owner, name, args) => new Promise<UdfValue>((resolve, reject) => {
      const callId = ++nextCallId
      waiting.set(callId, { resolve, reject })
      next.postMessage({ type: 'call', callId, owner, name, args } satisfies PortMessage)
    })
    next.onmessage = (message: MessageEvent<PortMessage>) => {
      const m = message.data
      if (m.type === 'define') {
        const result = defineScriptFunctions(univerAPI, m.functions, undefined, m.owner)
        next.postMessage({ type: 'defined', requestId: m.requestId, ...result } satisfies PortMessage)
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

export interface UdfWorkerBridge {
  /** Registers one owner's functions in the formula worker; resolves once they are in place. */
  define(functions: UdfInfo[], owner?: string): Promise<{ names: string[]; clashes: string[] }>
  dispose(): void
}

let bridge: { worker: Worker; port: MessagePort; users: number; pending: Map<number, (result: { names: string[]; clashes: string[] }) => void> } | null = null
let nextRequestId = 0

/**
 * UI thread: opens (once, shared by the scripts and every plugin) the channel to the formula
 * worker. A call from the worker goes to the caller its owner set with
 * `setScriptFunctionCaller`. Each user disposes its handle; the channel closes with the last.
 */
export function attachScriptFunctionWorker(worker: Worker): UdfWorkerBridge {
  if (!bridge || bridge.worker !== worker) {
    bridge?.port.close()
    const channel = new MessageChannel()
    const mine = channel.port1
    const pending = new Map<number, (result: { names: string[]; clashes: string[] }) => void>()
    mine.onmessage = (event: MessageEvent<PortMessage>) => {
      const m = event.data
      if (m.type === 'call') {
        const call = callers.get(m.owner)
        const answer = call ? call(m.name, m.args) : Promise.reject(new Error(`${m.name} is not available.`))
        answer.then(
          (value) => mine.postMessage({ type: 'result', callId: m.callId, ok: true, value } satisfies PortMessage),
          (err: unknown) => mine.postMessage({ type: 'result', callId: m.callId, ok: false, error: err instanceof Error ? err.message : String(err) } satisfies PortMessage),
        )
      } else if (m.type === 'defined') {
        pending.get(m.requestId)?.({ names: m.names, clashes: m.clashes })
        pending.delete(m.requestId)
      }
    }
    worker.postMessage({ type: PORT_MESSAGE }, [channel.port2])
    bridge = { worker, port: mine, users: 0, pending }
  }
  const shared = bridge
  shared.users++
  let disposed = false
  return {
    define(functions, owner = SCRIPTS_OWNER) {
      return new Promise((resolve) => {
        const requestId = ++nextRequestId
        shared.pending.set(requestId, resolve)
        shared.port.postMessage({ type: 'define', requestId, owner, functions } satisfies PortMessage)
      })
    },
    dispose() {
      if (disposed) return
      disposed = true
      shared.users--
      if (shared.users <= 0 && bridge === shared) {
        shared.port.close()
        for (const resolve of shared.pending.values()) resolve({ names: [], clashes: [] })
        bridge = null
      }
    },
  }
}
