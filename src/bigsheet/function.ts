/**
 * `__BIGSHEET(op, sheet, ranges, values…)`: what formulas over data sheets become
 * (rewrite.ts). Users never type it. Loaded on both threads like every custom
 * function (no DOM imports).
 *
 * The database lives on the UI thread with the data feature; formulas calculate in
 * the worker. As for `=SQL()` (src/functions/sql.ts), the UI thread hands the worker
 * a private MessagePort, and the registry of data sheet names arrives as a message.
 * Answers are cached in the worker by request and the sheet's data version, so a
 * recalculation that changes nothing about the table never asks the database again.
 */
import type { BaseValueObject, FunctionVariantType } from '@univerjs/engine-formula'
import { AsyncObject, AstTreeBuilder, BaseFunction } from '@univerjs/engine-formula'
import type { FUniver, Injector } from '@univerjs/presets'
import { blank, describe, error, ErrorType, FunctionType, grid, isError, number, omitted, type Primitive, scalar } from '../functions/helpers'
import type { BigsheetRequest, BigsheetResponse } from './answer'
import { entryFor, REGISTRY_MESSAGE, type RegistryEntry, setRegistry } from './registry'

export type BigsheetHost = (request: BigsheetRequest) => Promise<BigsheetResponse>

const PORT_MESSAGE = 'spreadsheet-app.bigsheet.port'
const NEED_PORT_MESSAGE = 'spreadsheet-app.bigsheet.need-port'
const PORT_TIMEOUT_MS = 10_000
const CACHE_LIMIT = 50_000

let host: BigsheetHost | null = null
let port: MessagePort | null = null
let portWaiters: Array<() => void> = []
let nextId = 1
const pending = new Map<number, (response: BigsheetResponse) => void>()
const cache = new Map<string, Promise<BigsheetResponse>>()

/** Set on the thread that owns the database. Null when it shuts down. */
export function setBigsheetHost(next: BigsheetHost | null): void {
  host = next
  cache.clear()
}

/** Forgets cached answers (the registry or a table changed). */
export function clearBigsheetCache(): void {
  cache.clear()
}

function adoptPort(next: MessagePort): void {
  port?.close()
  port = next
  next.onmessage = (event: MessageEvent<{ id: number; response: BigsheetResponse }>) => {
    const resolve = pending.get(event.data.id)
    pending.delete(event.data.id)
    resolve?.(event.data.response)
  }
  portWaiters.forEach((wake) => wake())
  portWaiters = []
}

/**
 * Worker side: take the port and the registry the UI thread posts. When the
 * registry changes, parsed formula trees are dropped (the same text may now be
 * rewritten differently) along with cached answers.
 */
export function installBigsheetWorker(univerAPI?: FUniver): void {
  const scope = globalThis as unknown as { addEventListener?: (type: 'message', listener: (event: MessageEvent) => void) => void; document?: unknown }
  if (scope.document) return
  const injector = (univerAPI as unknown as { _injector?: Injector } | undefined)?._injector
  scope.addEventListener?.('message', (event) => {
    const data = event.data as { type?: unknown; entries?: RegistryEntry[] } | null
    if (data?.type === PORT_MESSAGE && event.ports[0]) adoptPort(event.ports[0])
    if (data?.type === REGISTRY_MESSAGE && Array.isArray(data.entries)) {
      setRegistry(data.entries)
      cache.clear()
      try {
        const builder = injector?.get(AstTreeBuilder) as unknown as { cacheService?: { _asts?: { clear(): void } } } | undefined
        builder?.cacheService?._asts?.clear()
      } catch {
        // Not started yet: nothing is cached either.
      }
    }
  })
}

/**
 * UI side: gives the formula worker a private channel to the host.
 * @returns a function that closes the channel
 */
export function attachBigsheetWorker(worker: Worker): () => void {
  let current: MessagePort | null = null
  const open = () => {
    current?.close()
    const channel = new MessageChannel()
    current = channel.port1
    channel.port1.onmessage = (event: MessageEvent<{ id: number; request: BigsheetRequest }>) => {
      const { id, request } = event.data
      const answer = (response: BigsheetResponse) => channel.port1.postMessage({ id, response })
      if (!host) answer({ ok: false, error: 'na', message: 'Data sheets are not available.' })
      else host(request).then(answer, (reason: unknown) => answer({ ok: false, error: 'value', message: reason instanceof Error ? reason.message : String(reason) }))
    }
    worker.postMessage({ type: PORT_MESSAGE }, [channel.port2])
  }
  const onMessage = (event: MessageEvent) => {
    if ((event.data as { type?: unknown } | null)?.type === NEED_PORT_MESSAGE) open()
  }
  worker.addEventListener('message', onMessage)
  open()
  return () => {
    worker.removeEventListener('message', onMessage)
    current?.close()
    current = null
  }
}

/** Posts the registry to the formula worker. */
export function postRegistry(worker: Worker, entries: RegistryEntry[]): void {
  worker.postMessage({ type: REGISTRY_MESSAGE, entries })
}

async function send(request: BigsheetRequest): Promise<BigsheetResponse> {
  if (host) return host(request)
  if (!port) {
    const scope = globalThis as unknown as { postMessage?: (message: unknown) => void; document?: unknown }
    if (scope.document || typeof scope.postMessage !== 'function') return { ok: false, error: 'na', message: 'Data sheets are not available.' }
    scope.postMessage({ type: NEED_PORT_MESSAGE })
    await new Promise<void>((resolve) => {
      portWaiters.push(resolve)
      setTimeout(resolve, PORT_TIMEOUT_MS)
    })
    if (!port) return { ok: false, error: 'na', message: 'Data sheets are not available.' }
  }
  const channel = port
  return new Promise((resolve) => {
    const id = nextId++
    pending.set(id, resolve)
    channel.postMessage({ id, request })
  })
}

const ERRORS: Record<string, ErrorType> = { value: ErrorType.VALUE, na: ErrorType.NA, num: ErrorType.NUM, ref: ErrorType.REF, div0: ErrorType.DIV_BY_ZERO }

function primitive(value: BaseValueObject): Primitive | BaseValueObject {
  if (value.isError()) return value
  if (value.isNull()) return null
  if (value.isBoolean()) return Boolean(value.getValue())
  if (value.isNumber()) return value.getValue() as number
  return String(value.getValue())
}

function toValue(response: BigsheetResponse): BaseValueObject {
  if (!response.ok) return error(ERRORS[response.error] ?? ErrorType.VALUE)
  if ('rows' in response) return grid(response.rows.map((row) => row.map((cell) => (cell === null ? blank() : cell))))
  // A single empty cell reads as 0, as `=Sheet1!A1` does.
  return response.value === null ? number(0) : grid([[response.value]])
}

export class Bigsheet extends BaseFunction {
  override minParams = 3
  override maxParams = 255

  override isAsync(): boolean {
    return true
  }

  override calculate(op: FunctionVariantType, sheet: FunctionVariantType, ranges: FunctionVariantType, ...rest: FunctionVariantType[]): AsyncObject {
    const head = [op, sheet, ranges].map((arg) => scalar(arg))
    if (head.some((value) => value.isError())) return new AsyncObject(Promise.resolve(error(ErrorType.VALUE)))
    const args: Array<Primitive | undefined> = []
    for (const arg of rest) {
      if (omitted(arg)) {
        args.push(undefined)
        continue
      }
      const v = primitive(scalar(arg))
      if (isError(v)) return new AsyncObject(Promise.resolve(v))
      args.push(v as Primitive)
    }
    const request: BigsheetRequest = {
      unitId: this.unitId ?? '',
      sheet: String(head[1].getValue()),
      op: String(head[0].getValue()),
      ranges: String(head[2].getValue()),
      args,
    }
    const entry = entryFor(request.unitId, request.sheet)
    if (!entry) return new AsyncObject(Promise.resolve(error(ErrorType.REF)))
    const key = `${entry.unitId}|${entry.sheetId}|${entry.version}|${request.op}|${request.ranges}|${JSON.stringify(args.map((a) => (a === undefined ? { omitted: 1 } : a)))}`
    let answer = cache.get(key)
    if (!answer) {
      answer = send(request).catch((reason: unknown) => ({ ok: false as const, error: 'value' as const, message: String(reason) }))
      if (cache.size >= CACHE_LIMIT) cache.clear()
      cache.set(key, answer)
      // Errors that may be passing (the table still loading) are asked again next time.
      void answer.then((response) => {
        if (!response.ok && response.error === 'na' && /not (loaded|available)/i.test(response.message)) cache.delete(key)
      })
    }
    return new AsyncObject(answer.then(toValue))
  }
}

/** Forgets the host, port and cache. For tests. */
export function resetBigsheet(): void {
  host = null
  port?.close()
  port = null
  pending.clear()
  cache.clear()
  portWaiters = []
}

export const bigsheetDescription = describe('__BIGSHEET', FunctionType.Lookup, 'A formula over a data sheet, run in the database (what =SUM(BigData!C:C) and similar formulas calculate through)', [
  ['function', 'SUM, COUNT, COUNTA, AVERAGE, MIN, MAX, SUMIF(S), COUNTIF(S), AVERAGEIF(S), MAXIFS, MINIFS, XLOOKUP, VLOOKUP, MATCH or RANGE', '"SUM"'],
  ['sheet', 'The data sheet', '"BigData"'],
  ['ranges', 'Ranges on that sheet, separated by ;', '"C:C"'],
])
