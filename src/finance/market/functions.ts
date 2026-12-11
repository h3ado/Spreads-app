/**
 * STOCKHISTORY and STOCKQUOTE: the formula-engine side.
 *
 *   =STOCKHISTORY(stock, start_date, [end_date], [interval], [headers], [property0], ...)
 *   =STOCKQUOTE(symbol, [field])        (this app's own function, not Excel's)
 *
 * Loaded on both threads like every custom function, so no DOM or UI imports here.
 * The engine runs in a Web Worker, which never fetches anything itself: a request
 * travels over a private MessagePort to the UI thread (src/finance/market/host.ts),
 * which answers from the workbook's saved market data or asks the app's own server
 * (`/api/market/*`, server/market-proxy.mjs). The same channel shape as =AI().
 *
 * A calculation never waits for the network: a request not answered yet shows
 * #GETTING_DATA, and when the answer arrives the UI thread recalculates, which finds
 * it in the cache here. Answers stay until the user refreshes market data, so
 * editing the sheet never refetches anything.
 */
import type { BaseValueObject, FunctionVariantType } from '@univerjs/engine-formula'
import { BaseFunction } from '@univerjs/engine-formula'
import { describe, error, ErrorType, FunctionType, grid, isError, number, omitted, scalar, text, toNumber, toText } from '../../functions/helpers'
import {
  type Cell, type History, historyGrid, type Interval, type MarketEntry, type MarketRequest, normaliseSymbol, parseDateText, periodStart, type Quote,
  quoteField, quoteValue, requestKey, serialToIso, spanTooLong,
} from './protocol'

const PORT_MESSAGE = 'spreadsheet-app.market.port'
const NEED_PORT_MESSAGE = 'spreadsheet-app.market.need-port'

export interface MarketCellUse {
  key: string
  unitId: string
  sheetId: string
  row: number
  column: number
}

export type MarketPortMessage =
  /** worker -> UI */
  | { type: 'request'; unitId: string; key: string; request: MarketRequest }
  | { type: 'used'; use: MarketCellUse }
  | { type: 'stored' }
  /** UI -> worker */
  | { type: 'response'; key: string; entry: MarketEntry }
  | { type: 'prime'; entries: Array<[string, MarketEntry]> }
  | { type: 'forget'; keys: string[] | null }

/** What the UI thread provides: answers to requests, and where each key is used. */
export interface MarketHost {
  request(unitId: string, key: string, request: MarketRequest): Promise<MarketEntry>
  used?(use: MarketCellUse): void
}

type Slot = MarketEntry | { state: 'pending' }

const cache = new Map<string, Slot>()
/** `key|unit|sheet|row|column` already reported to the UI thread. */
const reported = new Set<string>()
let port: MessagePort | null = null
let asked = false
let queued: MarketPortMessage[] = []
/** Set on the UI thread (and in tests): answers directly when a formula is evaluated there. */
let localHost: MarketHost | null = null
let localStored: (() => void) | null = null

function post(message: MarketPortMessage): void {
  if (port) port.postMessage(message)
  else queued.push(message)
}

function adoptPort(next: MessagePort): void {
  port?.close()
  port = next
  for (const message of queued) next.postMessage(message)
  queued = []
  next.onmessage = (event: MessageEvent<MarketPortMessage>) => {
    const message = event.data
    if (message.type === 'response') {
      cache.set(message.key, message.entry)
      next.postMessage({ type: 'stored' } satisfies MarketPortMessage)
    } else if (message.type === 'prime') {
      for (const [key, entry] of message.entries) cache.set(key, entry)
    } else if (message.type === 'forget') {
      forget(message.keys)
    }
  }
}

function forget(keys: string[] | null): void {
  if (!keys) {
    cache.clear()
    reported.clear()
  } else for (const key of keys) cache.delete(key)
}

/** Worker side: accept the port the UI thread posts (see attachMarketWorker). */
export function installMarketWorkerBridge(): void {
  const scope = globalThis as unknown as { addEventListener?: (type: 'message', listener: (event: MessageEvent) => void) => void }
  scope.addEventListener?.('message', (event) => {
    const data = event.data as { type?: unknown } | null
    if (data?.type === PORT_MESSAGE && event.ports[0]) adoptPort(event.ports[0])
  })
}

export interface MarketWorkerLink {
  /** Puts answers into the worker's cache without a recalculation (a workbook's saved data). */
  prime(entries: Array<[string, MarketEntry]>): void
  /** Sends a fresh answer; the worker caches it and `onStored` runs. */
  respond(key: string, entry: MarketEntry): void
  forget(keys: string[] | null): void
  dispose(): void
}

/**
 * UI side: gives the formula worker a private channel to `host`. `onStored` runs after
 * the worker has cached an answer, which is when a recalculation shows it.
 */
export function attachMarketWorker(worker: Worker, host: MarketHost, onStored: () => void): MarketWorkerLink {
  let current: MessagePort | null = null
  const send = (message: MarketPortMessage) => current?.postMessage(message)
  const open = () => {
    current?.close()
    const channel = new MessageChannel()
    const mine = channel.port1
    current = mine
    mine.onmessage = (event: MessageEvent<MarketPortMessage>) => {
      const message = event.data
      if (message.type === 'request') {
        void host.request(message.unitId, message.key, message.request).then((entry) => mine.postMessage({ type: 'response', key: message.key, entry } satisfies MarketPortMessage))
      } else if (message.type === 'used') host.used?.(message.use)
      else if (message.type === 'stored') onStored()
    }
    worker.postMessage({ type: PORT_MESSAGE }, [channel.port2])
  }
  const onMessage = (event: MessageEvent) => {
    if ((event.data as { type?: unknown } | null)?.type === NEED_PORT_MESSAGE) open()
  }
  worker.addEventListener('message', onMessage)
  open()
  return {
    prime: (entries) => send({ type: 'prime', entries }),
    respond: (key, entry) => send({ type: 'response', key, entry }),
    forget: (keys) => send({ type: 'forget', keys }),
    dispose() {
      worker.removeEventListener('message', onMessage)
      current?.close()
      current = null
    },
  }
}

/** UI thread and tests: answers on this thread. Returns the same link shape as attachMarketWorker. */
export function setLocalMarketHost(host: MarketHost | null, onStored: (() => void) | null = null): MarketWorkerLink {
  localHost = host
  localStored = onStored
  return {
    prime: (entries) => entries.forEach(([key, entry]) => cache.set(key, entry)),
    respond: (key, entry) => {
      cache.set(key, entry)
      localStored?.()
    },
    forget,
    dispose: () => {
      if (localHost === host) {
        localHost = null
        localStored = null
      }
    },
  }
}

/** Forgets everything. For tests. */
export function resetMarketFunctions(): void {
  cache.clear()
  reported.clear()
  port?.close()
  port = null
  asked = false
  queued = []
  localHost = null
  localStored = null
}

function ask(unitId: string, key: string, request: MarketRequest): void {
  cache.set(key, { state: 'pending' })
  if (localHost) {
    void localHost.request(unitId, key, request).then((entry) => {
      cache.set(key, entry)
      localStored?.()
    })
    return
  }
  if (!port) {
    const scope = globalThis as unknown as { postMessage?: (message: unknown) => void; document?: unknown }
    if (scope.document || typeof scope.postMessage !== 'function') {
      // Not in the app's formula worker (a script, a test without a host): nobody to ask.
      cache.set(key, { state: 'error', code: 'unavailable', message: 'Market data is not connected.' })
      return
    }
    if (!asked) {
      asked = true
      scope.postMessage({ type: NEED_PORT_MESSAGE })
    }
  }
  post({ type: 'request', unitId, key, request })
}

/** Reports which cell uses which key, once per pair, so the UI can refresh one cell. */
function noteUse(fn: BaseFunction, key: string): void {
  const unitId = fn.unitId ?? ''
  const sheetId = fn.subUnitId ?? ''
  const id = `${key}|${unitId}|${sheetId}|${fn.row}|${fn.column}`
  if (reported.has(id) || fn.row < 0) return
  reported.add(id)
  const use: MarketCellUse = { key, unitId, sheetId, row: fn.row, column: fn.column }
  if (localHost) localHost.used?.(use)
  else post({ type: 'used', use })
}

/** The cache entry for a request, asking for it the first time. Null while it is on its way. */
export function lookup(fn: BaseFunction, request: MarketRequest): MarketEntry | null {
  const key = requestKey(request)
  noteUse(fn, key)
  const slot = cache.get(key)
  if (!slot) {
    ask(fn.unitId ?? '', key, request)
    const now = cache.get(key)
    return now && now.state !== 'pending' ? now : null
  }
  return slot.state === 'pending' ? null : slot
}

export const failure = (entry: Extract<MarketEntry, { state: 'error' }>) => error(entry.code === 'invalid-request' ? ErrorType.VALUE : ErrorType.NA)
const fromCell = (value: Cell) => (value === null ? text('') : typeof value === 'number' ? number(value) : text(value))

/** An integer option within 0..max, or null for anything else. */
function option(arg: FunctionVariantType | undefined, fallback: number, max: number): number | null {
  if (omitted(arg)) return fallback
  const value = toNumber(scalar(arg))
  if (isError(value)) return null
  const n = Math.trunc(value)
  return n >= 0 && n <= max ? n : null
}

/** A date argument as `YYYY-MM-DD`: a serial number, or text Excel reads as a date. */
export function dateArg(arg: FunctionVariantType | undefined): string | BaseValueObject {
  const value = scalar(arg)
  if (value.isError()) return value
  let serial: number | null = null
  if (value.isNumber()) serial = value.getValue() as number
  else if (value.isString()) {
    const raw = String(value.getValue())
    serial = parseDateText(raw) ?? (raw.trim() !== '' && !Number.isNaN(Number(raw)) ? Number(raw) : null)
  }
  // Serial 1 is 1900-01-01; the server accepts nothing earlier, nor anything past 2200.
  if (serial === null || !Number.isFinite(serial) || serial < 1 || serial > 110_000) return error(ErrorType.VALUE)
  return serialToIso(serial)
}

export class StockHistory extends BaseFunction {
  override minParams = 2
  override maxParams = 11

  override calculate(stock: FunctionVariantType, startDate: FunctionVariantType, endDate?: FunctionVariantType, interval?: FunctionVariantType, headers?: FunctionVariantType, ...properties: FunctionVariantType[]): BaseValueObject {
    const name = toText(scalar(stock))
    if (typeof name !== 'string') return name
    const symbol = normaliseSymbol(name)
    if (!symbol) return error(ErrorType.VALUE)
    const start = dateArg(startDate)
    if (typeof start !== 'string') return start
    const end = omitted(endDate) ? start : dateArg(endDate)
    if (typeof end !== 'string') return end
    const step = option(interval, 0, 2)
    const head = option(headers, 1, 2)
    if (step === null || head === null) return error(ErrorType.VALUE)
    const columns: number[] = []
    for (const property of properties) {
      // An empty property argument is skipped, as Excel does with STOCKHISTORY(..., 0, , 1).
      if (omitted(property)) continue
      const p = option(property, 0, 5)
      if (p === null) return error(ErrorType.VALUE)
      columns.push(p)
    }
    if (!columns.length) columns.push(0, 1)
    if (end < start) return error(ErrorType.VALUE)
    // Weekly and monthly rows start on the first day of the period that holds the start date.
    const first = periodStart(start, step as Interval)
    if (spanTooLong(first, end, step as Interval)) return error(ErrorType.VALUE)
    const entry = lookup(this, { kind: 'history', symbol, start: first, end, interval: step as Interval })
    if (!entry) return error(ErrorType.CONNECT)
    if (entry.state === 'error') return failure(entry)
    const rows = historyGrid(entry.data as History, head as 0 | 1 | 2, columns)
    if (!rows.length) return error(ErrorType.NA)
    return grid(rows)
  }
}

export class StockQuote extends BaseFunction {
  override minParams = 1
  override maxParams = 2

  override calculate(symbolArg: FunctionVariantType, fieldArg?: FunctionVariantType): BaseValueObject {
    const name = toText(scalar(symbolArg))
    if (typeof name !== 'string') return name
    const symbol = normaliseSymbol(name)
    if (!symbol) return error(ErrorType.VALUE)
    let field = quoteField('')
    if (!omitted(fieldArg)) {
      const raw = scalar(fieldArg)
      if (raw.isError()) return raw
      field = quoteField(raw.isNumber() ? (raw.getValue() as number) : String(raw.getValue()))
    }
    if (!field) return error(ErrorType.VALUE)
    const entry = lookup(this, { kind: 'quote', symbol })
    if (!entry) return error(ErrorType.CONNECT)
    if (entry.state === 'error') return failure(entry)
    const value = quoteValue(entry.data as Quote, field)
    return value === null ? error(ErrorType.NA) : fromCell(value)
  }
}

export const SOURCE = 'Data comes from the market-data provider configured on the app\'s server (docs/market-data.md); with none configured the result is #N/A. Shows #GETTING_DATA while waiting. Results are saved with the workbook and only change when you use Finance > Refresh Market Data.'

export const marketDescriptions = [
  describe(
    'STOCKHISTORY',
    FunctionType.Financial,
    'Returns an array of historical price data for a financial instrument.',
    [
      ['stock', 'A ticker symbol in double quotes, such as "MSFT", optionally with a market code: "XNAS:MSFT".', '"MSFT"'],
      ['start_date', 'The earliest date to retrieve.', '"2024-01-01"'],
      ['end_date', 'The latest date to retrieve. Default: start_date.', '"2024-03-31"', 'optional'],
      ['interval', '0 daily (default), 1 weekly, 2 monthly.', '0', 'optional'],
      ['headers', '0 no headers, 1 a header row (default), 2 the instrument and a header row.', '1', 'optional'],
      ['property0', 'Columns to return, in order: 0 Date, 1 Close, 2 Open, 3 High, 4 Low, 5 Volume. Default: Date and Close.', '0', 'optional repeat'],
    ],
    `Spills one row per day, week or month, oldest first. Weekly and monthly rows start with the period that contains start_date, so the first date can be earlier than start_date. #VALUE! for a malformed symbol, date or option. ${SOURCE}`,
  ),
  describe(
    'STOCKQUOTE',
    FunctionType.Financial,
    'Returns the latest quote for a symbol (this app\'s own function; Excel uses the Stocks data type instead).',
    [
      ['symbol', 'A ticker symbol in double quotes, such as "MSFT".', '"MSFT"'],
      ['field', '"price" (default), "change", "changePercent", "volume", "marketCap", "name" or "currency".', '"price"', 'optional'],
    ],
    `Not an Excel function: exported to .xlsx as its last value. ${SOURCE}`,
  ),
]
