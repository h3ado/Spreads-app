import type { BaseValueObject, FunctionVariantType } from '@univerjs/engine-formula'
import { AsyncObject, BaseFunction } from '@univerjs/engine-formula'
import { cells, describe, error, ErrorType, FunctionType, grid, type Primitive, scalar, toText } from './helpers'

/**
 * SQL(query, [arg1], [arg2], …): runs a SELECT against the workbook's data tables
 * and spills the result under a header row.
 *
 * Extra arguments are referred to in the query as $1, $2, …: a range (or array)
 * becomes a table whose first row holds the column names, a single value becomes
 * a bound parameter.
 *
 *   =SQL("select region, sum(amount) from sales group by 1 order by 2 desc")
 *   =SQL("select * from $1 where qty > $2", A1:D500, F1)
 *
 * This file is the formula-engine side only. The database lives with the data
 * feature on the UI thread (`src/data`), which registers itself here as the host.
 * Formulas calculate in a Web Worker, so in the worker a request travels over a
 * MessagePort that the UI thread hands to the worker at startup; a port (unlike
 * a BroadcastChannel) cannot be heard by other tabs of the app. The host checks
 * that the query is a single read-only SELECT before it runs anything.
 *
 * Errors: #VALUE! for a query that is refused or fails, #N/A when a table's data is
 * not loaded, #NUM! when the result is larger than the row limit. The reason is shown
 * by the host as a message, since a cell can only hold the error code.
 */

export type SqlFunctionArg = { kind: 'table'; rows: Primitive[][] } | { kind: 'value'; value: Primitive }

export interface SqlFunctionRequest {
  unitId: string
  sheetId: string
  row: number
  column: number
  query: string
  args: SqlFunctionArg[]
  /**
   * Set by `=MEASURE()` and `=CUBEVALUE()` (src/functions/measure.ts): evaluate a data-model
   * measure instead of running `query` (which is then empty). Same channel, same host.
   */
  measure?: MeasureRequest
}

export interface MeasureRequest {
  /** Which function asked, for messages. */
  fn: 'MEASURE' | 'CUBEVALUE'
  name: string
  /** Column filters: `table[column]` is one of `values`. */
  filters: Array<{ table: string; column: string; values: Primitive[] }>
}

export type SqlFunctionResponse =
  | { ok: true; rows: Primitive[][] }
  | { ok: false; error: 'value' | 'na' | 'num'; message: string }

export type SqlHost = (request: SqlFunctionRequest) => Promise<SqlFunctionResponse>

const PORT_MESSAGE = 'spreadsheet-app.sql.port'
const NEED_PORT_MESSAGE = 'spreadsheet-app.sql.need-port'
/** How long a formula waits for the UI thread to hand over a port before giving up. */
const PORT_TIMEOUT_MS = 10_000

interface PortRequest {
  id: number
  request: SqlFunctionRequest
}

interface PortResponse {
  id: number
  response: SqlFunctionResponse
}

/** Set on the thread that owns the database (the UI thread). */
let host: SqlHost | null = null
/** Set in the formula worker once the UI thread has sent its end of the channel. */
let port: MessagePort | null = null
let portWaiters: Array<() => void> = []
let nextId = 1
const pending = new Map<number, (response: SqlFunctionResponse) => void>()

/** Called by the data feature on the UI thread. Pass null when it shuts down. */
export function setSqlHost(next: SqlHost | null): void {
  host = next
}

function adoptPort(next: MessagePort): void {
  port?.close()
  port = next
  next.onmessage = (event: MessageEvent<PortResponse>) => {
    const resolve = pending.get(event.data.id)
    pending.delete(event.data.id)
    resolve?.(event.data.response)
  }
  portWaiters.forEach((wake) => wake())
  portWaiters = []
}

/**
 * Worker side: accept the port the UI thread posts. The formula engine's own RPC
 * shares the worker's message stream and ignores messages it does not know, as this
 * listener ignores the engine's.
 */
export function installSqlWorkerBridge(): void {
  const scope = globalThis as unknown as { addEventListener?: (type: 'message', listener: (event: MessageEvent) => void) => void }
  scope.addEventListener?.('message', (event) => {
    const data = event.data as { type?: unknown } | null
    if (data?.type === PORT_MESSAGE && event.ports[0]) adoptPort(event.ports[0])
  })
}

/**
 * UI side: gives the formula worker a private channel to the SQL host.
 * @returns a function that closes the channel
 */
export function attachSqlWorker(worker: Worker): () => void {
  let current: MessagePort | null = null
  const open = () => {
    current?.close()
    const channel = new MessageChannel()
    current = channel.port1
    channel.port1.onmessage = (event: MessageEvent<PortRequest>) => {
      const { id, request } = event.data
      const answer = (response: SqlFunctionResponse) => channel.port1.postMessage({ id, response } satisfies PortResponse)
      if (!host) answer({ ok: false, error: 'value', message: 'SQL is not available.' })
      else host(request).then(answer, (reason: unknown) => answer({ ok: false, error: 'value', message: reason instanceof Error ? reason.message : String(reason) }))
    }
    worker.postMessage({ type: PORT_MESSAGE }, [channel.port2])
  }
  // The worker asks again if it started listening after the first port was posted.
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

export async function sendToHost(request: SqlFunctionRequest): Promise<SqlFunctionResponse> {
  if (host) return host(request)
  if (!port) {
    const scope = globalThis as unknown as { postMessage?: (message: unknown) => void; document?: unknown }
    // Only a worker can ask; on a UI thread without a host there is simply no database.
    if (scope.document || typeof scope.postMessage !== 'function') return { ok: false, error: 'value', message: 'SQL is not available.' }
    scope.postMessage({ type: NEED_PORT_MESSAGE })
    await new Promise<void>((resolve) => {
      portWaiters.push(resolve)
      setTimeout(resolve, PORT_TIMEOUT_MS)
    })
    if (!port) return { ok: false, error: 'value', message: 'SQL is not available.' }
  }
  const channel = port
  return new Promise((resolve) => {
    const id = nextId++
    pending.set(id, resolve)
    channel.postMessage({ id, request } satisfies PortRequest)
  })
}

export function primitive(value: BaseValueObject): Primitive {
  if (value.isNull() || value.isError()) return null
  if (value.isBoolean()) return Boolean(value.getValue())
  if (value.isNumber()) return value.getValue() as number
  return String(value.getValue())
}

export const ERRORS = { value: ErrorType.VALUE, na: ErrorType.NA, num: ErrorType.NUM } as const

export class Sql extends BaseFunction {
  override minParams = 1
  override maxParams = 255

  override isAsync(): boolean {
    return true
  }

  override calculate(query: FunctionVariantType, ...rest: FunctionVariantType[]): AsyncObject {
    const text = toText(scalar(query))
    if (typeof text !== 'string') return new AsyncObject(Promise.resolve(text))

    const args: SqlFunctionArg[] = rest.map((arg) => {
      const rows = cells(arg)
      // One cell is a value to bind; anything larger is a table with a header row.
      if (rows.length === 1 && rows[0].length === 1) return { kind: 'value', value: primitive(rows[0][0]) }
      return { kind: 'table', rows: rows.map((row) => row.map(primitive)) }
    })
    const request: SqlFunctionRequest = {
      unitId: this.unitId ?? '',
      sheetId: this.subUnitId ?? '',
      row: this.row,
      column: this.column,
      query: text,
      args,
    }
    const result = sendToHost(request).then(
      (response) => (response.ok ? grid(response.rows) : error(ERRORS[response.error])),
      () => error(ErrorType.VALUE),
    )
    return new AsyncObject(result)
  }
}

/** Forgets the host and the port. For tests. */
export function resetSql(): void {
  host = null
  port?.close()
  port = null
  pending.clear()
  portWaiters = []
}

export const sqlDescription = describe(
  'SQL',
  FunctionType.Web,
  'Runs a SELECT query over the workbook\'s data tables and returns the result as a table.',
  [
    ['query', 'A single SELECT (or WITH … SELECT) statement. Data tables are referred to by name; extra arguments as $1, $2, …', '"select region, sum(amount) from sales group by 1"'],
    ['arg', 'A range, which the query can read as the table $n (its first row holds the column names), or a single value, which is bound as the parameter $n.', 'A1:D500', 'optional repeat'],
  ],
  'Returns the rows of a SELECT query under a header row. The query can read the data tables in the Data panel by name and the ranges passed as extra arguments as $1, $2, …; a single-cell argument is a value. Only one read-only SELECT is allowed: no files, web addresses or statements that change data. Results are limited to 100,000 rows (#NUM! beyond that); a refused or failing query returns #VALUE!, and #N/A means a table\'s data is not loaded.',
)
