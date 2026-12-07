import type { BaseValueObject } from '@univerjs/engine-formula'
import { AsyncObject, BaseFunction } from '@univerjs/engine-formula'
import { describe, error, ErrorType, FunctionType, scalar, text, toText } from './helpers'

/**
 * WEBSERVICE(url): the text a web address returns.
 *
 * OFF BY DEFAULT. A formula such as =WEBSERVICE("https://example.com/?q="&A1)
 * sends cell contents to whoever wrote the formula, and formulas recalculate as
 * soon as a file is opened, so an untrusted workbook could leak its own data
 * (and the reader's IP address) without any action by the user. Excel blocks
 * this for files from the internet until the user chooses "Enable Content".
 * This app has no such prompt yet, so the function returns #VALUE! until the
 * app turns it on with `configureWebService({ enabled: true })` (see below).
 *
 * When enabled: GET over http(s) only, no cookies or credentials, no referrer,
 * 30 s timeout, and the same limits as Excel (URL up to 2048 characters, result
 * up to 32767). Browsers additionally refuse most cross-origin addresses unless
 * the server allows it (CORS); those requests fail and give #VALUE!, like any
 * other failure does in Excel.
 */

export interface WebServicePolicy {
  /** Whether WEBSERVICE may make network requests at all. */
  enabled: boolean
  /** When set, only these origins (e.g. "https://api.example.com") may be contacted. */
  allowedOrigins?: string[]
}

const MAX_URL_LENGTH = 2048
const MAX_RESULT_LENGTH = 32767
const TIMEOUT_MS = 30_000
/** A recalculation re-runs every WEBSERVICE cell; identical requests within this window share one response. */
const CACHE_MS = 60_000
const CHANNEL_NAME = 'spreadsheet-app.webservice'

let policy: WebServicePolicy = { enabled: false }
/** True on the thread where the app set the policy; that thread answers the other one's questions. */
let authoritative = false
let channel: BroadcastChannel | null = null
let explained = false
let asked: Promise<void> | null = null

type PolicyMessage = { type: 'policy'; policy: WebServicePolicy } | { type: 'hello' }

/**
 * The formula engine runs in a Web Worker, which shares no memory with the page that holds
 * the app's settings; a BroadcastChannel carries the policy across. Opened only when first
 * needed, so a workbook that never uses WEBSERVICE pays nothing.
 */
function openChannel(): BroadcastChannel | null {
  if (channel || typeof BroadcastChannel === 'undefined') return channel
  channel = new BroadcastChannel(CHANNEL_NAME)
  // In Node (tests, scripts) an open channel would keep the process alive.
  ;(channel as unknown as { unref?: () => void }).unref?.()
  channel.onmessage = (event: MessageEvent<PolicyMessage>) => {
    if (event.data.type === 'policy') policy = event.data.policy
    else if (authoritative) channel?.postMessage({ type: 'policy', policy } satisfies PolicyMessage)
  }
  return channel
}

/**
 * Turns WEBSERVICE on or off for the whole app. Call it on the UI thread (for example
 * from a future "allow external data" setting); the formula worker follows.
 */
export function configureWebService(next: WebServicePolicy): void {
  policy = { ...next }
  authoritative = true
  openChannel()?.postMessage({ type: 'policy', policy } satisfies PolicyMessage)
}

/** The policy as this thread knows it, after asking the UI thread once if it has not heard yet. */
async function currentPolicy(): Promise<WebServicePolicy> {
  if (policy.enabled || authoritative) return policy
  const opened = openChannel()
  if (!opened) return policy
  // The answer arrives through onmessage above; give it a moment, then go with what is known.
  // Asked once: later changes are pushed by configureWebService without being asked for.
  asked ??= new Promise((resolve) => {
    opened.postMessage({ type: 'hello' } satisfies PolicyMessage)
    setTimeout(resolve, 150)
  })
  await asked
  return policy
}

const cache = new Map<string, { at: number; result: Promise<BaseValueObject> }>()

async function request(url: string): Promise<BaseValueObject> {
  const failed = error(ErrorType.VALUE)
  if (url.length === 0 || url.length > MAX_URL_LENGTH) return failed
  let parsed: URL
  try {
    parsed = new URL(url)
  } catch {
    return failed
  }
  if (parsed.protocol !== 'http:' && parsed.protocol !== 'https:') return failed

  const { enabled, allowedOrigins } = await currentPolicy()
  if (!enabled || (allowedOrigins && !allowedOrigins.includes(parsed.origin))) {
    if (!explained) {
      explained = true
      console.info('WEBSERVICE is turned off or this address is not allowed; it returns #VALUE!. See src/functions/webservice.ts.')
    }
    return failed
  }

  try {
    const response = await fetch(parsed, {
      method: 'GET',
      credentials: 'omit',
      referrerPolicy: 'no-referrer',
      signal: AbortSignal.timeout(TIMEOUT_MS),
    })
    if (!response.ok) return failed
    const body = await response.text()
    return body.length > MAX_RESULT_LENGTH ? failed : text(body)
  } catch {
    // Network failure, timeout, or the browser refusing a cross-origin response (CORS).
    return failed
  }
}

export class WebService extends BaseFunction {
  override minParams = 1
  override maxParams = 1

  override isAsync(): boolean {
    return true
  }

  override calculate(url: BaseValueObject): AsyncObject {
    const address = toText(scalar(url))
    if (typeof address !== 'string') return new AsyncObject(Promise.resolve(address))
    const now = Date.now()
    const cached = cache.get(address)
    if (cached && now - cached.at < CACHE_MS) return new AsyncObject(cached.result)
    const result = request(address)
    cache.set(address, { at: now, result })
    // Refusals are instant and depend on the policy, which can change; only real responses are worth keeping.
    void result.then((value) => {
      if (value.isError()) cache.delete(address)
    })
    return new AsyncObject(result)
  }
}

/** Forgets cached responses and the policy. For tests. */
export function resetWebService(): void {
  cache.clear()
  policy = { enabled: false }
  authoritative = false
  explained = false
  asked = null
}

export const webServiceDescription = describe(
  'WEBSERVICE',
  FunctionType.Web,
  'Returns data from a web service.',
  [['url', 'The http or https address to read (up to 2048 characters). The response must be text of at most 32767 characters.', '"https://api.example.com/rate?ccy=EUR"']],
  'Returns the text a web address responds with. Turned off until external data is allowed for the app; browsers also block addresses whose server does not permit cross-origin requests. Any failure returns #VALUE!.',
)
