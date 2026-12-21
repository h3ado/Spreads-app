// @ts-check
import Anthropic from '@anthropic-ai/sdk'
import { loadConfig } from '@anthropic-ai/sdk/lib/credentials'
import { isLoopbackRequest, LOCAL_ONLY_MESSAGE } from './local-only.mjs'
import { scrubSecrets } from './market/provider.mjs'
import { checkOrigin, MAX_BODY_BYTES, validateMessagesRequest } from './validate.mjs'

/**
 * The AI endpoints the browser talks to. Credentials stay in this process: the
 * SDK client is created here with the zero-argument constructor, which reads
 * ANTHROPIC_API_KEY / ANTHROPIC_AUTH_TOKEN or an `ant auth login` profile.
 *
 *   GET  /api/ai/status    -> { configured: boolean, fake: boolean }
 *   POST /api/ai/messages  -> Server-Sent Events: one `event: <type>` per raw stream event
 *
 * Mounted by the Vite dev server (server/vite-plugin.mjs) and the production server
 * (server/index.mjs).
 */

/**
 * @typedef {import('node:http').IncomingMessage} Request
 * @typedef {import('node:http').ServerResponse} Response
 * @typedef {{
 *   createClient?: () => Anthropic,
 *   hasCredentials?: () => Promise<boolean>,
 *   fake?: { reply: (params: any) => any, events: (script: any) => any[] } | null,
 *   model?: string,
 *   extraHosts?: string[],
 * }} ProxyOptions
 */

/** Whether the SDK will find credentials, without ever reading or returning them. */
export async function defaultHasCredentials() {
  if (process.env.ANTHROPIC_API_KEY || process.env.ANTHROPIC_AUTH_TOKEN) return true
  try {
    return (await loadConfig()) !== null
  } catch {
    return false
  }
}

/** @param {Response} res @param {number} status @param {unknown} body */
function sendJson(res, status, body) {
  res.writeHead(status, { 'content-type': 'application/json; charset=utf-8', 'cache-control': 'no-store' })
  res.end(JSON.stringify(body))
}

/** @param {Request} req @returns {Promise<string>} */
function readBody(req) {
  return new Promise((resolve, reject) => {
    let size = 0
    /** @type {Buffer[]} */
    const chunks = []
    req.on('data', (chunk) => {
      size += chunk.length
      if (size > MAX_BODY_BYTES) {
        reject(Object.assign(new Error('Request too large.'), { status: 413 }))
        req.destroy()
      } else chunks.push(chunk)
    })
    req.on('end', () => resolve(Buffer.concat(chunks).toString('utf8')))
    req.on('error', reject)
  })
}

/**
 * Turns an SDK error into something safe to show: a status, an error type and a
 * plain message. Most specific class first (shared/error-codes.md).
 * @param {unknown} error
 */
export function describeError(error) {
  const described = describeRaw(error)
  // Messages from the SDK or the API can quote request details; the credentials never reach the page.
  const secrets = [process.env.ANTHROPIC_API_KEY, process.env.ANTHROPIC_AUTH_TOKEN]
  return { ...described, message: scrubSecrets(described.message, secrets).replace(/\bsk-ant-[A-Za-z0-9_-]{8,}/g, '[redacted]').slice(0, 2000) }
}

/** @param {unknown} error */
function describeRaw(error) {
  if (error instanceof Anthropic.AuthenticationError) return { status: 401, type: 'authentication_error', message: 'The API credentials were rejected. Sign in again with `ant auth login` or check ANTHROPIC_API_KEY.' }
  if (error instanceof Anthropic.PermissionDeniedError) return { status: 403, type: 'permission_error', message: 'This account is not allowed to use this model.' }
  if (error instanceof Anthropic.NotFoundError) return { status: 404, type: 'not_found_error', message: 'The model was not found for this account.' }
  if (error instanceof Anthropic.RateLimitError) return { status: 429, type: 'rate_limit_error', message: 'Rate limited by the API. Wait a moment and try again.' }
  if (error instanceof Anthropic.BadRequestError) return { status: 400, type: 'invalid_request_error', message: error.message }
  if (error instanceof Anthropic.APIConnectionError) return { status: 502, type: 'connection_error', message: 'Could not reach the Claude API.' }
  if (error instanceof Anthropic.APIError) return { status: error.status ?? 502, type: error.type ?? 'api_error', message: error.message }
  return { status: 500, type: 'api_error', message: error instanceof Error ? error.message : 'Unexpected error.' }
}

/** @param {number} ms @param {AbortSignal} signal */
const sleep = (ms, signal) => new Promise((resolve) => {
  const timer = setTimeout(resolve, ms)
  signal.addEventListener('abort', () => { clearTimeout(timer); resolve(undefined) }, { once: true })
})

/** @param {ProxyOptions} [options] */
export function createAiProxy(options = {}) {
  const hasCredentials = options.hasCredentials ?? defaultHasCredentials
  const fake = options.fake ?? null
  /** @type {Anthropic | null} */
  let client = null
  const getClient = () => {
    client ??= options.createClient ? options.createClient() : new Anthropic()
    return client
  }

  /**
   * @param {Request} req
   * @param {Response} res
   * @returns {Promise<boolean>} whether the request was for this API
   */
  async function handle(req, res) {
    const url = new URL(req.url ?? '/', 'http://localhost')
    if (!url.pathname.startsWith('/api/ai/')) return false
    // Spends the owner's credits: never for another device, even when the app is shared on the network.
    if (!isLoopbackRequest(req)) {
      sendJson(res, 403, { error: { type: 'forbidden', message: LOCAL_ONLY_MESSAGE } })
      return true
    }

    const verdict = checkOrigin({
      method: req.method,
      host: req.headers.host,
      origin: /** @type {string | undefined} */ (req.headers.origin),
      secFetchSite: /** @type {string | undefined} */ (req.headers['sec-fetch-site']),
    }, { port: req.socket.localPort ?? 0, extraHosts: options.extraHosts })
    if (!verdict.ok) {
      sendJson(res, 403, { error: { type: 'forbidden', message: verdict.message } })
      return true
    }

    if (url.pathname === '/api/ai/status' && req.method === 'GET') {
      sendJson(res, 200, { configured: fake ? true : await hasCredentials(), fake: !!fake })
      return true
    }
    if (url.pathname !== '/api/ai/messages' || req.method !== 'POST') {
      sendJson(res, 404, { error: { type: 'not_found_error', message: 'Not found.' } })
      return true
    }
    if (!String(req.headers['content-type'] ?? '').startsWith('application/json')) {
      sendJson(res, 415, { error: { type: 'invalid_request_error', message: 'Send JSON.' } })
      return true
    }

    let body
    try {
      body = JSON.parse(await readBody(req))
    } catch (error) {
      const status = /** @type {{ status?: number }} */ (error).status ?? 400
      sendJson(res, status, { error: { type: 'invalid_request_error', message: status === 413 ? 'Request too large.' : 'Invalid JSON.' } })
      return true
    }
    const checked = validateMessagesRequest(body, { model: process.env.AI_MODEL })
    if (!checked.ok) {
      sendJson(res, checked.status, { error: { type: 'invalid_request_error', message: checked.message } })
      return true
    }
    if (!fake && !(await hasCredentials())) {
      sendJson(res, 401, { error: { type: 'authentication_error', message: 'No API credentials are configured on the server.' } })
      return true
    }

    // Closing the page or pressing Stop closes this response, which cancels the upstream request.
    const abort = new AbortController()
    res.on('close', () => {
      if (!res.writableFinished) abort.abort()
    })

    /** @type {AsyncIterable<unknown>} */
    let events
    try {
      if (fake) {
        const script = fake.reply(checked.params)
        const scripted = fake.events(script)
        events = (async function* () {
          for (const event of scripted) {
            if (abort.signal.aborted) return
            await sleep(script.delayMs ?? 20, abort.signal)
            yield event
          }
        })()
      } else {
        // A raw event stream passed through as it arrives; the browser accumulates it
        // with the SDK's BetaMessageStream, so tool inputs are parsed (and validated) there.
        const params = /** @type {Anthropic.Beta.MessageCreateParamsStreaming} */ ({ ...checked.params, stream: true })
        events = await getClient().beta.messages.create(params, { signal: abort.signal })
      }
    } catch (error) {
      if (abort.signal.aborted) return true
      const described = describeError(error)
      sendJson(res, described.status, { error: { type: described.type, message: described.message } })
      return true
    }

    res.writeHead(200, {
      'content-type': 'text/event-stream; charset=utf-8',
      'cache-control': 'no-store, no-transform',
      'x-accel-buffering': 'no',
      connection: 'keep-alive',
    })
    try {
      for await (const event of events) {
        if (abort.signal.aborted) break
        const type = /** @type {{ type?: string }} */ (event).type ?? 'message'
        res.write(`event: ${type}\ndata: ${JSON.stringify(event)}\n\n`)
      }
    } catch (error) {
      if (!abort.signal.aborted) {
        const described = describeError(error)
        res.write(`event: error\ndata: ${JSON.stringify({ type: 'error', error: { type: described.type, message: described.message } })}\n\n`)
      }
    }
    res.end()
    return true
  }

  return {
    handle,
    /** Forgets the SDK client, so the next request reads the credentials again (Settings › API keys). */
    reset() {
      client = null
    },
  }
}
