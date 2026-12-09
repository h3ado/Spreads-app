/**
 * How the browser reaches Claude: through the app's own server at /api/ai/*, which
 * holds the credentials. The server sends the raw stream events as Server-Sent
 * Events; here they are fed into the SDK's BetaMessageStream, which accumulates the
 * message (text, thinking, tool inputs) exactly as it does on a server. No SDK
 * client and no key exist in the page.
 *
 * Tests replace this with a scripted transport (tests/ai/fake-transport.ts) that
 * replays recorded event sequences, so they never call the API.
 */
import { BetaMessageStream } from '@anthropic-ai/sdk/lib/BetaMessageStream'
import type { AiRequestBody } from './request'

export interface AiStatus {
  configured: boolean
  /** The dev server's scripted stand-in is answering (AI_FAKE=1). */
  fake: boolean
}

export interface AiTransport {
  status(): Promise<AiStatus>
  /** Starts a streamed request. Rejects with ProxyError when the server refuses it. */
  open(body: AiRequestBody, signal: AbortSignal): Promise<BetaMessageStream>
}

/** An error reported by the proxy or the API, with the API's error type when known. */
export class ProxyError extends Error {
  constructor(readonly status: number, readonly type: string, message: string) {
    super(message)
    this.name = 'ProxyError'
  }
}

/**
 * Turns a byte stream of Server-Sent Events into the newline-delimited JSON that
 * `BetaMessageStream.fromReadableStream` reads. An `error` event fails the stream.
 */
export function sseToJsonLines(body: ReadableStream<Uint8Array>): ReadableStream<Uint8Array> {
  const decoder = new TextDecoder()
  const encoder = new TextEncoder()
  let buffer = ''
  const flush = (controller: TransformStreamDefaultController<Uint8Array>, frame: string) => {
    let event = 'message'
    const data: string[] = []
    for (const line of frame.split('\n')) {
      if (line.startsWith('event:')) event = line.slice(6).trim()
      else if (line.startsWith('data:')) data.push(line.slice(5).replace(/^ /, ''))
    }
    if (!data.length || event === 'ping') return
    const json = data.join('\n')
    if (event === 'error') {
      let parsed: { error?: { type?: string; message?: string } } = {}
      try {
        parsed = JSON.parse(json)
      } catch {
        // Fall through with the defaults below.
      }
      controller.error(new ProxyError(200, parsed.error?.type ?? 'api_error', parsed.error?.message ?? 'The stream failed.'))
      return
    }
    controller.enqueue(encoder.encode(`${json}\n`))
  }
  return body.pipeThrough(new TransformStream<Uint8Array, Uint8Array>({
    transform(chunk, controller) {
      buffer += decoder.decode(chunk, { stream: true }).replace(/\r\n/g, '\n')
      let end: number
      while ((end = buffer.indexOf('\n\n')) >= 0) {
        flush(controller, buffer.slice(0, end))
        buffer = buffer.slice(end + 2)
      }
    },
    flush(controller) {
      if (buffer.trim()) flush(controller, buffer)
    },
  }))
}

async function errorFrom(response: Response): Promise<ProxyError> {
  let type = 'api_error'
  let message = `The server answered ${response.status}.`
  try {
    const body = await response.json() as { error?: { type?: string; message?: string } }
    type = body.error?.type ?? type
    message = body.error?.message ?? message
  } catch {
    // Not JSON: keep the generic message.
  }
  return new ProxyError(response.status, type, message)
}

/** The real transport. `base` is the app's origin (the formula worker passes its own). */
export function httpTransport(base = ''): AiTransport {
  return {
    async status() {
      const response = await fetch(`${base}/api/ai/status`, { credentials: 'same-origin', cache: 'no-store' })
      if (!response.ok) throw await errorFrom(response)
      return await response.json() as AiStatus
    },
    async open(body, signal) {
      const response = await fetch(`${base}/api/ai/messages`, {
        method: 'POST',
        headers: { 'content-type': 'application/json' },
        body: JSON.stringify(body),
        credentials: 'same-origin',
        signal,
      })
      if (!response.ok || !response.body) throw await errorFrom(response)
      return BetaMessageStream.fromReadableStream(sseToJsonLines(response.body))
    },
  }
}
