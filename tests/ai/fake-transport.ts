/**
 * A scripted transport for tests: each request is answered with the next recorded
 * reply, sent through the same SSE decoding and SDK stream accumulation as the real
 * transport. Never touches the network or needs credentials.
 */
import { BetaMessageStream } from '@anthropic-ai/sdk/lib/BetaMessageStream'
import { scriptEvents } from '../../server/fake.mjs'
import type { AiRequestBody } from '../../src/ai/request'
import { type AiTransport, ProxyError, sseToJsonLines } from '../../src/ai/transport'

export type ScriptBlock =
  | { type: 'text'; text: string }
  | { type: 'thinking'; thinking: string }
  | { type: 'tool_use'; id: string; name: string; input: unknown }
  | { type: 'fallback'; from: { model: string }; to: { model: string } }

export interface Reply {
  content: ScriptBlock[]
  stop_reason: string
  stop_details?: unknown
  model?: string
  usage?: Record<string, unknown>
  /** Stop sending after the first events and wait for an abort. */
  hang?: boolean
  /** Refuse with this HTTP status instead of streaming. */
  httpError?: { status: number; type: string; message: string }
}

export const text = (value: string): Reply => ({ content: [{ type: 'text', text: value }], stop_reason: 'end_turn' })
export const tools = (...uses: Array<[id: string, name: string, input: unknown]>): Reply => ({
  content: uses.map(([id, name, input]) => ({ type: 'tool_use', id, name, input })),
  stop_reason: 'tool_use',
})

export function scriptedTransport(replies: Array<Reply | ((body: AiRequestBody) => Reply)>) {
  const bodies: AiRequestBody[] = []
  let index = 0
  const transport: AiTransport = {
    status: async () => ({ configured: true, fake: true }),
    async open(body, signal) {
      // Recorded as sent: a deep copy, since the session keeps appending to its history.
      bodies.push(JSON.parse(JSON.stringify(body)))
      const next = replies[Math.min(index++, replies.length - 1)]
      const reply = typeof next === 'function' ? next(body) : next
      if (reply.httpError) throw new ProxyError(reply.httpError.status, reply.httpError.type, reply.httpError.message)
      const events = scriptEvents(reply as never)
      const encoder = new TextEncoder()
      const sse = new ReadableStream<Uint8Array>({
        async start(controller) {
          const send = (event: Record<string, unknown>) => controller.enqueue(encoder.encode(`event: ${String(event.type)}\ndata: ${JSON.stringify(event)}\n\n`))
          if (reply.hang) {
            send(events[0])
            send(events[1])
            send(events[2])
            await new Promise<void>((resolve) => signal.addEventListener('abort', () => resolve(), { once: true }))
            controller.error(new DOMException('Aborted', 'AbortError'))
            return
          }
          for (const event of events) send(event)
          controller.close()
        },
      })
      return BetaMessageStream.fromReadableStream(sseToJsonLines(sse))
    },
  }
  return { transport, bodies, count: () => index }
}
