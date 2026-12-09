import { mkdtempSync, writeFileSync } from 'node:fs'
import { createServer, type Server } from 'node:http'
import type { AddressInfo } from 'node:net'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { afterEach, describe, expect, it } from 'vitest'
import { createAiProxy } from '../../server/ai-proxy.mjs'
import { loadServerEnv } from '../../server/env.mjs'
import { fakeReply, scriptEvents } from '../../server/fake.mjs'
import { checkOrigin, DEFAULT_MODEL, FALLBACK_BETA, validateMessagesRequest } from '../../server/validate.mjs'

const minimal = { max_tokens: 100, messages: [{ role: 'user', content: 'hi' }] }

describe('request validation', () => {
  it('pins the model and adds the fallbacks beta', () => {
    const result = validateMessagesRequest(minimal)
    expect(result.ok).toBe(true)
    if (!result.ok) return
    expect(result.params.model).toBe(DEFAULT_MODEL)
    expect(result.params.model).toBe('claude-opus-5-5')
    expect(result.params.betas).toEqual([FALLBACK_BETA])
    expect(result.params.fallbacks).toBe('default')
  })

  it('lets server configuration override the model, never the browser', () => {
    expect(validateMessagesRequest({ ...minimal, model: 'claude-haiku-5-5' }).ok).toBe(false)
    const overridden = validateMessagesRequest(minimal, { model: 'claude-sonnet-5-5' })
    expect(overridden.ok && overridden.params.model).toBe('claude-sonnet-5-5')
  })

  it('refuses unknown fields, server tools, bad effort and oversize output', () => {
    expect(validateMessagesRequest({ ...minimal, temperature: 1 }).ok).toBe(false)
    expect(validateMessagesRequest({ ...minimal, tools: [{ type: 'web_fetch_20260318', name: 'web_fetch' }] }).ok).toBe(false)
    expect(validateMessagesRequest({ ...minimal, output_config: { effort: 'max' } }).ok).toBe(false)
    expect(validateMessagesRequest({ ...minimal, thinking: { type: 'enabled', budget_tokens: 1000 } }).ok).toBe(false)
    expect(validateMessagesRequest({ ...minimal, max_tokens: 200000 }).ok).toBe(false)
    expect(validateMessagesRequest({ ...minimal, messages: [] }).ok).toBe(false)
    expect(validateMessagesRequest({ ...minimal, messages: [{ role: 'system', content: 'x' }] }).ok).toBe(false)
  })

  it('accepts the fields the assistant sends', () => {
    const result = validateMessagesRequest({
      ...minimal,
      system: [{ type: 'text', text: 'x', cache_control: { type: 'ephemeral' } }],
      tools: [{ name: 'read_range', description: 'd', input_schema: { type: 'object' }, strict: true, eager_input_streaming: true }],
      thinking: { type: 'adaptive', display: 'summarized' },
      output_config: { effort: 'medium' },
    })
    expect(result.ok).toBe(true)
  })
})

describe('origin checks', () => {
  const server = { port: 5174 }
  it('accepts the app itself', () => {
    expect(checkOrigin({ method: 'POST', host: 'localhost:5174', origin: 'http://localhost:5174' }, server).ok).toBe(true)
    expect(checkOrigin({ method: 'GET', host: '127.0.0.1:5174' }, server).ok).toBe(true)
  })
  it('refuses other websites, DNS rebinding and origin-less posts', () => {
    expect(checkOrigin({ method: 'POST', host: 'localhost:5174', origin: 'https://evil.example' }, server).ok).toBe(false)
    expect(checkOrigin({ method: 'POST', host: 'evil.example:5174', origin: 'http://evil.example:5174' }, server).ok).toBe(false)
    expect(checkOrigin({ method: 'POST', host: 'localhost:5174' }, server).ok).toBe(false)
    expect(checkOrigin({ method: 'POST', host: 'localhost:5174', origin: 'http://localhost:9999' }, server).ok).toBe(false)
    expect(checkOrigin({ method: 'POST', host: 'localhost:5174', origin: 'http://localhost:5174', secFetchSite: 'cross-site' }, server).ok).toBe(false)
  })
})

describe('server env loading', () => {
  it('reads only ANTHROPIC_ and AI_ variables and never overrides the environment', () => {
    const dir = mkdtempSync(join(tmpdir(), 'ai-env-'))
    writeFileSync(join(dir, '.env.local'), 'AI_TEST_ONE="one"\nOTHER=nope\nAI_TEST_TWO=two\n')
    process.env.AI_TEST_TWO = 'kept'
    const loaded = loadServerEnv(dir)
    expect(loaded).toEqual(['AI_TEST_ONE'])
    expect(process.env.AI_TEST_ONE).toBe('one')
    expect(process.env.AI_TEST_TWO).toBe('kept')
    expect(process.env.OTHER).toBeUndefined()
    delete process.env.AI_TEST_ONE
    delete process.env.AI_TEST_TWO
  })
})

// ------------------------------------------------------------------ live server on an ephemeral port

let server: Server | null = null
afterEach(() => new Promise<void>((resolve) => {
  if (!server) return resolve()
  server.closeAllConnections()
  server.close(() => resolve())
  server = null
}))

interface Upstream {
  params: Record<string, unknown> | null
  signal: AbortSignal | null
}

async function start(options: { credentials: boolean; hang?: boolean }) {
  const upstream: Upstream = { params: null, signal: null }
  const client = {
    beta: {
      messages: {
        create: async (params: Record<string, unknown>, opts: { signal: AbortSignal }) => {
          upstream.params = params
          upstream.signal = opts.signal
          const events = scriptEvents({ content: [{ type: 'text', text: 'Hello there' }], stop_reason: 'end_turn' })
          return (async function* () {
            for (const event of events) yield event
            if (options.hang) await new Promise((resolve) => opts.signal.addEventListener('abort', resolve))
          })()
        },
      },
    },
  }
  const proxy = createAiProxy({ createClient: () => client as never, hasCredentials: async () => options.credentials })
  server = createServer((req, res) => {
    void proxy.handle(req, res).then((handled) => {
      if (!handled) res.writeHead(404).end()
    })
  })
  await new Promise<void>((resolve) => server!.listen(0, '127.0.0.1', resolve))
  const port = (server!.address() as AddressInfo).port
  return { port, base: `http://127.0.0.1:${port}`, upstream }
}

describe('proxy server', () => {
  it('reports whether credentials exist, as true/false only', async () => {
    const { base } = await start({ credentials: false })
    const response = await fetch(`${base}/api/ai/status`)
    expect(await response.json()).toEqual({ configured: false, fake: false })
  })

  it('refuses a request from another origin', async () => {
    const { base } = await start({ credentials: true })
    const response = await fetch(`${base}/api/ai/messages`, {
      method: 'POST',
      headers: { 'content-type': 'application/json', origin: 'https://evil.example' },
      body: JSON.stringify(minimal),
    })
    expect(response.status).toBe(403)
  })

  it('answers 401 without credentials and 400 on an invalid body', async () => {
    const noCreds = await start({ credentials: false })
    const post = (base: string, body: unknown) => fetch(`${base}/api/ai/messages`, {
      method: 'POST', headers: { 'content-type': 'application/json', origin: base }, body: JSON.stringify(body),
    })
    expect((await post(noCreds.base, minimal)).status).toBe(401)
    expect((await post(noCreds.base, { ...minimal, model: 'other' })).status).toBe(400)
  })

  it('streams SSE with the model, fallbacks and beta added server-side', async () => {
    const { base, upstream } = await start({ credentials: true })
    const response = await fetch(`${base}/api/ai/messages`, {
      method: 'POST', headers: { 'content-type': 'application/json', origin: base }, body: JSON.stringify(minimal),
    })
    expect(response.headers.get('content-type')).toContain('text/event-stream')
    const text = await response.text()
    expect(text).toContain('event: message_start')
    expect(text).toContain('"text_delta"')
    expect(upstream.params).toMatchObject({ model: 'claude-opus-5-5', betas: ['server-side-fallback-2026-07-01'], fallbacks: 'default', stream: true })
  })

  it('aborts the upstream request when the browser disconnects', async () => {
    const { base, upstream } = await start({ credentials: true, hang: true })
    const controller = new AbortController()
    const response = await fetch(`${base}/api/ai/messages`, {
      method: 'POST', headers: { 'content-type': 'application/json', origin: base }, body: JSON.stringify(minimal), signal: controller.signal,
    })
    const reader = response.body!.getReader()
    await reader.read()
    controller.abort()
    await expect.poll(() => upstream.signal?.aborted, { timeout: 2000 }).toBe(true)
  })
})

describe('fake API', () => {
  it('emits a complete event sequence', () => {
    const events = scriptEvents(fakeReply({ messages: [{ role: 'user', content: 'hello' }], tools: [{}] }))
    expect(events[0].type).toBe('message_start')
    expect(events.at(-1)!.type).toBe('message_stop')
  })
})
