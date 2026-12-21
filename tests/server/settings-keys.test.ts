/**
 * Settings › API keys for the browser version (server/settings-keys.mjs): validation, the
 * `.env.local` rewrite, the status shape (never a secret) and who may write. Fake keys only, in
 * temporary folders.
 */
import { existsSync, lstatSync, mkdtempSync, readdirSync, readFileSync, rmSync, symlinkSync, writeFileSync } from 'node:fs'
import { createRequire } from 'node:module'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { Readable } from 'node:stream'
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest'
import { userAgentProblem } from '../../server/edgar/client.mjs'
import { envSources, loadServerEnv } from '../../server/env.mjs'
import { createKeysEndpoint, KEY_FIELDS, keyStatus, MARKET_PROVIDERS, rewriteEnvText, validateKeyValue, writeEnvLocal } from '../../server/settings-keys.mjs'

const require = createRequire(import.meta.url)
const store = require('../../electron/settings-store.cjs') as { MARKET_PROVIDERS: string[] }

const FAKE_KEY = 'sk-ant-test-0000-not-a-real-key'
const FAKE_MARKET = 'fakemarketkey0000'
const TOKEN = 'A'.repeat(43)
const NAMES = [...Object.values(KEY_FIELDS), 'SPREADS_ENV_ROOT', 'SPREADS_DESKTOP', 'SPREADS_SKIP_REPO_ENV', 'MARKET_FAKE']

let saved: Record<string, string | undefined> = {}
let dir = ''

beforeEach(() => {
  saved = Object.fromEntries(NAMES.map((name) => [name, process.env[name]]))
  for (const name of NAMES) delete process.env[name]
  for (const name of Object.values(KEY_FIELDS)) envSources().delete(name)
  dir = mkdtempSync(join(tmpdir(), 'spreads-keys-'))
})

afterEach(() => {
  for (const [name, value] of Object.entries(saved)) {
    if (value === undefined) delete process.env[name]
    else process.env[name] = value
  }
  for (const name of Object.values(KEY_FIELDS)) envSources().delete(name)
  rmSync(dir, { recursive: true, force: true })
})

describe('validateKeyValue', () => {
  it('accepts a Claude API key, refuses other shapes and sign-in tokens', () => {
    expect(validateKeyValue('anthropicKey', FAKE_KEY)).toEqual({ ok: true, value: FAKE_KEY })
    expect(validateKeyValue('anthropicKey', `  ${FAKE_KEY}  `)).toEqual({ ok: true, value: FAKE_KEY })
    for (const bad of ['not-a-key-at-all-0000', 'sk-ant-oat01-0000000000000000', 'sk-ant-short', `${FAKE_KEY} x`, `${FAKE_KEY}\nMARKET_PROVIDER=fake`, 'sk-ant-test=0000000000000', 42, {}]) {
      const result = validateKeyValue('anthropicKey', bad)
      expect(result.ok, String(bad)).toBe(false)
      if (!result.ok && typeof bad === 'string') expect(result.message).not.toContain(bad)
    }
  })

  it('null and "" remove; whitespace alone is a mistake', () => {
    expect(validateKeyValue('marketKey', null)).toEqual({ ok: true, value: null })
    expect(validateKeyValue('marketKey', '')).toEqual({ ok: true, value: null })
    expect(validateKeyValue('marketKey', '   ').ok).toBe(false)
  })

  it('market keys: size cap and a safe character set', () => {
    expect(validateKeyValue('marketKey', FAKE_MARKET).ok).toBe(true)
    for (const bad of ['short', 'a'.repeat(257), 'has space0000', 'abc=def0000', 'abc"def0000', 'abc$def0000', 'abc\ndef0000', 'abc#def0000']) expect(validateKeyValue('marketKey', bad).ok, bad).toBe(false)
  })

  it('providers: the desktop list, the providers folder, fake only in fake mode', () => {
    expect([...MARKET_PROVIDERS]).toEqual(store.MARKET_PROVIDERS)
    const files = readdirSync(join(__dirname, '../../server/market/providers')).filter((f) => f.endsWith('.mjs')).map((f) => f.replace(/\.mjs$/, ''))
    expect([...MARKET_PROVIDERS].sort()).toEqual(files.filter((f) => f !== 'fake' && f !== 'frankfurter').sort())
    for (const name of MARKET_PROVIDERS) expect(validateKeyValue('marketProvider', name).ok).toBe(true)
    expect(validateKeyValue('marketProvider', 'fake').ok).toBe(false)
    expect(validateKeyValue('marketProvider', 'fake', { allowFake: true }).ok).toBe(true)
    expect(validateKeyValue('marketProvider', '../evil').ok).toBe(false)
  })

  it('SEC user agent: the EDGAR rule, plus no quotes or $', () => {
    expect(validateKeyValue('secUserAgent', 'Spreads/1.0 me@mail.test')).toEqual({ ok: true, value: 'Spreads/1.0 me@mail.test' })
    for (const bad of ['Spreads/1.0', 'Spreads/1.0 you@example.com', 'x@y.z', 'Spreads "1.0" me@mail.test', 'Spreads $HOME me@mail.test', 'Spreads/1.0 me@mail.test\nANTHROPIC_API_KEY=x']) {
      expect(validateKeyValue('secUserAgent', bad).ok, bad).toBe(false)
      if (!bad.includes('"') && !bad.includes('$')) expect(userAgentProblem(bad), bad).not.toBeNull()
    }
  })
})

describe('.env.local rewriting', () => {
  it('keeps other lines and comments, replaces in place, appends, removes, drops duplicates', () => {
    const before = '# my settings\nexport ANTHROPIC_API_KEY=old-value\nCONN_SALES_URL=https://x.test\n\nMARKET_API_KEY=a\nMARKET_API_KEY=b\n'
    const after = rewriteEnvText(before, { ANTHROPIC_API_KEY: FAKE_KEY, MARKET_API_KEY: null, SEC_USER_AGENT: 'Spreads/1.0 me@mail.test' })
    expect(after).toBe(`# my settings\nANTHROPIC_API_KEY=${FAKE_KEY}\nCONN_SALES_URL=https://x.test\n\nSEC_USER_AGENT=Spreads/1.0 me@mail.test\n`)
    expect(rewriteEnvText('', { MARKET_PROVIDER: 'fmp' })).toBe('MARKET_PROVIDER=fmp\n')
    expect(rewriteEnvText('A_X=1\r\nMARKET_PROVIDER=none', { MARKET_PROVIDER: 'fmp' })).toBe('A_X=1\r\nMARKET_PROVIDER=fmp\r\n')
    expect(rewriteEnvText('MARKET_PROVIDER=fmp\n', { MARKET_PROVIDER: null })).toBe('')
  })

  it('writes atomically with mode 600 and reads back with loadServerEnv', () => {
    writeFileSync(join(dir, '.env.local'), '# keep me\nCOLLAB_OWNERS=me\n', { mode: 0o644 })
    writeEnvLocal(dir, { ANTHROPIC_API_KEY: FAKE_KEY, MARKET_PROVIDER: 'fmp' })
    const path = join(dir, '.env.local')
    expect(lstatSync(path).mode & 0o777).toBe(0o600)
    expect(readFileSync(path, 'utf8')).toBe(`# keep me\nCOLLAB_OWNERS=me\nANTHROPIC_API_KEY=${FAKE_KEY}\nMARKET_PROVIDER=fmp\n`)
    // No temporary file left behind, and .env never written.
    expect(readdirSync(dir).sort()).toEqual(['.env.local'])
    const owners = process.env.COLLAB_OWNERS
    loadServerEnv(dir)
    expect(process.env.ANTHROPIC_API_KEY).toBe(FAKE_KEY)
    expect(process.env.MARKET_PROVIDER).toBe('fmp')
    expect(envSources().get('ANTHROPIC_API_KEY')).toBe('.env.local')
    if (owners === undefined) delete process.env.COLLAB_OWNERS
    envSources().delete('COLLAB_OWNERS')
  })

  it('creates the file when there is none, and refuses a symlink', () => {
    writeEnvLocal(dir, { MARKET_PROVIDER: 'none' })
    expect(readFileSync(join(dir, '.env.local'), 'utf8')).toBe('MARKET_PROVIDER=none\n')
    rmSync(join(dir, '.env.local'))
    writeFileSync(join(dir, 'elsewhere'), 'X=1\n')
    symlinkSync(join(dir, 'elsewhere'), join(dir, '.env.local'))
    expect(() => writeEnvLocal(dir, { MARKET_PROVIDER: 'fmp' })).toThrow(/link/)
    expect(readFileSync(join(dir, 'elsewhere'), 'utf8')).toBe('X=1\n')
  })
})

describe('status', () => {
  it('never carries a secret value', () => {
    process.env.ANTHROPIC_API_KEY = FAKE_KEY
    envSources().set('ANTHROPIC_API_KEY', '.env.local')
    process.env.MARKET_API_KEY = FAKE_MARKET
    process.env.MARKET_PROVIDER = 'fmp'
    process.env.SEC_USER_AGENT = 'Spreads/1.0 me@mail.test'
    const status = keyStatus({ writable: true })
    const text = JSON.stringify(status)
    expect(text).not.toContain(FAKE_KEY)
    expect(text).not.toContain(FAKE_MARKET)
    expect(text).not.toContain('0000')
    expect(status.anthropicKey).toEqual({ set: true, source: 'file' })
    expect(status.marketKey).toEqual({ set: true, source: 'env' })
    expect(status.marketProvider).toEqual({ set: true, source: 'env', value: 'fmp' })
    expect(status.secUserAgent).toEqual({ set: true, source: 'env', value: 'Spreads/1.0 me@mail.test' })
    expect(status.providers).toEqual([...MARKET_PROVIDERS])
  })
})

type Reply = { status: number; body: any }

function call(endpoint: ReturnType<typeof createKeysEndpoint>, options: { method?: string; body?: unknown; remote?: string; token?: boolean; origin?: string | null; host?: string; raw?: string; type?: string }): Promise<Reply> {
  const raw = options.raw ?? (options.body === undefined ? '' : JSON.stringify(options.body))
  const headers: Record<string, string> = { host: options.host ?? 'localhost:5555', 'content-type': options.type ?? 'application/json' }
  if (options.origin !== null) headers.origin = options.origin ?? 'http://localhost:5555'
  if (options.token !== false) {
    headers.cookie = `sa_page=${TOKEN}`
    headers['x-sa-page'] = TOKEN
  }
  const req = Object.assign(Readable.from(raw ? [Buffer.from(raw)] : []), {
    url: '/api/settings/keys',
    method: options.method ?? 'POST',
    headers,
    socket: { remoteAddress: options.remote ?? '127.0.0.1', localPort: 5555 },
  })
  return new Promise((resolve) => {
    let status = 0
    const res = {
      headersSent: false,
      setHeader: () => undefined,
      writeHead(code: number) {
        status = code
        return res
      },
      end(text: string) {
        resolve({ status, body: JSON.parse(text) })
      },
    }
    void endpoint.handle(req as never, res as never)
  })
}

describe('POST /api/settings/keys', () => {
  const make = (extra: Partial<Parameters<typeof createKeysEndpoint>[0]> = {}) => {
    const onChange = vi.fn()
    const log = vi.fn()
    const endpoint = createKeysEndpoint({ root: dir, desktop: () => false, onChange, log, ...extra })
    return { endpoint, onChange, log }
  }

  it('saves, updates process.env, resets the proxies, answers status without the key, never logs it', async () => {
    const { endpoint, onChange, log } = make()
    const reply = await call(endpoint, { body: { anthropicKey: FAKE_KEY, marketProvider: 'fmp', marketKey: FAKE_MARKET, secUserAgent: 'Spreads/1.0 me@mail.test' } })
    expect(reply.status).toBe(200)
    expect(JSON.stringify(reply.body)).not.toContain(FAKE_KEY)
    expect(JSON.stringify(reply.body)).not.toContain(FAKE_MARKET)
    expect(reply.body.anthropicKey).toEqual({ set: true, source: 'file' })
    expect(reply.body.marketProvider.value).toBe('fmp')
    expect(process.env.ANTHROPIC_API_KEY).toBe(FAKE_KEY)
    expect(onChange).toHaveBeenCalledOnce()
    expect(JSON.stringify(log.mock.calls)).not.toContain(FAKE_KEY)
    expect(JSON.stringify(log.mock.calls)).not.toContain(FAKE_MARKET)
    expect(lstatSync(join(dir, '.env.local')).mode & 0o777).toBe(0o600)
    expect(existsSync(join(dir, '.env'))).toBe(false)

    const removed = await call(endpoint, { body: { anthropicKey: null, marketKey: '' } })
    expect(removed.status).toBe(200)
    expect(removed.body.anthropicKey).toEqual({ set: false, source: null })
    expect(process.env.ANTHROPIC_API_KEY).toBeUndefined()
    expect(readFileSync(join(dir, '.env.local'), 'utf8')).toBe('MARKET_PROVIDER=fmp\nSEC_USER_AGENT=Spreads/1.0 me@mail.test\n')

    const got = await call(endpoint, { method: 'GET', origin: null })
    expect(got.status).toBe(200)
    expect(got.body.writable).toBe(true)
  })

  it('writes under SPREADS_ENV_ROOT when it is set', async () => {
    const other = mkdtempSync(join(tmpdir(), 'spreads-keys-root-'))
    process.env.SPREADS_ENV_ROOT = other
    try {
      const { endpoint } = make()
      expect((await call(endpoint, { body: { marketProvider: 'polygon' } })).status).toBe(200)
      expect(readFileSync(join(other, '.env.local'), 'utf8')).toBe('MARKET_PROVIDER=polygon\n')
      expect(existsSync(join(dir, '.env.local'))).toBe(false)
    } finally {
      rmSync(other, { recursive: true, force: true })
    }
  })

  it('refuses invalid values without writing or echoing them', async () => {
    const { endpoint, onChange } = make()
    for (const body of [{ anthropicKey: 'nope-0000' }, { marketKey: 'a b c d e f g' }, { marketProvider: 'fake' }, { secUserAgent: 'Spreads/1.0 you@example.com' }, { anthropicKey: `${FAKE_KEY}\nCOLLAB_LAN=1` }, { other: 'x' }, {}]) {
      const reply = await call(endpoint, { body })
      expect(reply.status, JSON.stringify(body)).toBe(400)
      expect(JSON.stringify(reply.body)).not.toContain('nope-0000')
    }
    expect((await call(endpoint, { raw: '[1]' })).status).toBe(400)
    expect((await call(endpoint, { raw: 'not json' })).status).toBe(400)
    expect((await call(endpoint, { raw: JSON.stringify({ marketKey: 'x'.repeat(5000) }) })).status).toBe(413)
    expect((await call(endpoint, { body: { marketKey: FAKE_MARKET }, type: 'text/plain' })).status).toBe(415)
    expect(existsSync(join(dir, '.env.local'))).toBe(false)
    expect(onChange).not.toHaveBeenCalled()
  })

  it('refuses another device, a missing page token, a foreign Origin or Host, and a missing Origin', async () => {
    const { endpoint } = make()
    const body = { anthropicKey: FAKE_KEY }
    expect((await call(endpoint, { body, remote: '192.168.1.20' })).status).toBe(403)
    expect((await call(endpoint, { method: 'GET', remote: '192.168.1.20' })).status).toBe(403)
    expect((await call(endpoint, { body, token: false })).status).toBe(403)
    expect((await call(endpoint, { body, origin: 'http://evil.test' })).status).toBe(403)
    expect((await call(endpoint, { body, origin: null })).status).toBe(403)
    expect((await call(endpoint, { body, host: 'mac.local:5555', origin: 'http://mac.local:5555' })).status).toBe(403)
    expect(existsSync(join(dir, '.env.local'))).toBe(false)
  })

  it('refuses in LAN mode, while a relay is open, inside the desktop app, and without .env.local', async () => {
    const body = { anthropicKey: FAKE_KEY }
    const lan = await call(make({ lanEnabled: () => true }).endpoint, { body })
    expect(lan.status).toBe(403)
    expect(lan.body.error).toMatch(/LAN/)
    expect(lan.body.status.writable).toBe(false)
    expect((await call(make({ relayActive: () => true }).endpoint, { body })).status).toBe(403)
    const desktop = await call(make({ desktop: () => true }).endpoint, { body })
    expect(desktop.status).toBe(403)
    expect(desktop.body.error).toMatch(/Keychain/)
    process.env.SPREADS_DESKTOP = '1'
    expect((await call(createKeysEndpoint({ root: dir, log: () => undefined }), { body })).status).toBe(403)
    delete process.env.SPREADS_DESKTOP
    process.env.SPREADS_SKIP_REPO_ENV = '1'
    expect((await call(make().endpoint, { body })).status).toBe(403)
    delete process.env.SPREADS_SKIP_REPO_ENV
    const status = await call(make({ lanEnabled: () => true }).endpoint, { method: 'GET', origin: null })
    expect(status.status).toBe(200)
    expect(status.body.writable).toBe(false)
    expect(existsSync(join(dir, '.env.local'))).toBe(false)
  })

  it('refuses to override a value from the environment or .env', async () => {
    process.env.ANTHROPIC_API_KEY = FAKE_KEY
    const { endpoint } = make()
    const reply = await call(endpoint, { body: { anthropicKey: 'sk-ant-test-1111-not-a-real-key' } })
    expect(reply.status).toBe(409)
    expect(reply.body.error).toMatch(/environment/)
    expect(JSON.stringify(reply.body)).not.toContain(FAKE_KEY)
    process.env.MARKET_PROVIDER = 'fmp'
    envSources().set('MARKET_PROVIDER', '.env')
    expect((await call(endpoint, { body: { marketProvider: null } })).status).toBe(409)
    expect(existsSync(join(dir, '.env.local'))).toBe(false)
  })

  it('allows the fake provider only on the dev server in fake mode', async () => {
    process.env.MARKET_FAKE = '1'
    expect((await call(make({ dev: true }).endpoint, { body: { marketProvider: 'fake' } })).status).toBe(200)
    expect((await call(make({ dev: false }).endpoint, { body: { marketProvider: 'fake' } })).status).toBe(400)
  })
})
