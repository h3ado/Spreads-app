import { existsSync, mkdtempSync, readdirSync, readFileSync, rmSync, statSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest'
import * as core from '../../electron/core.cjs'
import * as store from '../../electron/settings-store.cjs'
import * as settingsWindow from '../../electron/settings-window.cjs'
import * as server from '../../electron/server.cjs'
import { userAgentProblem as serverUserAgentProblem } from '../../server/edgar/client.mjs'
import { RelaySettings, validateRelayUrl as serverValidateRelayUrl } from '../../server/collab/relay-proxy.mjs'
import { loadServerEnv } from '../../server/env.mjs'
import { scrub } from '../../src/diagnostics/scrub'

/**
 * Spreads › Settings… (electron/settings-store.cjs, electron/settings-window.cjs): a fake
 * safeStorage stands in for the Keychain, so these tests never touch the user's real one, and
 * every key is an obviously fake value in a throwaway folder.
 */

const FAKE_KEY = 'test-key-not-real-0123456789abcdef'
const FAKE_MARKET_KEY = 'test-market-key-not-real-42'

/** Reversible but not plain text, like the real thing; counts its calls. */
function fakeSafeStorage(available = true) {
  return {
    calls: 0,
    isEncryptionAvailable: vi.fn(() => available),
    encryptString(text: string) {
      this.calls++
      return Buffer.from(`fake:${Buffer.from(text).reverse().toString('hex')}`)
    },
    decryptString(data: Buffer) {
      const text = data.toString()
      if (!text.startsWith('fake:')) throw new Error('bad blob')
      return Buffer.from(text.slice(5), 'hex').reverse().toString()
    },
  }
}

let dir = ''
beforeEach(() => {
  dir = mkdtempSync(join(tmpdir(), 'spreads-settings-'))
})
afterEach(() => {
  rmSync(dir, { recursive: true, force: true })
})

const make = (available = true) => {
  const safe = fakeSafeStorage(available)
  return { safe, s: store.createSettingsStore({ dir, safeStorage: safe }) }
}

describe('secrets in the Keychain (safeStorage)', () => {
  it('round-trips a key through encryption into the server environment', () => {
    const { s, safe } = make()
    s.set('aiKey', FAKE_KEY)
    s.set('marketKey', `  ${FAKE_MARKET_KEY}  `)
    expect(safe.calls).toBe(2)
    const { env, failed } = s.serverEnv()
    expect(env.ANTHROPIC_API_KEY).toBe(FAKE_KEY)
    expect(env.MARKET_API_KEY).toBe(FAKE_MARKET_KEY)
    expect(failed).toEqual([])
  })

  it('never writes the key in plain text, and secrets.json is mode 600', () => {
    const { s } = make()
    s.set('aiKey', FAKE_KEY)
    const file = join(dir, 'secrets.json')
    const text = readFileSync(file, 'utf8')
    expect(text).not.toContain(FAKE_KEY)
    expect(text).not.toContain(Buffer.from(FAKE_KEY).toString('base64'))
    expect(text).not.toContain(Buffer.from(FAKE_KEY).toString('hex'))
    expect(statSync(file).mode & 0o777).toBe(0o600)
    s.set('secUserAgent', 'Spreads/1.0 me@mail.test')
    expect(statSync(join(dir, 'settings.json')).mode & 0o777).toBe(0o600)
    // No temp files left behind.
    expect(readdirSync(dir).filter((f) => f.endsWith('.tmp'))).toEqual([])
  })

  it('refuses to save a secret when encryption is unavailable, and never falls back to plain text', () => {
    const { s } = make(false)
    expect(() => s.set('aiKey', FAKE_KEY)).toThrowError(store.ENCRYPTION_UNAVAILABLE)
    try {
      s.set('aiKey', FAKE_KEY)
    } catch (error) {
      expect((error as { code?: string }).code).toBe('encryption-unavailable')
    }
    expect(existsSync(join(dir, 'secrets.json'))).toBe(false)
    expect(readdirSync(dir).some((f) => readFileSync(join(dir, f), 'utf8').includes(FAKE_KEY))).toBe(false)
    // Non-secret settings still save.
    s.set('marketProvider', 'fmp')
    expect(s.status().values.marketProvider).toBe('fmp')
  })

  it('skips a blob that no longer decrypts (another Mac, a reset Keychain)', () => {
    const { s } = make()
    s.set('aiKey', FAKE_KEY)
    writeFileSync(join(dir, 'secrets.json'), JSON.stringify({ version: 1, secrets: { aiKey: Buffer.from('garbage').toString('base64') } }))
    expect(s.serverEnv()).toMatchObject({ env: {}, failed: ['aiKey'] })
  })

  it('clear removes the blob', () => {
    const { s } = make()
    s.set('aiKey', FAKE_KEY)
    s.clear('aiKey')
    expect(s.status().secrets.aiKey).toBe(false)
    expect(s.serverEnv().env.ANTHROPIC_API_KEY).toBeUndefined()
    expect(s.hasSecrets()).toBe(false)
  })

  it('status() reports booleans and non-secret values only', () => {
    const { s } = make()
    s.set('aiKey', FAKE_KEY)
    s.set('marketKey', FAKE_MARKET_KEY)
    s.set('marketProvider', 'polygon')
    const status = s.status()
    expect(status.secrets).toEqual({ aiKey: true, marketKey: true })
    const text = JSON.stringify(status)
    expect(text).not.toContain(FAKE_KEY)
    expect(text).not.toContain(FAKE_MARKET_KEY)
    expect(text).not.toContain(readFileSync(join(dir, 'secrets.json'), 'utf8').match(/"aiKey": "([^"]+)"/)![1])
  })

  it('checks every field and never quotes a key in its messages', () => {
    const { s } = make()
    for (const [field, value] of [['aiKey', 'short'], ['aiKey', 'has space in it'], ['aiKey', 42], ['marketProvider', 'fake'], ['marketProvider', 'evil'], ['fxProvider', 'fmp'], ['lan', 'yes'], ['relayUrl', 'ws://relay.example.org'], ['nope', 'x']] as const) {
      expect(() => s.set(field, value), `${field}=${value}`).toThrow(store.SettingsError)
    }
    try {
      s.set('aiKey', 'bad key with spaces test-key-not-real')
    } catch (error) {
      expect(String(error)).not.toContain('test-key-not-real')
    }
  })
})

describe('non-secret settings', () => {
  it('SEC_USER_AGENT follows the server rule (refuses example.com, requires an e-mail)', () => {
    const { s } = make()
    expect(() => s.set('secUserAgent', 'MyApp/1.0 me@example.com')).toThrow(/example address/)
    expect(() => s.set('secUserAgent', 'MyApp/1.0 no email')).toThrow(/e-mail/)
    s.set('secUserAgent', '  MyApp/1.0 me@mail.test ')
    expect(s.status().values.secUserAgent).toBe('MyApp/1.0 me@mail.test')
    expect(s.serverEnv().env.SEC_USER_AGENT).toBe('MyApp/1.0 me@mail.test')
    const samples = [undefined, '', 'short', 'MyApp/1.0 me@example.com', 'MyApp/1.0 me@EXAMPLE.org', 'MyApp/1.0 nobody', 'MyApp/1.0 me@mail.test', 'x'.repeat(201) + '@a.bc', 'Café/1.0 me@mail.test']
    for (const sample of samples) expect(store.userAgentProblem(sample) === null, String(sample)).toBe(serverUserAgentProblem(sample) === null)
  })

  it('the relay address follows the server rule and lands in the list Share… uses', () => {
    const samples = ['https://relay.example.org/', 'wss://relay.example.org/r', 'ws://relay.example.org', 'ws://127.0.0.1:7000', 'http://localhost:1', 'https://u:p@r.example.org', 'https://r.example.org/?x', 'https://r.example.org/#k', 'ftp://r.example.org', 'nonsense', 42]
    for (const sample of samples) expect(store.validateRelayUrl(sample), String(sample)).toBe(serverValidateRelayUrl(sample))
    const collab = join(dir, 'collab-data')
    const s = store.createSettingsStore({ dir, safeStorage: fakeSafeStorage(), collabDataDir: collab })
    s.set('relayUrl', 'https://relay.example.org/')
    s.set('relayUrl', 'wss://second.example.org')
    expect(new RelaySettings(collab).list()).toEqual(['wss://second.example.org', 'wss://relay.example.org'])
    expect(s.status().values.relayUrl).toBe('wss://second.example.org')
    s.clear('relayUrl')
    expect(new RelaySettings(collab).list()).toEqual(['wss://relay.example.org'])
  })

  it('LAN sharing is off by default and becomes COLLAB_LAN=1 when on', () => {
    const { s } = make()
    expect(s.status().values.lan).toBe(false)
    expect(s.serverEnv()).toMatchObject({ lan: false, env: {} })
    s.set('lan', true)
    expect(s.serverEnv()).toMatchObject({ lan: true, env: { COLLAB_LAN: '1' } })
  })

  it('offers the market providers in server/market/providers (not the dev stand-in, not the FX-only one)', () => {
    const files = readdirSync(join(__dirname, '../../server/market/providers')).filter((f) => f.endsWith('.mjs')).map((f) => f.replace(/\.mjs$/, ''))
    expect([...store.MARKET_PROVIDERS].sort()).toEqual(files.filter((f) => f !== 'fake' && f !== 'frankfurter').sort())
    expect(store.FX_PROVIDERS).toContain('frankfurter')
  })
})

describe('precedence: Settings > environment > userData/.env.local > repo .env.local', () => {
  it('serverEnvironment puts Settings first and keeps the safety rules', () => {
    const env = core.serverEnvironment(
      { ANTHROPIC_API_KEY: 'from-shell-not-real', MARKET_PROVIDER: 'shell', SEC_USER_AGENT: 'Shell/1 s@mail.test', HOST: '0.0.0.0', PATH: '/bin' },
      { ANTHROPIC_API_KEY: 'from-file-not-real', MARKET_API_KEY: 'file-market-not-real', SEC_USER_AGENT: 'File/1 f@mail.test' },
      { port: 5555, dataDir: '/d', fromSettings: { ANTHROPIC_API_KEY: FAKE_KEY, MARKET_PROVIDER: 'fmp', HOST: '0.0.0.0', PATH: '/evil' } },
    )
    expect(env.ANTHROPIC_API_KEY).toBe(FAKE_KEY)
    expect(env.MARKET_PROVIDER).toBe('fmp')
    expect(env.SEC_USER_AGENT).toBe('Shell/1 s@mail.test')
    expect(env.MARKET_API_KEY).toBe('file-market-not-real')
    // Settings cannot set anything else (bind address, PATH).
    expect(env.HOST).toBe('127.0.0.1')
    expect(env.PATH).toBe('/bin')
    expect(env.SPREADS_SKIP_REPO_ENV).toBeUndefined()
  })

  it('a packed app never reads the repo .env.local', () => {
    expect(core.serverEnvironment({}, {}, { port: 1, dataDir: '/d', packaged: true }).SPREADS_SKIP_REPO_ENV).toBe('1')
    // …and a stray value from the shell cannot turn that off in development.
    expect(core.serverEnvironment({ SPREADS_SKIP_REPO_ENV: '1' }, {}, { port: 1, dataDir: '/d' }).SPREADS_SKIP_REPO_ENV).toBeUndefined()
    writeFileSync(join(dir, '.env.local'), 'SEC_USER_AGENT=Repo/1.0 r@mail.test\n')
    const saved = { ...process.env }
    try {
      delete process.env.SEC_USER_AGENT
      process.env.SPREADS_SKIP_REPO_ENV = '1'
      expect(loadServerEnv(dir)).toEqual([])
      expect(process.env.SEC_USER_AGENT).toBeUndefined()
      delete process.env.SPREADS_SKIP_REPO_ENV
      expect(loadServerEnv(dir)).toEqual(['SEC_USER_AGENT'])
      // Already-set variables (Settings, then the shell, then userData/.env.local, all passed by the shell) win.
      process.env.SEC_USER_AGENT = 'Settings/1.0 s@mail.test'
      loadServerEnv(dir)
      expect(process.env.SEC_USER_AGENT).toBe('Settings/1.0 s@mail.test')
    } finally {
      for (const key of Object.keys(process.env)) if (!(key in saved)) delete process.env[key]
      Object.assign(process.env, saved)
    }
  })

  it('names where the AI key comes from, never its value', () => {
    expect(server.sourceOf({ ANTHROPIC_API_KEY: 'a' }, { ANTHROPIC_API_KEY: 'b' }, { ANTHROPIC_API_KEY: 'c' }, {}, 'ANTHROPIC_API_KEY')).toBe('settings')
    expect(server.sourceOf({}, { ANTHROPIC_API_KEY: 'b' }, { ANTHROPIC_API_KEY: 'c' }, {}, 'ANTHROPIC_API_KEY')).toBe('environment')
    expect(server.sourceOf({}, {}, { ANTHROPIC_API_KEY: 'c' }, { ANTHROPIC_API_KEY: 'd' }, 'ANTHROPIC_API_KEY')).toBe('env-file')
    expect(server.sourceOf({}, {}, {}, { ANTHROPIC_API_KEY: 'd' }, 'ANTHROPIC_API_KEY')).toBe('repo-env-file')
    expect(server.sourceOf({}, {}, {}, {}, 'ANTHROPIC_API_KEY')).toBeNull()
  })
})

describe('one-time import from .env.local', () => {
  it('encrypts the keys, keeps other lines, and renames the file .env.local.imported', () => {
    const { s } = make()
    const file = join(dir, '.env.local')
    writeFileSync(file, `# mine\nANTHROPIC_API_KEY=${FAKE_KEY}\nMARKET_PROVIDER=fmp\nMARKET_API_KEY="${FAKE_MARKET_KEY}"\nCONN_SALES_TOKEN=conn-token-not-real\nSEC_USER_AGENT=Me/1.0 me@example.com\n`)
    expect(store.hasImportableSecrets(readFileSync(file, 'utf8'))).toBe(true)
    const imported = s.importEnvFile(file)
    // The example-address user agent is refused, so it stays in the file.
    expect(imported.sort()).toEqual(['ANTHROPIC_API_KEY', 'MARKET_API_KEY', 'MARKET_PROVIDER'])
    expect(existsSync(`${file}.imported`)).toBe(true)
    const rest = readFileSync(file, 'utf8')
    expect(rest).toContain('CONN_SALES_TOKEN=conn-token-not-real')
    expect(rest).toContain('SEC_USER_AGENT=')
    expect(rest).not.toContain(FAKE_KEY)
    expect(statSync(file).mode & 0o777).toBe(0o600)
    expect(s.serverEnv().env).toMatchObject({ ANTHROPIC_API_KEY: FAKE_KEY, MARKET_API_KEY: FAKE_MARKET_KEY, MARKET_PROVIDER: 'fmp' })
    expect(readFileSync(join(dir, 'secrets.json'), 'utf8')).not.toContain(FAKE_KEY)
  })

  it('leaves no .env.local when every line was imported', () => {
    const { s } = make()
    const file = join(dir, '.env.local')
    writeFileSync(file, `ANTHROPIC_API_KEY=${FAKE_KEY}\n`)
    s.importEnvFile(file)
    expect(existsSync(file)).toBe(false)
    expect(existsSync(`${file}.imported`)).toBe(true)
  })

  it('touches nothing when encryption is unavailable', () => {
    const { s } = make(false)
    const file = join(dir, '.env.local')
    writeFileSync(file, `ANTHROPIC_API_KEY=${FAKE_KEY}\n`)
    expect(() => s.importEnvFile(file)).toThrow(store.SettingsError)
    expect(readFileSync(file, 'utf8')).toContain(FAKE_KEY)
    expect(existsSync(`${file}.imported`)).toBe(false)
    expect(existsSync(join(dir, 'secrets.json'))).toBe(false)
  })

  it('only offers when there is a key, and remembers "Don\'t ask again"', () => {
    expect(store.hasImportableSecrets('SEC_USER_AGENT=Me/1 me@mail.test\nCONN_X_URL=x')).toBe(false)
    expect(store.hasImportableSecrets(`MARKET_API_KEY=${FAKE_MARKET_KEY}`)).toBe(true)
    const { s } = make()
    expect(s.importDeclined()).toBe(false)
    s.declineImport()
    expect(s.importDeclined()).toBe(true)
  })
})

describe('settings IPC', () => {
  const settingsUrl = 'file:///Applications/Spreads.app/Contents/Resources/app/electron/settings/settings.html'
  const frame = (url = settingsUrl) => ({ url })
  const eventFrom = (id: number, url = settingsUrl, main = true) => {
    const mainFrame = frame(url)
    return { sender: { id, mainFrame }, senderFrame: main ? mainFrame : frame(url) }
  }

  function setup(request?: (port: number, method: string, path: string, body?: unknown) => Promise<{ status: number; json: unknown }>) {
    const { s } = make()
    const restartServer = vi.fn(async () => ({ lan: false }))
    const secrets: string[] = []
    const handlers = settingsWindow.createSettingsHandlers({
      store: () => s,
      server: () => ({ port: 1, secrets: () => secrets, credentialSource: (name: string) => (name === 'ANTHROPIC_API_KEY' && s.status().secrets.aiKey ? 'settings' : null) }),
      restartServer,
      target: () => ({ settingsId: 7, settingsUrl }),
      request: (request ?? (async () => ({ status: 200, json: { configured: false } }))) as never,
    })
    return { s, handlers, restartServer, secrets }
  }

  it('core.isSettingsSender: only the Settings window, its top frame, the settings page', () => {
    const expected = { settingsId: 7, settingsUrl }
    expect(core.isSettingsSender({ senderId: 7, isMainFrame: true, url: settingsUrl }, expected)).toBe(true)
    expect(core.isSettingsSender({ senderId: 3, isMainFrame: true, url: settingsUrl }, expected)).toBe(false)
    expect(core.isSettingsSender({ senderId: 7, isMainFrame: false, url: settingsUrl }, expected)).toBe(false)
    expect(core.isSettingsSender({ senderId: 7, isMainFrame: true, url: 'http://127.0.0.1:5555/' }, expected)).toBe(false)
    expect(core.isSettingsSender({ senderId: 7, isMainFrame: true, url: 'file:///tmp/evil.html' }, expected)).toBe(false)
    expect(core.isSettingsSender({ senderId: 7, isMainFrame: true, url: settingsUrl }, { settingsId: null, settingsUrl })).toBe(false)
  })

  it('refuses other webContents, frames and pages, and reads nothing for them', async () => {
    const { s, handlers, restartServer } = setup()
    s.set('aiKey', FAKE_KEY)
    const status = vi.spyOn(s, 'status')
    for (const event of [eventFrom(3), eventFrom(7, settingsUrl, false), eventFrom(7, 'http://127.0.0.1:5555/'), {}]) {
      expect(await handlers['settings:get'](event)).toEqual({ ok: false, message: 'Not allowed.' })
      expect(await handlers['settings:set'](event, { field: 'aiKey', value: 'another-fake-key-123' })).toMatchObject({ ok: false })
      expect(await handlers['settings:clear'](event, { field: 'aiKey' })).toMatchObject({ ok: false })
      expect(await handlers['settings:test'](event, { field: 'ai' })).toMatchObject({ ok: false })
      expect(await handlers['settings:make-default'](event)).toMatchObject({ ok: false })
    }
    expect(status).not.toHaveBeenCalled()
    expect(restartServer).not.toHaveBeenCalled()
    expect(s.serverEnv().env.ANTHROPIC_API_KEY).toBe(FAKE_KEY)
  })

  it('get() never returns a secret value; set restarts the server, the relay does not', async () => {
    const { handlers, restartServer } = setup()
    const ok = eventFrom(7)
    const saved = await handlers['settings:set'](ok, { field: 'aiKey', value: FAKE_KEY })
    expect(saved).toMatchObject({ ok: true, state: { secrets: { aiKey: true }, ai: { source: 'settings' } } })
    expect(restartServer).toHaveBeenCalledTimes(1)
    const got = await handlers['settings:get'](ok)
    expect(JSON.stringify(got)).not.toContain(FAKE_KEY)
    expect(JSON.stringify(saved)).not.toContain(FAKE_KEY)
    await handlers['settings:set'](ok, { field: 'relayUrl', value: 'wss://relay.example.org' })
    expect(restartServer).toHaveBeenCalledTimes(1)
    await handlers['settings:clear'](ok, { field: 'aiKey' })
    expect(restartServer).toHaveBeenCalledTimes(2)
  })

  it('reports a refused value without saving or restarting', async () => {
    const { handlers, restartServer } = setup()
    expect(await handlers['settings:set'](eventFrom(7), { field: 'secUserAgent', value: 'A/1 a@example.com' })).toMatchObject({ ok: false, message: expect.stringMatching(/example address/) })
    expect(await handlers['settings:set'](eventFrom(7), { field: 'nope', value: 1 })).toMatchObject({ ok: false })
    expect(await handlers['settings:set'](eventFrom(7), 'junk')).toMatchObject({ ok: false })
    expect(restartServer).not.toHaveBeenCalled()
  })

  it('Test calls only the status endpoints and scrubs secrets from what it shows', async () => {
    const calls: string[] = []
    const { handlers, secrets } = setup(async (_port, method, path) => {
      calls.push(`${method} ${path}`)
      if (path === '/api/ai/status') return { status: 200, json: { configured: true, fake: false } }
      return { status: 401, json: { ok: false, error: { code: 'auth', message: `Rejected key ${FAKE_MARKET_KEY} (sk-ant-api03-abcdefghijkl)` } } }
    })
    secrets.push(FAKE_MARKET_KEY)
    expect(await handlers['settings:test'](eventFrom(7), { field: 'ai' })).toMatchObject({ ok: true, message: expect.stringMatching(/^OK/) })
    const market = await handlers['settings:test'](eventFrom(7), { field: 'market' })
    expect(market.ok).toBe(false)
    expect(market.message).not.toContain(FAKE_MARKET_KEY)
    expect(market.message).not.toContain('sk-ant-api03')
    expect(calls).toEqual(['GET /api/ai/status', 'POST /api/market/test'])
    expect(await handlers['settings:test'](eventFrom(7), { field: 'messages' })).toMatchObject({ ok: false })
  })

  it('names an `ant auth login` sign-in from the server status alone', async () => {
    const { handlers } = setup(async () => ({ status: 200, json: { configured: true } }))
    expect(await handlers['settings:get'](eventFrom(7))).toMatchObject({ ai: { source: 'sign-in' } })
  })
})

/** Runs a preload with a stand-in `electron` and records what it exposes and which channels it uses. */
function runPreload(file: string) {
  const exposed: Record<string, unknown> = {}
  const channels = new Set<string>()
  const record = (channel: string) => {
    channels.add(channel)
    return Promise.resolve(null)
  }
  const ipcRenderer = { invoke: record, send: record, on: record, removeListener: () => undefined }
  const electron = { contextBridge: { exposeInMainWorld: (name: string, api: unknown) => { exposed[name] = api } }, ipcRenderer }
  new Function('require', readFileSync(file, 'utf8'))((name: string) => {
    if (name !== 'electron') throw new Error(`preload requires ${name}`)
    return electron
  })
  // Call every function (with harmless arguments) to see every channel it can reach.
  const visit = (value: unknown) => {
    if (typeof value === 'function') {
      try {
        const out = value(() => undefined, {})
        if (out && typeof (out as Promise<unknown>).catch === 'function') (out as Promise<unknown>).catch(() => undefined)
      } catch {
        // fine
      }
    } else if (value && typeof value === 'object') for (const inner of Object.values(value)) visit(inner)
  }
  visit(exposed)
  const keys = (value: unknown, prefix = ''): string[] => (value && typeof value === 'object' ? Object.entries(value).flatMap(([k, v]) => [`${prefix}${k}`, ...keys(v, `${prefix}${k}.`)]) : [])
  return { exposed, channels: [...channels], keys: keys(exposed) }
}

describe('what each preload can reach', () => {
  it('the workbook page has no settings or secret channels', () => {
    const { exposed, channels, keys } = runPreload(join(__dirname, '../../electron/preload.cjs'))
    expect(Object.keys(exposed)).toEqual(['desktop'])
    expect(channels.length).toBeGreaterThan(10)
    // The welcome sheet's "Set up AI & market data" only opens the Settings window: no payload, no reply.
    expect(channels.filter((c) => /setting|secret|keychain|safe-?storage|credential|key/i.test(c))).toEqual(['welcome:open-settings'])
    expect(keys.filter((k) => /setting|secret|keychain|credential|apikey/i.test(k))).toEqual(['desktop.welcome.openSettings'])
    expect(channels).toContain('server:restarted')
  })

  it('the Settings window has exactly get/set/clear/test/makeDefault, on settings:* channels', () => {
    const { exposed, channels } = runPreload(join(__dirname, '../../electron/settings/preload.cjs'))
    expect(Object.keys(exposed)).toEqual(['spreadsSettings'])
    expect(Object.keys(exposed.spreadsSettings as object).sort()).toEqual(['clear', 'get', 'makeDefault', 'set', 'test'])
    expect(channels.sort()).toEqual(['settings:clear', 'settings:get', 'settings:make-default', 'settings:set', 'settings:test'])
    expect(Object.keys(settingsWindow.createSettingsHandlers({ store: () => make().s, server: () => null, restartServer: async () => ({ lan: false }), target: () => ({ settingsId: null, settingsUrl: '' }) })).sort()).toEqual(channels)
  })

  it('the settings page has its own strict CSP and loads nothing remote', () => {
    const html = readFileSync(join(__dirname, '../../electron/settings/settings.html'), 'utf8')
    const csp = /Content-Security-Policy" content="([^"]+)"/.exec(html)![1]
    expect(csp).toMatch(/^default-src 'none'; script-src 'self';/)
    expect(csp).not.toMatch(/unsafe|https?:|\*/)
    expect(html).not.toMatch(/<script>|\son[a-z]+=|style="/)
    expect(html).not.toMatch(/(src|href)="(https?:)?\/\//)
  })
})

describe('logs and diagnostics are scrubbed', () => {
  it('known secrets are cut from server output and main-process errors', () => {
    const env = { ANTHROPIC_API_KEY: FAKE_KEY, MARKET_API_KEY: FAKE_MARKET_KEY, SEC_USER_AGENT: 'Me/1 me@mail.test', CONN_SALES_TOKEN: 'conn-token-not-real', PATH: '/bin' }
    const secrets = core.secretValuesOf(env)
    expect(secrets.sort()).toEqual([FAKE_KEY, FAKE_MARKET_KEY, 'conn-token-not-real'].sort())
    const line = `GET https://x.test/?apikey=${encodeURIComponent(FAKE_MARKET_KEY)} key=${FAKE_KEY} sk-ant-api03-zzzzzzzzzzzz`
    const out = core.scrubSecretValues(line, secrets)
    expect(out).not.toContain(FAKE_KEY)
    expect(out).not.toContain(FAKE_MARKET_KEY)
    expect(out).not.toContain('sk-ant-api03')
    const entry = core.mainErrorEntry(new Error(`provider said ${FAKE_KEY}`), 'uncaughtException', '/Users/alice', secrets)
    expect(JSON.stringify(entry)).not.toContain(FAKE_KEY)
  })

  it('the page’s diagnostics scrub removes key-shaped text', () => {
    const text = scrub(`failed with sk-ant-api03-abcdefgh12345678 and ANTHROPIC_API_KEY=${FAKE_KEY} and token ${'a1'.repeat(20)}`)
    expect(text).not.toContain('sk-ant-api03')
    expect(text).not.toContain(FAKE_KEY)
    expect(text).not.toContain('a1'.repeat(20))
  })
})

describe('the Settings window size', () => {
  it('fits the whole page when the screen allows, never below 400 px or past the screen', async () => {
    const { fittedHeight } = await import('../../electron/settings-window.cjs')
    expect(fittedHeight(1180, 1440)).toBe(1182) // everything visible on a tall screen
    expect(fittedHeight(1180, 900)).toBe(900 - 28 - 40) // capped to the work area
    expect(fittedHeight(120, 900)).toBe(400)
  })
})
