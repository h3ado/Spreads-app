/**
 * Settings › API keys in the browser version: keys are typed once, write-only, and sent to the
 * app's own server (`POST /api/settings/keys`, loopback only, page token added by the wrapped
 * `fetch` in src/app/page-token.ts), which saves them in `.env.local` on this computer
 * (server/settings-keys.mjs). The server answers with status only, never a value.
 *
 * A key lives in this component's state from typing until Save, then the field is cleared. It is
 * never put in localStorage, a URL, a log or any other request.
 *
 * When the server will not take keys from the page (LAN mode, a relay share, another device, an
 * older server), the reason is shown with the `.env.local` steps instead.
 */
import { type FormEvent, type ReactNode, useCallback, useEffect, useId, useState } from 'react'

type Source = 'file' | 'dotenv' | 'env' | null
interface FieldStatus { set: boolean; source: Source; value?: string }
export interface KeyStatus {
  writable: boolean
  reason?: string
  providers: string[]
  anthropicKey: FieldStatus
  marketProvider: FieldStatus
  marketKey: FieldStatus
  secUserAgent: FieldStatus
}
type KeyField = 'anthropicKey' | 'marketProvider' | 'marketKey' | 'secUserAgent'
type Note = { kind: 'ok' | 'error'; text: string } | null

const KEYS_URL = '/api/settings/keys'

const PROVIDER_NAMES: Record<string, string> = {
  none: 'None',
  fmp: 'Financial Modeling Prep',
  alphavantage: 'Alpha Vantage',
  polygon: 'Polygon.io',
  fake: 'Fake (development)',
}

function readStatus(value: unknown): KeyStatus | null {
  const v = value as Partial<KeyStatus> | null
  if (!v || typeof v !== 'object' || typeof v.writable !== 'boolean' || !v.anthropicKey || !v.marketKey || !v.marketProvider || !v.secUserAgent) return null
  return { ...v, providers: Array.isArray(v.providers) ? v.providers.filter((p): p is string => typeof p === 'string') : [] } as KeyStatus
}

async function errorText(response: Response, fallback: string): Promise<string> {
  const body = await response.json().catch(() => null) as { error?: unknown } | null
  return typeof body?.error === 'string' ? body.error.slice(0, 300) : fallback
}

/** "Set (from .env.local)" and friends. */
function describe(status: FieldStatus): string {
  if (!status.set) return 'Not set'
  if (status.source === 'env') return 'Set in your environment (can\u2019t change here)'
  if (status.source === 'dotenv') return 'Set in .env (can\u2019t change here)'
  return 'Set (from .env.local)'
}

const locked = (status: FieldStatus) => status.source === 'env' || status.source === 'dotenv'

export function EnvSteps({ reason }: { reason?: string }) {
  return (
    <div className="cz-keys" data-testid="api-keys-env-steps">
      {reason && <p className="cz-keys__text cz-keys__reason" role="note">{reason}</p>}
      <p className="cz-keys__text">The browser version reads keys from the app&apos;s server, never from this page. Put them in <code>.env.local</code> in the project folder, then restart the server:</p>
      <pre className="cz-keys__env" tabIndex={0} aria-label="Example .env.local">{'ANTHROPIC_API_KEY=your-claude-key\nMARKET_PROVIDER=fmp\nMARKET_API_KEY=your-market-data-key\nSEC_USER_AGENT=Spreads/1.0 you@example.com'}</pre>
      <p className="cz-keys__text">For Claude, <code>ant auth login</code> in a terminal also works.</p>
    </div>
  )
}

function Group({ title, status, children, note }: { title: string; status: string; children: ReactNode; note: Note }) {
  const id = useId()
  return (
    <fieldset className="cz-key" aria-labelledby={`${id}-t`}>
      <div className="cz-key__head">
        <span id={`${id}-t`} className="cz-key__title">{title}</span>
        <span className="cz-key__status" data-testid={`api-key-status-${title.toLowerCase().replace(/\s+/g, '-')}`}>{status}</span>
      </div>
      {children}
      <p className={`cz-key__note${note?.kind === 'error' ? ' cz-key__note--error' : ''}`} role={note?.kind === 'error' ? 'alert' : 'status'} aria-live="polite">{note?.text ?? ''}</p>
    </fieldset>
  )
}

export default function ApiKeysForm() {
  const [status, setStatus] = useState<KeyStatus | null>(null)
  const [failure, setFailure] = useState<string | null>(null)
  const [busy, setBusy] = useState(false)
  const [claudeKey, setClaudeKey] = useState('')
  const [marketKey, setMarketKey] = useState('')
  const [provider, setProvider] = useState('')
  const [agent, setAgent] = useState('')
  const [notes, setNotes] = useState<Record<'claude' | 'market' | 'sec', Note>>({ claude: null, market: null, sec: null })
  const ids = useId()
  const note = (which: 'claude' | 'market' | 'sec', value: Note) => setNotes((all) => ({ ...all, [which]: value }))

  const load = useCallback(async () => {
    try {
      const response = await fetch(KEYS_URL, { credentials: 'same-origin', cache: 'no-store' })
      const parsed = response.ok ? readStatus(await response.json().catch(() => null)) : null
      if (parsed) {
        setStatus(parsed)
        setFailure(null)
      } else setFailure(response.ok ? 'The app\u2019s server did not answer as expected.' : await errorText(response, `The app\u2019s server refused (${response.status}).`))
    } catch {
      setFailure('Could not reach the app\u2019s server.')
    }
  }, [])

  useEffect(() => {
    void load()
  }, [load])

  // The provider select follows the saved value until the user picks another.
  useEffect(() => {
    if (status) setProvider((now) => now || status.marketProvider.value || 'none')
  }, [status])

  /** Sends changes; returns whether they were saved. Never puts a value in a message. */
  const save = async (which: 'claude' | 'market' | 'sec', changes: Partial<Record<KeyField, string | null>>, done: string): Promise<boolean> => {
    setBusy(true)
    note(which, null)
    try {
      const response = await fetch(KEYS_URL, {
        method: 'POST',
        credentials: 'same-origin',
        cache: 'no-store',
        headers: { 'content-type': 'application/json' },
        body: JSON.stringify(changes),
      })
      if (!response.ok) {
        const body = await response.json().catch(() => null) as { error?: unknown; status?: unknown } | null
        const refused = readStatus(body?.status)
        if (refused) setStatus(refused)
        note(which, { kind: 'error', text: typeof body?.error === 'string' ? body.error.slice(0, 300) : `Not saved (${response.status}).` })
        return false
      }
      const next = readStatus(await response.json().catch(() => null))
      if (next) setStatus(next)
      note(which, { kind: 'ok', text: done })
      return true
    } catch {
      note(which, { kind: 'error', text: 'Could not reach the app\u2019s server; nothing was saved.' })
      return false
    } finally {
      setBusy(false)
    }
  }

  const test = async (which: 'claude' | 'market' | 'sec') => {
    note(which, { kind: 'ok', text: 'Testing\u2026' })
    try {
      if (which === 'claude') {
        const response = await fetch('/api/ai/status', { credentials: 'same-origin', cache: 'no-store' })
        const body = await response.json().catch(() => null) as { configured?: boolean; fake?: boolean } | null
        if (!response.ok || !body) return note(which, { kind: 'error', text: await errorText(response, `The test failed (${response.status}).`) })
        return note(which, body.configured
          ? { kind: 'ok', text: body.fake ? 'Ready (the server uses a test stand-in for Claude).' : 'Ready: the server has Claude credentials.' }
          : { kind: 'error', text: 'The server has no Claude credentials.' })
      }
      if (which === 'market') {
        const response = await fetch('/api/market/test', { method: 'POST', credentials: 'same-origin', cache: 'no-store', headers: { 'content-type': 'application/json' }, body: '{}' })
        const body = await response.json().catch(() => null) as { ok?: boolean; data?: { provider?: string; ms?: number }; error?: { message?: string } } | null
        if (response.ok && body?.ok) return note(which, { kind: 'ok', text: `Connected to ${PROVIDER_NAMES[body.data?.provider ?? ''] ?? body.data?.provider ?? 'the provider'}${typeof body.data?.ms === 'number' ? ` in ${Math.round(body.data.ms)} ms` : ''}.` })
        return note(which, { kind: 'error', text: (typeof body?.error?.message === 'string' ? body.error.message : `The test failed (${response.status}).`).slice(0, 300) })
      }
      const response = await fetch('/api/edgar/status', { credentials: 'same-origin', cache: 'no-store' })
      const body = await response.json().catch(() => null) as { configured?: boolean; fake?: boolean; message?: string } | null
      if (!response.ok || !body) return note(which, { kind: 'error', text: `The test failed (${response.status}).` })
      return note(which, body.configured
        ? { kind: 'ok', text: body.fake ? 'Ready (the server uses a made-up company for tests).' : 'Ready: SEC EDGAR requests will carry your name and e-mail.' }
        : { kind: 'error', text: (body.message ?? 'Not set up.').slice(0, 300) })
    } catch {
      note(which, { kind: 'error', text: 'Could not reach the app\u2019s server.' })
    }
  }

  if (failure) return <EnvSteps reason={failure} />
  if (!status) return <p className="cz-keys__text" role="status">Checking the app&apos;s server…</p>
  if (!status.writable) return <EnvSteps reason={status.reason} />

  const submit = (handler: () => Promise<void>) => (event: FormEvent) => {
    event.preventDefault()
    void handler()
  }

  const marketChanges = (): Partial<Record<KeyField, string | null>> => {
    const changes: Partial<Record<KeyField, string | null>> = {}
    if (!locked(status.marketProvider) && provider !== (status.marketProvider.value ?? 'none')) changes.marketProvider = provider
    if (marketKey) changes.marketKey = marketKey
    return changes
  }

  return (
    <div className="cz-keys cz-keys--form">
      <p className="cz-keys__text">Keys are saved to <code>.env.local</code> on this computer and never shown again.</p>

      <Group title="Claude" status={describe(status.anthropicKey)} note={notes.claude}>
        <form
          className="cz-key__form"
          onSubmit={submit(async () => {
            if (await save('claude', { anthropicKey: claudeKey }, 'Saved. Claude uses the new key from now on.')) setClaudeKey('')
          })}
        >
          <label className="cz-key__label" htmlFor={`${ids}-claude`}>Claude API key</label>
          <input
            id={`${ids}-claude`}
            className="cz-key__input"
            type="password"
            autoComplete="off"
            spellCheck={false}
            placeholder={status.anthropicKey.set ? 'Enter a new key to replace it' : 'Paste your Claude API key'}
            value={claudeKey}
            disabled={locked(status.anthropicKey)}
            onChange={(event) => setClaudeKey(event.target.value)}
          />
          <div className="cz-key__actions">
            <button type="submit" className="cz-button cz-button--primary" disabled={busy || !claudeKey.trim() || locked(status.anthropicKey)}>Save</button>
            {status.anthropicKey.source === 'file' && <button type="button" className="cz-button" disabled={busy} onClick={() => void save('claude', { anthropicKey: null }, 'Removed from .env.local.')}>Remove</button>}
            <button type="button" className="cz-button" onClick={() => void test('claude')}>Test</button>
          </div>
        </form>
      </Group>

      <Group
        title="Market data"
        status={`${describe(status.marketKey)}${status.marketProvider.value ? ` \u00b7 ${PROVIDER_NAMES[status.marketProvider.value] ?? status.marketProvider.value}` : ''}`}
        note={notes.market}
      >
        <form
          className="cz-key__form"
          onSubmit={submit(async () => {
            if (await save('market', marketChanges(), 'Saved. Market data uses it from now on.')) setMarketKey('')
          })}
        >
          <label className="cz-key__label" htmlFor={`${ids}-provider`}>Provider</label>
          <select id={`${ids}-provider`} className="cz-key__input" value={provider} disabled={locked(status.marketProvider)} onChange={(event) => setProvider(event.target.value)}>
            {status.providers.map((name) => <option key={name} value={name}>{PROVIDER_NAMES[name] ?? name}</option>)}
          </select>
          <label className="cz-key__label" htmlFor={`${ids}-market`}>Market data key</label>
          <input
            id={`${ids}-market`}
            className="cz-key__input"
            type="password"
            autoComplete="off"
            spellCheck={false}
            placeholder={status.marketKey.set ? 'Enter a new key to replace it' : 'Your provider\u2019s API key'}
            value={marketKey}
            disabled={locked(status.marketKey)}
            onChange={(event) => setMarketKey(event.target.value)}
          />
          <div className="cz-key__actions">
            <button type="submit" className="cz-button cz-button--primary" disabled={busy || Object.keys(marketChanges()).length === 0}>Save</button>
            {(status.marketKey.source === 'file' || status.marketProvider.source === 'file') && (
              <button
                type="button"
                className="cz-button"
                disabled={busy}
                onClick={() => {
                  const changes: Partial<Record<KeyField, null>> = {}
                  if (status.marketKey.source === 'file') changes.marketKey = null
                  if (status.marketProvider.source === 'file') changes.marketProvider = null
                  void save('market', changes, 'Removed from .env.local.').then((ok) => ok && setProvider('none'))
                }}
              >Remove</button>
            )}
            <button type="button" className="cz-button" onClick={() => void test('market')}>Test</button>
          </div>
        </form>
      </Group>

      <Group title="SEC EDGAR" status={status.secUserAgent.set ? `${describe(status.secUserAgent)}${status.secUserAgent.value ? `: ${status.secUserAgent.value}` : ''}` : 'Not set'} note={notes.sec}>
        <form
          className="cz-key__form"
          onSubmit={submit(async () => {
            if (await save('sec', { secUserAgent: agent }, 'Saved. SEC EDGAR requests carry it from now on.')) setAgent('')
          })}
        >
          <label className="cz-key__label" htmlFor={`${ids}-sec`}>Name and e-mail</label>
          <input
            id={`${ids}-sec`}
            className="cz-key__input"
            type="text"
            autoComplete="off"
            spellCheck={false}
            placeholder="Spreads/1.0 you@example.com"
            aria-describedby={`${ids}-sec-hint`}
            value={agent}
            disabled={locked(status.secUserAgent)}
            onChange={(event) => setAgent(event.target.value)}
          />
          <span id={`${ids}-sec-hint`} className="cz-key__hint">The SEC asks every program to name itself and give a contact address.</span>
          <div className="cz-key__actions">
            <button type="submit" className="cz-button cz-button--primary" disabled={busy || !agent.trim() || locked(status.secUserAgent)}>Save</button>
            {status.secUserAgent.source === 'file' && <button type="button" className="cz-button" disabled={busy} onClick={() => void save('sec', { secUserAgent: null }, 'Removed from .env.local.')}>Remove</button>}
            <button type="button" className="cz-button" onClick={() => void test('sec')}>Test</button>
          </div>
        </form>
      </Group>
    </div>
  )
}
