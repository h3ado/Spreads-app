/**
 * Finance › Market Data… (lazy chunk): which market-data providers the app's server uses, how it
 * is doing (`GET /api/market/status`: configured or not, calls today, cache hits, the class of the
 * last error), a Test connection button (`POST /api/market/test`, one cheap call) and how to add
 * a key.
 *
 * There is deliberately no field for a key, here or anywhere in the page: keys live only in
 * `.env.local`, read by the server (docs/market-data.md). Nothing the server sends is trusted as
 * markup; it is all rendered as text.
 */
import { serverErrorMessage } from '../../../app/offline'
import { DESKTOP_SETTINGS, isDesktop } from '../../../app/files'
import { SettingsButton } from '../../../app/SettingsButton'
import { useCallback, useEffect, useRef, useState, useSyncExternalStore } from 'react'
import { createRoot, type Root } from 'react-dom/client'
import { useEscapeToClose } from '../../../app/use-escape'
import './market-dialog.css'

export type Fetcher = (url: string, init: RequestInit) => Promise<Response>

export interface MarketStatus {
  provider: string
  configured: boolean
  fxProvider: string | null
  fxConfigured: boolean
  fundamentals: boolean
  callsToday: number
  cacheHits: number
  lastError: { code: string; at: string } | null
  ratePerMinute: number | null
}

type TestResult = { ok: true; checked: string[]; ms: number } | { ok: false; code: string; message: string }

const PROVIDER_NAMES: Record<string, string> = {
  none: 'None',
  fake: 'Fake (generated data, development only)',
  fmp: 'Financial Modeling Prep',
  alphavantage: 'Alpha Vantage',
  polygon: 'Polygon',
  frankfurter: 'Frankfurter (ECB reference rates)',
}

const ERROR_NAMES: Record<string, string> = {
  'not-configured': 'Not configured or key refused',
  'rate-limited': 'Rate limited',
  'not-found': 'Not found',
  'no-data': 'No data',
  'invalid-request': 'Invalid request',
  upstream: 'Provider error',
  unavailable: 'Server unreachable',
}

const NAME = /^[a-z][a-z0-9-]{0,40}$/
const providerName = (name: string | null) => (name === null ? 'None' : PROVIDER_NAMES[name] ?? (NAME.test(name) ? name : 'Unknown'))
const count = (value: unknown) => (typeof value === 'number' && Number.isFinite(value) && value >= 0 ? Math.floor(value) : 0)

/** The status answer, read strictly (anything unexpected becomes a safe default). */
export function readStatus(raw: unknown): MarketStatus | null {
  if (!raw || typeof raw !== 'object') return null
  const r = raw as Record<string, unknown>
  if (typeof r.provider !== 'string') return null
  const lastError = r.lastError && typeof r.lastError === 'object' ? r.lastError as Record<string, unknown> : null
  return {
    provider: r.provider,
    configured: r.configured === true,
    fxProvider: typeof r.fxProvider === 'string' ? r.fxProvider : null,
    fxConfigured: r.fxConfigured === true,
    fundamentals: r.fundamentals === true,
    callsToday: count(r.callsToday),
    cacheHits: count(r.cacheHits),
    lastError: lastError && typeof lastError.code === 'string' && typeof lastError.at === 'string' ? { code: lastError.code, at: lastError.at } : null,
    ratePerMinute: typeof r.ratePerMinute === 'number' && Number.isFinite(r.ratePerMinute) ? r.ratePerMinute : null,
  }
}

export async function loadStatus(fetcher: Fetcher = fetch): Promise<MarketStatus | { error: string }> {
  try {
    const response = await fetcher('/api/market/status', { method: 'GET', credentials: 'same-origin', cache: 'no-store' })
    const status = readStatus(await response.json().catch(() => null))
    return status ?? { error: `The app's server did not report a market-data status (${response.status}).` }
  } catch (error) {
    return { error: serverErrorMessage(error, 'Could not reach the app\'s server.') }
  }
}

export async function testConnection(fetcher: Fetcher = fetch): Promise<TestResult> {
  try {
    const response = await fetcher('/api/market/test', {
      method: 'POST', credentials: 'same-origin', cache: 'no-store', headers: { 'content-type': 'application/json' }, body: '{}',
    })
    const parsed = await response.json().catch(() => null) as { ok?: boolean; data?: { checked?: unknown; ms?: unknown }; error?: { code?: unknown; message?: unknown } } | null
    if (response.ok && parsed?.ok) {
      const checked = Array.isArray(parsed.data?.checked) ? parsed.data.checked.filter((c): c is string => typeof c === 'string') : []
      return { ok: true, checked, ms: count(parsed.data?.ms) }
    }
    return {
      ok: false,
      code: typeof parsed?.error?.code === 'string' ? parsed.error.code : 'upstream',
      message: typeof parsed?.error?.message === 'string' ? parsed.error.message.slice(0, 300) : `The test failed (${response.status}).`,
    }
  } catch (error) {
    return { ok: false, code: 'unavailable', message: serverErrorMessage(error, 'Could not reach the app\'s server.') }
  }
}

function when(iso: string): string {
  const time = Date.parse(iso)
  if (!Number.isFinite(time)) return ''
  const seconds = Math.round((Date.now() - time) / 1000)
  if (seconds < 60) return 'just now'
  if (seconds < 3600) return `${Math.round(seconds / 60)} min ago`
  if (seconds < 86_400) return `${Math.round(seconds / 3600)} h ago`
  return new Date(time).toLocaleString()
}

const ENV_EXAMPLE = `# .env.local — read by the app's server only, never sent to the page
MARKET_PROVIDER=fmp            # or alphavantage, polygon
MARKET_API_KEY=<your key>
FX_PROVIDER=frankfurter        # optional: free ECB exchange rates, no key
MARKET_RATE_LIMIT=60           # optional: calls per minute`

export function MarketDataDialog({ onClose, fetcher = fetch }: { onClose: () => void; fetcher?: Fetcher }) {
  const [status, setStatus] = useState<MarketStatus | null>(null)
  const [problem, setProblem] = useState<string | null>(null)
  const [testing, setTesting] = useState(false)
  const [result, setResult] = useState<TestResult | null>(null)
  const first = useRef<HTMLButtonElement>(null)
  useEscapeToClose(onClose)

  const refresh = useCallback(async () => {
    const next = await loadStatus(fetcher)
    if ('error' in next) {
      setProblem(next.error)
      setStatus(null)
    } else {
      setProblem(null)
      setStatus(next)
    }
  }, [fetcher])

  useEffect(() => {
    first.current?.focus()
    void refresh()
  }, [refresh])

  const test = async () => {
    setTesting(true)
    setResult(null)
    const outcome = await testConnection(fetcher)
    setResult(outcome)
    setTesting(false)
    void refresh()
  }

  const anyConfigured = !!status && (status.configured || status.fxConfigured)
  return (
    <div className="mkt-overlay" role="presentation" onMouseDown={(event) => { if (event.target === event.currentTarget) onClose() }}>
      <div className="mkt-dialog" role="dialog" aria-modal="true" aria-labelledby="mkt-title" aria-describedby="mkt-intro">
        <div className="mkt-head">
          <h2 id="mkt-title">Market Data</h2>
          <button type="button" className="mkt-close" aria-label="Close" onClick={onClose}>×</button>
        </div>
        <div className="mkt-body">
          <p id="mkt-intro" className="mkt-muted">
            STOCKHISTORY, STOCKQUOTE, FXRATE, FXCONVERT, FUNDAMENTAL and the Stocks data type get their data through this app&apos;s own server, from the providers below. The browser never talks to a provider and never sees a key.
          </p>
          {problem && <p className="mkt-error" role="alert">{problem}</p>}
          {!status && !problem && <p className="mkt-muted" role="status">Loading status…</p>}
          {status && (
            <table className="mkt-table">
              <caption className="mkt-caption">Providers and status</caption>
              <tbody>
                <tr>
                  <th scope="row">Stocks and fundamentals</th>
                  <td>
                    {providerName(status.provider)}{' '}
                    <span className={status.configured ? 'mkt-ok' : 'mkt-off'}>{status.configured ? '· Configured' : '· Not configured'}</span>
                  </td>
                </tr>
                <tr>
                  <th scope="row">Exchange rates</th>
                  <td>
                    {providerName(status.fxProvider)}{' '}
                    <span className={status.fxConfigured ? 'mkt-ok' : 'mkt-off'}>{status.fxConfigured ? '· Configured' : '· Not configured'}</span>
                  </td>
                </tr>
                <tr>
                  <th scope="row">Fundamentals (FUNDAMENTAL)</th>
                  <td>{status.fundamentals ? 'Available' : 'Not available'}</td>
                </tr>
                <tr>
                  <th scope="row">Calls today</th>
                  <td>{status.callsToday.toLocaleString()}{status.ratePerMinute ? ` (limit ${status.ratePerMinute} a minute)` : ''}</td>
                </tr>
                <tr>
                  <th scope="row">Cache hits today</th>
                  <td>{status.cacheHits.toLocaleString()}</td>
                </tr>
                <tr>
                  <th scope="row">Last error</th>
                  <td>{status.lastError ? `${ERROR_NAMES[status.lastError.code] ?? 'Provider error'} (${when(status.lastError.at)})` : 'None'}</td>
                </tr>
              </tbody>
            </table>
          )}
          <div className="mkt-actions">
            <button ref={first} type="button" className="mkt-primary" onClick={() => void test()} disabled={testing || !status} aria-describedby="mkt-test-note">
              {testing ? 'Testing…' : 'Test connection'}
            </button>
            <button type="button" onClick={() => void refresh()}>Refresh status</button>
            <span id="mkt-test-note" className="mkt-muted">One small request to each configured provider (counts toward your plan&apos;s limits).</span>
          </div>
          <div role="status" aria-live="polite" className="mkt-result">
            {result?.ok && <span className="mkt-ok">Connection works{result.checked.length ? ` (${result.checked.join(' and ')})` : ''} · {result.ms} ms</span>}
            {result && !result.ok && <span className="mkt-error">Test failed: {result.message}</span>}
          </div>
          <h3 className="mkt-subhead">{anyConfigured ? 'Changing provider or key' : 'Turning on market data'}</h3>
          {isDesktop ? (
            <>
            <ol className="mkt-steps" data-testid="mkt-desktop-steps">
              <li>Pick a provider and create an account with it (choosing one is a decision about licensing and cost; the app never picks one for you).</li>
              <li>Open <strong>{DESKTOP_SETTINGS}</strong> (⌘,), choose the provider and save your key there. It is kept in your Mac&apos;s Keychain.</li>
              <li>Come back to this dialog and use Test connection.</li>
            </ol>
            <SettingsButton label="Open Settings to add a market data key…" />
            </>
          ) : (
            <>
              <ol className="mkt-steps">
                <li>Pick a provider and create an account with it (choosing one is a decision about licensing and cost; the app never picks one for you).</li>
                <li>Put its name and your key in <code>.env.local</code> in the project&apos;s root folder.</li>
                <li>Restart <code>npm run dev</code> / <code>npm run serve</code>, then open this dialog and use Test connection.</li>
              </ol>
              <pre className="mkt-env" role="region" aria-label="Example .env.local" tabIndex={0}>{ENV_EXAMPLE}</pre>
            </>
          )}
          <p className="mkt-muted">The key is never typed here: this page has no key field on purpose. See docs/market-data.md for each provider&apos;s details.</p>
        </div>
        <div className="mkt-foot">
          <button type="button" onClick={onClose}>Close</button>
        </div>
      </div>
    </div>
  )
}

/** Mounts the dialog on demand (one at a time) and returns focus where it was when it closes. */
export class MarketDataDialogHost {
  private root: Root | null = null
  private element: HTMLElement | null = null
  private open = false
  private session = 0
  private version = 0
  private readonly listeners = new Set<() => void>()
  private returnFocus: HTMLElement | null = null

  readonly subscribe = (listener: () => void) => {
    this.listeners.add(listener)
    return () => this.listeners.delete(listener)
  }

  readonly getVersion = () => this.version

  private changed(): void {
    this.version++
    for (const listener of [...this.listeners]) listener()
  }

  show(): void {
    if (!this.root) {
      this.element = document.createElement('div')
      document.body.appendChild(this.element)
      this.root = createRoot(this.element)
      this.root.render(<Host host={this} />)
    }
    if (!this.open) {
      this.returnFocus = document.activeElement instanceof HTMLElement ? document.activeElement : null
      this.session++
    }
    this.open = true
    this.changed()
  }

  close = (): void => {
    if (!this.open) return
    this.open = false
    this.changed()
    this.returnFocus?.focus?.()
    this.returnFocus = null
  }

  isOpen(): boolean {
    return this.open
  }

  sessionId(): number {
    return this.session
  }

  dispose(): void {
    const root = this.root
    this.root = null
    if (root) queueMicrotask(() => root.unmount())
    this.element?.remove()
  }
}

function Host({ host }: { host: MarketDataDialogHost }) {
  useSyncExternalStore(host.subscribe, host.getVersion)
  if (!host.isOpen()) return null
  return <MarketDataDialog key={host.sessionId()} onClose={host.close} />
}
