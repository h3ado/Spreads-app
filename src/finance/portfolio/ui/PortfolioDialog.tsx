/**
 * Finance › Build Model › Portfolio Tracker… (and Finance › Templates › Portfolio tracker, New from Template): the portfolio
 * tracker's dialog. Lazy chunk of its own (loaded by src/finance/templates/ui/host.tsx), with the
 * builder (../build.ts). The price source defaults to Live when the app's server reports a
 * configured market-data provider (`GET /api/market/status`, as the Market Data dialog reads it),
 * else Manual. Building is ONE undo step ("Insert portfolio <name>"). CSS: the model builders'
 * `msb-` classes (src/finance/templates/ui/model-builder.css).
 */
import type { FUniver } from '@univerjs/presets'
import { useEffect, useMemo, useRef, useState } from 'react'
import { useEscapeToClose } from '../../../app/use-escape'
import { Check, Field } from '../../blocks/ui/form'
import { loadStatus } from '../../market/ui/MarketDataDialog'
import { buildPortfolio } from '../build'
import { defaultPortfolioOptions, LOT_ROWS, MAX_TICKERS, type PortfolioOptions, portfolioOptionsProblem, type PriceSource } from '../plan'

export interface PortfolioDialogHost {
  api: FUniver
  close(): void
}

interface Draft {
  name: string
  currency: string
  benchmark: string
  performance: boolean
  priceSource: PriceSource
  examples: boolean
}

type Provider = { state: 'loading' } | { state: 'known'; configured: boolean; provider: string } | { state: 'unknown'; message: string }

export function PortfolioDialog({ host }: { host: PortfolioDialogHost }) {
  const { api } = host
  useEscapeToClose(() => host.close())
  const unitId = api.getActiveWorkbook()?.getId() ?? ''
  const [draft, setDraft] = useState<Draft>(() => ({ ...defaultPortfolioOptions(true) }))
  const [provider, setProvider] = useState<Provider>({ state: 'loading' })
  const [error, setError] = useState<string | null>(null)
  const [busy, setBusy] = useState(false)
  const touchedSource = useRef(false)
  const first = useRef<HTMLInputElement>(null)
  useEffect(() => first.current?.focus(), [])
  useEffect(() => {
    let live = true
    void loadStatus().then((status) => {
      if (!live) return
      if ('error' in status) {
        setProvider({ state: 'unknown', message: status.error })
        if (!touchedSource.current) setDraft((d) => ({ ...d, priceSource: 'manual' }))
        return
      }
      const configured = status.configured && status.provider !== 'none'
      setProvider({ state: 'known', configured, provider: status.provider })
      if (!touchedSource.current) setDraft((d) => ({ ...d, priceSource: configured ? 'live' : 'manual' }))
    })
    return () => { live = false }
  }, [])
  const set = (patch: Partial<Draft>) => {
    setError(null)
    setDraft((d) => ({ ...d, ...patch }))
  }

  const options = useMemo((): PortfolioOptions => ({
    unitId,
    name: draft.name,
    currency: draft.currency.trim().toUpperCase(),
    benchmark: draft.benchmark.trim(),
    performance: draft.performance && draft.priceSource === 'live',
    priceSource: draft.priceSource,
    examples: draft.examples,
  }), [draft, unitId])
  const problem = unitId ? portfolioOptionsProblem(options) : 'No workbook is open.'
  const preview = problem ? null : [
    `Sheets Holdings (room for ${LOT_ROWS} lots${draft.examples ? ', 6 example lots in 3 tickers' : ', empty'}) and Portfolio (up to ${MAX_TICKERS} tickers, FIFO cost basis, ${draft.priceSource === 'live' ? 'live STOCKQUOTE prices' : 'manual prices'}, weights chart)`,
    options.performance ? `, and Performance (last 12 months against ${options.benchmark ? options.benchmark.toUpperCase() : 'no benchmark'})` : '',
    '. One undo step.',
  ].join('')

  const providerNote = provider.state === 'loading'
    ? 'Checking the market-data provider…'
    : provider.state === 'unknown'
      ? `Could not read the market-data status (${provider.message}): manual prices suggested.`
      : provider.configured
        ? 'A market-data provider is configured: live prices (STOCKQUOTE) suggested.'
        : 'No market-data provider is configured (Finance › Market Data…): manual prices suggested. Live prices would show #N/A.'

  const submit = async () => {
    if (problem) {
      setError(problem)
      return
    }
    setBusy(true)
    try {
      const built = await buildPortfolio(api, options)
      host.close()
      api.showMessage?.({ content: `Inserted the portfolio “${options.name.trim()}” (${built.sheets.portfolio.name}, ${built.sheets.holdings.name}${built.sheets.performance ? `, ${built.sheets.performance.name}` : ''}).`, type: 'success' as never, duration: 5000 })
    } catch (reason) {
      setError(reason instanceof Error ? reason.message : String(reason))
    } finally {
      setBusy(false)
    }
  }

  return (
    <div className="msb-overlay" role="presentation" onMouseDown={(event) => event.target === event.currentTarget && host.close()}>
      <div className="msb-dialog" role="dialog" aria-modal="true" aria-labelledby="pf-title" data-testid="portfolio-dialog">
        <div className="msb-head">
          <h2 id="pf-title">Portfolio Tracker</h2>
          <button type="button" className="msb-close" aria-label="Close" onClick={() => host.close()}>×</button>
        </div>
        <form className="msb-body" aria-label="Portfolio Tracker" onSubmit={(event) => { event.preventDefault(); void submit() }}>
          <p className="msb-muted msb-wide">Lots (buys and sells) go on a Holdings table; the Portfolio sheet works out each ticker’s quantity, FIFO cost basis, market value, unrealised and realised P&L and weight, with totals, checks and a weights chart. Everything is ordinary formulas you can edit.</p>
          <fieldset className="msb-group">
            <legend>Portfolio</legend>
            <Field label="Portfolio name">
              <input ref={first} type="text" maxLength={60} value={draft.name} onChange={(event) => set({ name: event.target.value })} />
            </Field>
            <Field label="Base currency" help="A label only: every lot is taken to be in this currency. There is no currency conversion in this version.">
              <input type="text" maxLength={3} value={draft.currency} onChange={(event) => set({ currency: event.target.value })} />
            </Field>
            <Check label="Start with example lots (3 tickers, with sales so realised P&L shows)" checked={draft.examples} onChange={(examples) => set({ examples })} help="Replace them with your own; on by default so the sheets show numbers at once." />
          </fieldset>
          <fieldset className="msb-group">
            <legend>Prices</legend>
            <Field label="Price source" wide help={providerNote}>
              <select value={draft.priceSource} onChange={(event) => { touchedSource.current = true; set({ priceSource: event.target.value as PriceSource }) }}>
                <option value="live">Live (STOCKQUOTE)</option>
                <option value="manual">Manual prices</option>
              </select>
            </Field>
          </fieldset>
          <fieldset className="msb-group">
            <legend>Performance</legend>
            <Check
              label="Add the performance block (current holdings, last 12 months)"
              checked={draft.performance && draft.priceSource === 'live'}
              disabled={draft.priceSource !== 'live'}
              onChange={(performance) => set({ performance })}
              help={draft.priceSource === 'live'
                ? 'Daily closes from STOCKHISTORY; returns, volatility, Sharpe, maximum drawdown and beta. An approximation: today’s quantities over the whole year, ignoring when trades happened.'
                : 'Needs live market data (STOCKHISTORY): choose Live prices to add it.'}
            />
            <Field label="Benchmark ticker (optional)" help="For beta and the comparison column, such as SPY.">
              <input type="text" maxLength={20} disabled={!(draft.performance && draft.priceSource === 'live')} value={draft.benchmark} onChange={(event) => set({ benchmark: event.target.value })} />
            </Field>
          </fieldset>
          <button type="submit" hidden aria-hidden="true" tabIndex={-1} />
        </form>
        <div className="msb-foot">
          <div className="msb-foot-status">
            <p className="msb-preview" aria-live="polite">{problem ?? preview ?? ''}</p>
            {error && <p className="msb-error" role="alert">{error}</p>}
          </div>
          <button type="button" onClick={() => host.close()}>Cancel</button>
          <button type="button" className="msb-primary" disabled={busy || !!problem} onClick={() => void submit()}>{busy ? 'Building…' : 'Build'}</button>
        </div>
      </div>
    </div>
  )
}
