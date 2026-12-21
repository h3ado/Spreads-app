/**
 * Data › Get Data › Company Financials (SEC)… (lazy chunk): search a company on SEC EDGAR, choose
 * annual or quarterly periods, how many, which statements and the scale, see a preview, then load
 * (a) a new "AAPL financials" sheet, (b) a three-statement model's actual columns (the mapping is
 * shown first), or (c) a DuckDB data table in long format. Each load is one undo step.
 *
 * Everything EDGAR sends is untrusted: names and labels are rendered as React text, never markup.
 * Without SEC_USER_AGENT in .env.local the dialog says how to set it and makes no request.
 */
import { type FormEvent, useEffect, useId, useMemo, useRef, useState, useSyncExternalStore } from 'react'
import { createRoot, type Root } from 'react-dom/client'
import type { FUniver } from '@univerjs/presets'
import { useEscapeToClose } from '../../../app/use-escape'
import { DESKTOP_SETTINGS, isDesktop } from '../../../app/files'
import { SettingsButton } from '../../../app/SettingsButton'
import { companyFacts, type EdgarError, type EdgarStatus, edgarStatus, type Fetcher, searchCompanies } from '../client'
import { LONG_COLUMNS, longRows, planModel, planSheet, type Scale, SCALES, shown, toCsv, unitText } from '../layout'
import { buildStatements, type Section, type Statements } from '../statements'
import type { Company, CompanyFacts, Frequency } from '../types'
import { type ModelChoice, modelTargets, writeModelActuals, writeStatementsSheet } from '../write'
import './edgar-dialog.css'

type Target = 'sheet' | 'model' | 'table'

const SECTIONS: Array<{ key: Section; label: string }> = [
  { key: 'is', label: 'Income statement' },
  { key: 'bs', label: 'Balance sheet' },
  { key: 'cf', label: 'Cash flow' },
  { key: 'ps', label: 'Per share and shares' },
]

const ENV_EXAMPLE = '# .env.local (read by the app\'s server only)\nSEC_USER_AGENT=YourApp/1.0 your-email@example.com'

const number = (value: number, unit: string, scale: Scale) => {
  const digits = unit === 'per-share' ? 2 : unit === 'shares' || scale >= 1e6 ? 1 : 0
  return value.toLocaleString('en-US', { minimumFractionDigits: digits, maximumFractionDigits: digits })
}

export interface EdgarDialogProps {
  api: FUniver
  onClose: () => void
  fetcher?: Fetcher
  notify?: (message: string, type: 'success' | 'error' | 'info') => void
}

export function EdgarDialog({ api, onClose, fetcher = fetch, notify }: EdgarDialogProps) {
  const id = useId()
  const [status, setStatus] = useState<EdgarStatus | null>(null)
  const [error, setError] = useState<string | null>(null)
  const [query, setQuery] = useState('')
  const [searching, setSearching] = useState(false)
  const [companies, setCompanies] = useState<Company[] | null>(null)
  const [company, setCompany] = useState<Company | null>(null)
  const [facts, setFacts] = useState<CompanyFacts | null>(null)
  const [loadingFacts, setLoadingFacts] = useState(false)
  const [frequency, setFrequency] = useState<Frequency>('annual')
  const [count, setCount] = useState('5')
  const [sections, setSections] = useState<Section[]>(['is', 'bs', 'cf', 'ps'])
  const [scale, setScale] = useState<Scale>(1e6)
  const [target, setTarget] = useState<Target>('sheet')
  const [modelIndex, setModelIndex] = useState(0)
  const [busy, setBusy] = useState(false)
  const search = useRef<HTMLInputElement>(null)
  useEscapeToClose(onClose)

  const unitId = api.getActiveWorkbook()?.getId() ?? null
  const models = useMemo<ModelChoice[]>(() => (unitId ? modelTargets(api, unitId) : []), [api, unitId])
  const model = models[modelIndex] ?? null

  const closeButton = useRef<HTMLButtonElement>(null)
  useEffect(() => {
    closeButton.current?.focus()
    void edgarStatus(fetcher).then((s) => {
      if ('code' in s) setError(s.message)
      else setStatus(s)
    })
  }, [fetcher])

  const fail = (e: EdgarError) => setError(e.message)
  const configured = !!status?.configured
  // The search box takes focus once the server says EDGAR can be used (it is disabled until then).
  useEffect(() => {
    if (configured) search.current?.focus()
  }, [configured])

  const onSearch = async (event: FormEvent) => {
    event.preventDefault()
    if (!configured || !query.trim()) return
    setSearching(true)
    setError(null)
    const result = await searchCompanies(query, fetcher)
    setSearching(false)
    if (!result.ok) return fail(result.error)
    setCompanies(result.data)
    if (result.data.length === 1) void choose(result.data[0])
  }

  const choose = async (next: Company) => {
    setCompany(next)
    setFacts(null)
    setError(null)
    setLoadingFacts(true)
    const result = await companyFacts(next.cik, fetcher)
    setLoadingFacts(false)
    if (!result.ok) return fail(result.error)
    setFacts({ ...result.data, ticker: result.data.ticker ?? next.ticker })
  }

  const periods = Math.max(1, Math.min(frequency === 'annual' ? 20 : 40, Math.floor(Number(count) || 0)))
  const countProblem = !/^\d{1,2}$/.test(count.trim()) || Number(count) < 1 || Number(count) > (frequency === 'annual' ? 20 : 40)
    ? `Number of periods: 1 to ${frequency === 'annual' ? 20 : 40}.` : null
  const built = useMemo<{ st: Statements } | { problem: string } | null>(() => {
    if (!facts) return null
    if (!sections.length) return { problem: 'Choose at least one statement.' }
    try {
      return { st: buildStatements(facts, { frequency, count: periods, statements: sections }) }
    } catch (e) {
      return { problem: e instanceof Error ? e.message : String(e) }
    }
  }, [facts, frequency, periods, sections])
  const st = built && 'st' in built ? built.st : null
  const modelPlan = useMemo(() => (st && target === 'model' && model ? planModel(st, model.target) : null), [st, target, model])

  const problem = countProblem ?? (built && 'problem' in built ? built.problem : null) ?? (target === 'model' ? (!model ? 'This workbook has no three-statement model (Finance › Build Model › Three-Statement Model…).' : modelPlan?.problem ?? (modelPlan && !modelPlan.writes.length ? 'No EDGAR figure matches the model\'s lines.' : null)) : null)
  const ready = !!st && !problem && !busy && !!unitId

  const load = async () => {
    if (!st || !unitId || problem) return
    setBusy(true)
    setError(null)
    const name = st.company.ticker ?? `CIK ${Number(st.company.cik)}`
    try {
      if (target === 'sheet') {
        const plan = planSheet(st, { scale, loadedOn: new Date().toISOString().slice(0, 10) })
        const written = writeStatementsSheet(api, unitId, plan, `Load SEC financials (${name})`)
        notify?.(`Loaded ${st.periods.length} ${st.frequency === 'annual' ? 'years' : 'quarters'} of ${name} financials into "${written.name}".`, 'success')
      } else if (target === 'model' && model && modelPlan) {
        const n = writeModelActuals(api, unitId, model, modelPlan, `Load SEC actuals into model (${name})`)
        notify?.(`Wrote ${n} historical figures of ${name} into the model's actual periods.`, 'success')
      } else {
        const { loadDataController } = await import('../../../data')
        const controller = await loadDataController()
        const csv = toCsv(LONG_COLUMNS, longRows(st, sections))
        const tableName = `${name.replace(/[^A-Za-z0-9]+/g, '_')}_financials`
        const table = await controller.importFile(new File([csv], `${tableName}.csv`, { type: 'text/csv' }), { name: tableName, format: 'csv' })
        notify?.(`Loaded ${table.rowCount.toLocaleString('en-US')} figures of ${name} into the data table "${table.name}".`, 'success')
      }
      onClose()
    } catch (e) {
      setError(e instanceof Error ? e.message : String(e))
      setBusy(false)
    }
  }

  const toggle = (key: Section) => setSections((now) => (now.includes(key) ? now.filter((k) => k !== key) : SECTIONS.map((s) => s.key).filter((k) => k === key || now.includes(k))))

  return (
    <div className="sec-overlay" role="presentation" onMouseDown={(event) => { if (event.target === event.currentTarget) onClose() }}>
      <div className="sec-dialog" role="dialog" aria-modal="true" aria-labelledby={`${id}-title`} aria-describedby={`${id}-intro`}>
        <div className="sec-head">
          <h2 id={`${id}-title`}>Company Financials (SEC)</h2>
          <button ref={closeButton} type="button" className="sec-close" aria-label="Close" onClick={onClose}>×</button>
        </div>
        <div className="sec-body">
          <p id={`${id}-intro`} className="sec-muted">
            Income statement, balance sheet and cash flow as filed with the SEC (XBRL company facts from EDGAR), through this app&apos;s own server.
            {status?.fake ? ' Development stand-in: made-up companies (FAKE, WIDG, EURC), not SEC data.' : ''}
          </p>
          {status && !status.configured && (
            <div className="sec-setup" role="alert">
              {isDesktop ? (
                <>
                  <p>The SEC asks every program that reads EDGAR to name itself and give a contact address. Enter yours (e.g. <code>YourApp/1.0 your-email@yourmail.com</code>) in <strong>{DESKTOP_SETTINGS}</strong> (⌘,) under SEC EDGAR, then open this dialog again.</p>
                  <p className="sec-muted">Use your own name and e-mail address.</p>
                  <SettingsButton />
                </>
              ) : (
                <>
                  <p>{status.message ?? 'Set SEC_USER_AGENT in .env.local (e.g. `YourApp/1.0 your-email@example.com`).'}</p>
                  <pre className="sec-env" tabIndex={0} aria-label="Example .env.local">{ENV_EXAMPLE}</pre>
                  <p className="sec-muted">Use your own name and e-mail address. The file is in the project&apos;s root folder. Restart the app after changing it.</p>
                </>
              )}
            </div>
          )}
          <form className="sec-search" onSubmit={(e) => void onSearch(e)}>
            <label htmlFor={`${id}-q`}>Company or ticker</label>
            <input id={`${id}-q`} ref={search} type="search" value={query} maxLength={60} autoComplete="off" spellCheck={false}
              onChange={(e) => setQuery(e.target.value)} disabled={!configured} placeholder="AAPL, Apple, 320193" />
            <button type="submit" className="sec-primary" disabled={!configured || searching || !query.trim()}>{searching ? 'Searching…' : 'Search'}</button>
          </form>
          {companies && (
            companies.length === 0
              ? <p className="sec-muted" role="status">No company matches “{query.trim()}”.</p>
              : (
                <fieldset className="sec-companies">
                  <legend>Companies</legend>
                  {companies.map((c) => (
                    <label key={c.cik} className="sec-company">
                      <input type="radio" name={`${id}-company`} checked={company?.cik === c.cik} onChange={() => void choose(c)} />
                      <span><strong>{c.ticker}</strong> {c.name} <span className="sec-muted">CIK {c.cik}</span></span>
                    </label>
                  ))}
                </fieldset>
              )
          )}
          {company && (
            <div className="sec-options">
              <fieldset>
                <legend>Periods</legend>
                <label><input type="radio" name={`${id}-freq`} checked={frequency === 'annual'} onChange={() => { setFrequency('annual'); setCount('5') }} /> Annual</label>
                <label><input type="radio" name={`${id}-freq`} checked={frequency === 'quarterly'} onChange={() => { setFrequency('quarterly'); setCount('8') }} /> Quarterly</label>
                <label className="sec-count">Number of periods
                  <input type="number" min={1} max={frequency === 'annual' ? 20 : 40} value={count} onChange={(e) => setCount(e.target.value)} aria-invalid={!!countProblem} />
                </label>
              </fieldset>
              <fieldset>
                <legend>Statements</legend>
                {SECTIONS.map((s) => (
                  <label key={s.key}><input type="checkbox" checked={sections.includes(s.key)} onChange={() => toggle(s.key)} /> {s.label}</label>
                ))}
              </fieldset>
              <div className="sec-row">
                <label>Load into
                  <select value={target} onChange={(e) => setTarget(e.target.value as Target)}>
                    <option value="sheet">A new sheet</option>
                    <option value="model" disabled={!models.length}>A three-statement model&apos;s actuals{models.length ? '' : ' (none in this workbook)'}</option>
                    <option value="table">A data table (long format)</option>
                  </select>
                </label>
                {target === 'sheet' && (
                  <label>Scale
                    <select value={scale} onChange={(e) => setScale(Number(e.target.value) as Scale)}>
                      {SCALES.map((s) => <option key={s.value} value={s.value}>{s.label}</option>)}
                    </select>
                  </label>
                )}
                {target === 'model' && models.length > 1 && (
                  <label>Model
                    <select value={modelIndex} onChange={(e) => setModelIndex(Number(e.target.value))}>
                      {models.map((m, i) => <option key={m.model.label} value={i}>{m.model.label}</option>)}
                    </select>
                  </label>
                )}
              </div>
            </div>
          )}
          {error && <p className="sec-error" role="alert">{error}</p>}
          <div role="status" aria-live="polite" className="sec-status">
            {loadingFacts ? `Reading ${company?.ticker ?? 'the company'}'s filings…` : busy ? 'Loading…' : st && !problem ? `${st.company.name}: ${st.periods.length} ${st.frequency === 'annual' ? 'years' : 'quarters'} (${st.periods[0].label} to ${st.periods[st.periods.length - 1].label}), ${st.currency}, ${st.taxonomy === 'us-gaap' ? 'US GAAP' : 'IFRS'}.` : ''}
          </div>
          {problem && company && !loadingFacts && <p className="sec-error" role="alert">{problem}</p>}
          {st && target !== 'model' && <Preview st={st} scale={target === 'sheet' ? scale : 1} />}
          {st && target === 'model' && modelPlan && model && !modelPlan.problem && <Mapping plan={modelPlan} target={model} />}
          {st && st.warnings.length > 0 && <ul className="sec-warnings">{st.warnings.map((w) => <li key={w}>{w}</li>)}</ul>}
        </div>
        <div className="sec-foot">
          <button type="button" onClick={onClose}>Cancel</button>
          <button type="button" className="sec-primary" disabled={!ready} onClick={() => void load()}>{busy ? 'Loading…' : 'Load'}</button>
        </div>
      </div>
    </div>
  )
}

function Preview({ st, scale }: { st: Statements; scale: Scale }) {
  return (
    <div className="sec-preview" tabIndex={0} role="region" aria-label="Preview">
      <table>
        <caption>Preview {scale === 1 ? `(${st.currency})` : unitText(st.currency, scale)}; italic: derived</caption>
        <thead>
          <tr><th scope="col">Line</th>{st.periods.map((p) => <th key={p.end} scope="col">{p.label}</th>)}</tr>
        </thead>
        <tbody>
          {st.rows.filter((r) => r.type !== 'blank').map((r) => (
            r.type === 'heading'
              ? <tr key={`${r.section}-${r.key}`} className="sec-heading"><th scope="rowgroup" colSpan={st.periods.length + 1}>{r.label}</th></tr>
              : (
                <tr key={`${r.section}-${r.key}`} className={r.type === 'total' ? 'sec-total' : r.type === 'derived' ? 'sec-derived' : undefined}>
                  <th scope="row">{r.label}</th>
                  {r.cells.map((c, i) => (
                    <td key={i} className={c.kind === 'derived' ? 'sec-derived' : undefined}>{c.value === null ? '' : number(shown(r, c.value, scale), r.unit, scale)}</td>
                  ))}
                </tr>
              )
          ))}
        </tbody>
      </table>
    </div>
  )
}

function Mapping({ plan, target }: { plan: NonNullable<ReturnType<typeof planModel>>; target: ModelChoice }) {
  const unit = `${target.target.currency} ${target.target.scale === 1e6 ? 'm' : '000'}`
  return (
    <div className="sec-preview" tabIndex={0} role="region" aria-label="Mapping">
      <p className="sec-muted">
        Periods: {plan.matches.map((m) => `${m.model} ← ${m.edgar ? m.edgar.label : 'no EDGAR period (left as it is)'}`).join('; ')}.
        Costs are written as positive numbers, in the model&apos;s unit ({unit}).
      </p>
      <table>
        <caption>Mapping into {target.model.sheets.assumptions}: {plan.writes.length} cells</caption>
        <thead><tr><th scope="col">Model line</th><th scope="col">Period</th><th scope="col">Value</th><th scope="col">From</th></tr></thead>
        <tbody>
          {plan.writes.map((w) => (
            <tr key={`${w.key}-${w.period}`}>
              <th scope="row">{w.label}</th>
              <td>{w.period}</td>
              <td>{w.value.toLocaleString('en-US', { maximumFractionDigits: 1 })}</td>
              <td>{w.source.derived ? 'derived' : w.source.concept}</td>
            </tr>
          ))}
        </tbody>
      </table>
      {plan.missing.length > 0 && <p className="sec-muted">Not in the filings (left as they are): {plan.missing.map((m) => `${m.label} ${m.period}`).join(', ')}.</p>}
      {plan.imbalance.length > 0 && (
        <p className="sec-warning">
          The model&apos;s balance sheet has no lines for the filer&apos;s other assets, liabilities and equity, so its Balance check will show {plan.imbalance.map((b) => `${b.value.toLocaleString('en-US', { maximumFractionDigits: 1 })} in ${b.period}`).join(', ')}.
        </p>
      )}
    </div>
  )
}

/** Mounts the dialog on demand (one at a time) and returns focus where it was when it closes. */
export class EdgarDialogHost {
  private root: Root | null = null
  private element: HTMLElement | null = null
  private open = false
  private session = 0
  private version = 0
  private readonly listeners = new Set<() => void>()
  private returnFocus: HTMLElement | null = null

  constructor(readonly api: FUniver) {}

  readonly subscribe = (listener: () => void) => {
    this.listeners.add(listener)
    return () => this.listeners.delete(listener)
  }

  readonly getVersion = () => this.version

  private changed(): void {
    this.version++
    for (const listener of [...this.listeners]) listener()
  }

  readonly notify = (message: string, type: 'success' | 'error' | 'info') => {
    this.api.showMessage({ content: message, type: type as never, duration: 6000 })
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

function Host({ host }: { host: EdgarDialogHost }) {
  useSyncExternalStore(host.subscribe, host.getVersion)
  if (!host.isOpen()) return null
  return <EdgarDialog key={host.sessionId()} api={host.api} onClose={host.close} notify={host.notify} />
}
