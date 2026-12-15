/**
 * Finance › Build Model › DCF… / Trading Comps… / LBO… dialogs (lazy chunk, with ./host.tsx).
 * Defaults build a realistic example; every change is validated as you type (the Build button is
 * off while a problem shows, and the problem is in the polite preview line). Building is ONE undo
 * step. Everything read from the workbook (model and sheet names) is rendered as text.
 */
import type { FUniver } from '@univerjs/presets'
import { type ReactNode, type Ref, useEffect, useMemo, useRef, useState } from 'react'
import { useEscapeToClose } from '../../../app/use-escape'
import { stockCellsIn } from '../../../linked'
import { quoteSheet } from '../../../refs/mover'
import { columnLabel } from '../../../audit/formula/parse'
import { PERIODICITIES, PERIODICITY_LABEL, type Periodicity } from '../../timeline/model'
import { computePeriods, isoOf } from '../../timeline/periods'
import { buildComps, compsOptionsProblem, type CompsOptions, defaultCompsOptions, MULTIPLE_KEYS, MULTIPLE_LABELS, type MultipleKey, type Peer } from '../comps'
import { buildDcf, dcfOptionsProblem, type DcfOptions, defaultDcfOptions, waccOf } from '../dcf'
import { buildLbo, defaultLboOptions, lboOptionsProblem, type LboOptions } from '../lbo'
import { findThreeStatementModels, type LinkedModel } from '../linked-model'

export interface DialogHost {
  api: FUniver
  close(): void
}

const MONTH_NAMES = ['January', 'February', 'March', 'April', 'May', 'June', 'July', 'August', 'September', 'October', 'November', 'December']
const pct = (n: number) => String(Math.round(n * 1_000_000) / 10_000)
const num = (text: string) => (text.trim() === '' ? Number.NaN : Number(text))
const rate = (text: string) => num(text) / 100
const show = (n: number, digits = 1) => (Number.isFinite(n) ? n.toLocaleString('en-US', { minimumFractionDigits: digits, maximumFractionDigits: digits }) : '–')
const showPct = (n: number) => (Number.isFinite(n) ? `${(n * 100).toFixed(2)}%` : '–')

// ------------------------------------------------------------------ shared pieces

type Patch<D> = (patch: Partial<D>) => void

function useForm<D>(initial: () => D) {
  const [draft, setDraft] = useState<D>(initial)
  const [error, setError] = useState<string | null>(null)
  const set: Patch<D> = (patch) => {
    setError(null)
    setDraft((current) => ({ ...current, ...patch }))
  }
  return { draft, set, error, setError }
}

function Field({ label, children, wide = false }: { label: string; children: ReactNode; wide?: boolean }) {
  return (
    <label className={`msb-field${wide ? ' msb-wide' : ''}`}>
      <span>{label}</span>
      {children}
    </label>
  )
}

function fields<D extends object>(draft: D, set: Patch<D>) {
  const text = (key: keyof D, label: string, options: { disabled?: boolean; percent?: boolean; type?: string; maxLength?: number; wide?: boolean } = {}) => (
    <Field label={options.percent ? `${label} (%)` : label} wide={options.wide}>
      <input
        type={options.type ?? 'number'}
        step={options.type ? undefined : 'any'}
        inputMode={options.type ? undefined : 'decimal'}
        maxLength={options.maxLength}
        disabled={options.disabled}
        value={draft[key] as unknown as string}
        onChange={(event) => set({ [key]: event.target.value } as Partial<D>)}
      />
    </Field>
  )
  const check = (key: keyof D, label: string, disabled = false) => (
    <label className="msb-check">
      <input type="checkbox" disabled={disabled} checked={draft[key] as unknown as boolean} onChange={(event) => set({ [key]: event.target.checked } as Partial<D>)} />
      <span>{label}</span>
    </label>
  )
  const select = (key: keyof D, label: string, choices: Array<[string, string]>, disabled = false, wide = false) => (
    <Field label={label} wide={wide}>
      <select disabled={disabled} value={draft[key] as unknown as string} onChange={(event) => set({ [key]: event.target.value } as Partial<D>)}>
        {choices.map(([value, text]) => <option key={value} value={value}>{text}</option>)}
      </select>
    </Field>
  )
  return { text, check, select }
}

function Dialog({ title, host, children, preview, problem, error, busy, onBuild }: {
  title: string
  host: DialogHost
  children: ReactNode
  preview: string | null
  problem: string | null
  error: string | null
  busy: boolean
  onBuild(): void
}) {
  useEscapeToClose(() => host.close())
  const id = `msb-title-${title.replace(/\W+/g, '-').toLowerCase()}`
  return (
    <div className="msb-overlay" role="presentation" onMouseDown={(event) => event.target === event.currentTarget && host.close()}>
      <div className="msb-dialog" role="dialog" aria-modal="true" aria-labelledby={id}>
        <div className="msb-head">
          <h2 id={id}>{title}</h2>
          <button type="button" className="msb-close" aria-label="Close" onClick={() => host.close()}>×</button>
        </div>
        <form className="msb-body" aria-label={title} onSubmit={(event) => { event.preventDefault(); onBuild() }}>
          {children}
          <p className="msb-preview msb-wide" aria-live="polite">{problem ?? preview ?? ''}</p>
          {error && <p className="msb-error msb-wide" role="alert">{error}</p>}
          <button type="submit" hidden aria-hidden="true" tabIndex={-1} />
        </form>
        <div className="msb-foot">
          <button type="button" onClick={() => host.close()}>Cancel</button>
          <button type="button" className="msb-primary" disabled={busy || !!problem} onClick={() => onBuild()}>{busy ? 'Building…' : 'Build'}</button>
        </div>
      </div>
    </div>
  )
}

const UNIT_CHOICES: Array<[string, string]> = [['millions', 'Millions (m)'], ['thousands', 'Thousands (000)']]
const PERIOD_CHOICES: Array<[string, string]> = PERIODICITIES.map((p) => [p, PERIODICITY_LABEL[p]])
const FYE_CHOICES: Array<[string, string]> = MONTH_NAMES.map((m, i) => [String(i + 1), m])

/** The models a valuation can link to, by index ('' = own drivers). */
function useModels(api: FUniver, unitId: string): LinkedModel[] {
  return useMemo(() => (unitId ? findThreeStatementModels(api, unitId) : []), [api, unitId])
}

function useFirstFocus() {
  const first = useRef<HTMLInputElement>(null)
  useEffect(() => first.current?.focus(), [])
  return first
}

async function run(host: DialogHost, setBusy: (b: boolean) => void, setError: (e: string | null) => void, work: () => Promise<string>) {
  setBusy(true)
  try {
    const message = await work()
    host.close()
    host.api.showMessage?.({ content: message, type: 'success' as never, duration: 5000 })
  } catch (reason) {
    setError(reason instanceof Error ? reason.message : String(reason))
  } finally {
    setBusy(false)
  }
}

const problemsNote = (problems: string[]) => (problems.length ? ` Not computed: ${problems.join(' ')}` : '')

// ------------------------------------------------------------------ DCF

interface DcfDraft {
  companyName: string
  currency: string
  units: 'thousands' | 'millions'
  source: string // '' = own drivers, else the model's index
  start: string
  periodicity: Periodicity
  fye: string
  forecast: string
  baseRevenue: string
  growth: string
  margin: string
  da: string
  capex: string
  nwc: string
  tax: string
  valuationDate: string
  midYear: boolean
  discounting: 'periods' | 'dates'
  riskFree: string
  beta: string
  erp: string
  kd: string
  shieldTax: string
  weights: 'target' | 'market'
  debtWeight: string
  equityValue: string
  debtValue: string
  growthTv: string
  multiple: string
  tvLimit: string
  netDebtFromModel: boolean
  netDebt: string
  minorities: string
  associates: string
  shares: string
  sensitivity: boolean
}

function dcfDraft(o: DcfOptions): DcfDraft {
  const s = o.source.kind === 'standalone' ? o.source : null
  return {
    companyName: o.companyName, currency: o.currency, units: o.units, source: '',
    start: s?.firstPeriodStart ?? '', periodicity: s?.periodicity ?? 'year', fye: String(s?.fiscalYearEndMonth ?? 12), forecast: String(s?.forecastPeriods ?? 5),
    baseRevenue: String(o.drivers.baseRevenue), growth: pct(o.drivers.growth), margin: pct(o.drivers.ebitdaMargin), da: pct(o.drivers.daPercent),
    capex: pct(o.drivers.capexPercent), nwc: pct(o.drivers.nwcPercent), tax: pct(o.drivers.taxRate),
    valuationDate: '', midYear: o.midYear, discounting: o.discounting,
    riskFree: pct(o.wacc.riskFree), beta: String(o.wacc.beta), erp: pct(o.wacc.equityRiskPremium), kd: pct(o.wacc.preTaxCostOfDebt), shieldTax: pct(o.wacc.taxRate),
    weights: o.wacc.weights, debtWeight: pct(o.wacc.targetDebtWeight), equityValue: String(o.wacc.equityValue), debtValue: String(o.wacc.debtValue),
    growthTv: pct(o.terminal.growth), multiple: String(o.terminal.exitMultiple), tvLimit: pct(o.tvShareLimit),
    netDebtFromModel: true, netDebt: String(o.bridge.netDebt), minorities: String(o.bridge.minorities), associates: String(o.bridge.associates), shares: String(o.bridge.shares),
    sensitivity: o.sensitivity,
  }
}

function dcfOptions(d: DcfDraft, unitId: string, models: LinkedModel[]): DcfOptions {
  const model = d.source === '' ? null : models[Number(d.source)] ?? null
  return {
    unitId,
    companyName: d.companyName,
    currency: d.currency.trim().toUpperCase(),
    units: d.units,
    source: model
      ? { kind: 'linked', model }
      : { kind: 'standalone', firstPeriodStart: d.start, periodicity: d.periodicity, fiscalYearEndMonth: Number(d.fye), forecastPeriods: num(d.forecast) },
    drivers: { baseRevenue: num(d.baseRevenue), growth: rate(d.growth), ebitdaMargin: rate(d.margin), daPercent: rate(d.da), capexPercent: rate(d.capex), nwcPercent: rate(d.nwc), taxRate: rate(d.tax) },
    valuationDate: d.valuationDate || undefined,
    midYear: d.midYear,
    discounting: d.discounting,
    wacc: {
      riskFree: rate(d.riskFree), beta: num(d.beta), equityRiskPremium: rate(d.erp), preTaxCostOfDebt: rate(d.kd), taxRate: rate(d.shieldTax),
      weights: d.weights, targetDebtWeight: rate(d.debtWeight), equityValue: num(d.equityValue), debtValue: num(d.debtValue),
    },
    terminal: { growth: rate(d.growthTv), exitMultiple: num(d.multiple) },
    bridge: { netDebt: model && d.netDebtFromModel ? 'model' : num(d.netDebt), minorities: num(d.minorities), associates: num(d.associates), shares: num(d.shares) },
    tvShareLimit: rate(d.tvLimit),
    sensitivity: d.sensitivity,
  }
}

export function DcfDialog({ host }: { host: DialogHost }) {
  const { api } = host
  const unitId = api.getActiveWorkbook()?.getId() ?? ''
  const models = useModels(api, unitId)
  const { draft, set, error, setError } = useForm(() => dcfDraft(defaultDcfOptions()))
  const [busy, setBusy] = useState(false)
  const first = useFirstFocus()
  const options = useMemo(() => dcfOptions(draft, unitId, models), [draft, unitId, models])
  const problem = unitId ? dcfOptionsProblem(options) : 'No workbook is open.'
  const linked = options.source.kind === 'linked'
  const { text, check, select } = fields(draft, set)
  const preview = useMemo(() => {
    if (problem) return null
    const w = options.wacc
    const ke = w.riskFree + w.beta * w.equityRiskPremium
    let span = ''
    if (options.source.kind === 'standalone') {
      try {
        const s = options.source
        const periods = computePeriods({ firstPeriodStart: s.firstPeriodStart, periodicity: s.periodicity, count: 1 + s.forecastPeriods, fiscalYearEndMonth: s.fiscalYearEndMonth })
        span = ` on a new timeline: base period to ${isoOf(periods[0].end)}, forecast FY${periods[1].fiscalYear}–FY${periods[periods.length - 1].fiscalYear}`
      } catch {
        span = ''
      }
    } else span = ` linked to ${options.source.model.label}`
    return `A DCF sheet${span}. Cost of equity ${showPct(ke)}, WACC ${showPct(waccOf(options))}.${options.sensitivity ? ' Two sensitivity grids (WACC × g, WACC × exit multiple).' : ''} One undo step.`
  }, [options, problem])

  const build = () => {
    if (problem) {
      setError(problem)
      return
    }
    void run(host, setBusy, setError, async () => {
      const model = await buildDcf(api, options)
      return `Built the DCF on ${model.sheet.name}: value per share in ${model.a1('perShare')}.${problemsNote(model.problems)}`
    })
  }

  return (
    <Dialog title="DCF Valuation" host={host} preview={preview} problem={problem} error={error} busy={busy} onBuild={build}>
      <p className="msb-muted msb-wide">Discounted cash flow: unlevered free cash flow discounted at the WACC, plus a terminal value by Gordon growth and by an exit multiple; then net debt, minorities and associates to equity value per share. Blue cells in the result are inputs you can change.</p>
      <fieldset className="msb-group">
        <legend>Company</legend>
        <Field label="Company name"><input ref={first} type="text" maxLength={80} value={draft.companyName} onChange={(event) => set({ companyName: event.target.value })} /></Field>
        {text('currency', 'Currency', { type: 'text', maxLength: 3 })}
        {select('units', 'Units', UNIT_CHOICES, linked)}
      </fieldset>

      <fieldset className="msb-group">
        <legend>Cash flows</legend>
        {select('source', 'Free cash flow from', [['', 'Its own drivers (a new timeline)'], ...models.map((m, i): [string, string] => [String(i), `Linked: ${m.label}`])], false, true)}
        {linked
          ? <p className="msb-muted msb-wide">EBITDA, D&amp;A, capex, working-capital changes and the tax rate are read from the model’s rows, on its timeline; units follow the model.</p>
          : (<>
            {text('start', 'Base period starts', { type: 'date' })}
            {select('periodicity', 'Period length', PERIOD_CHOICES)}
            {select('fye', 'Fiscal year ends', FYE_CHOICES)}
            {text('forecast', 'Forecast periods')}
            {text('baseRevenue', 'Base-period revenue')}
            {text('growth', 'Revenue growth a year', { percent: true })}
            {text('margin', 'EBITDA margin', { percent: true })}
            {text('da', 'D&A, of revenue', { percent: true })}
            {text('capex', 'Capex, of revenue', { percent: true })}
            {text('nwc', 'Net working capital, of revenue', { percent: true })}
            {text('tax', 'Tax rate on EBIT', { percent: true })}
          </>)}
      </fieldset>

      <fieldset className="msb-group">
        <legend>Discounting</legend>
        {text('valuationDate', 'Valuation date (blank: end of the base period)', { type: 'date' })}
        {select('discounting', 'Discount times from', [['periods', 'Period counts (stubs pro rata)'], ['dates', 'The timeline’s dates']])}
        {check('midYear', 'Mid-year convention (a live switch on the sheet)')}
      </fieldset>

      <fieldset className="msb-group">
        <legend>Cost of capital (WACC)</legend>
        {text('riskFree', 'Risk-free rate', { percent: true })}
        {text('beta', 'Levered beta')}
        {text('erp', 'Equity risk premium', { percent: true })}
        {text('kd', 'Pre-tax cost of debt', { percent: true })}
        {text('shieldTax', 'Tax rate for the debt shield', { percent: true })}
        {select('weights', 'Capital weights', [['target', 'Target debt / (debt + equity)'], ['market', 'Market values']])}
        {draft.weights === 'target' ? text('debtWeight', 'Target debt weight', { percent: true }) : (<>
          {text('equityValue', 'Market value of equity')}
          {text('debtValue', 'Market value of debt')}
        </>)}
      </fieldset>

      <fieldset className="msb-group">
        <legend>Terminal value and equity bridge</legend>
        {text('growthTv', 'Terminal growth (Gordon)', { percent: true })}
        {text('multiple', 'Exit multiple (EV / EBITDA)')}
        {text('tvLimit', 'Warn when terminal value exceeds, of EV', { percent: true })}
        {linked && check('netDebtFromModel', 'Net debt from the model (base period)')}
        {text('netDebt', 'Net debt', { disabled: linked && draft.netDebtFromModel })}
        {text('minorities', 'Non-controlling interests')}
        {text('associates', 'Investments in associates')}
        {text('shares', 'Diluted shares')}
      </fieldset>

      <fieldset className="msb-group">
        <legend>Options</legend>
        {check('sensitivity', 'Sensitivity grids of value per share (WACC × g, WACC × exit multiple), as values')}
      </fieldset>
    </Dialog>
  )
}

// ------------------------------------------------------------------ trading comps

interface PeerDraft { company: string; ticker: string; price: string; stockCell: string; shares: string; netDebt: string; revenueLtm: string; revenueNtm: string; ebitdaLtm: string; ebitdaNtm: string; epsLtm: string; epsNtm: string }
const PEER_FIELDS: Array<[keyof PeerDraft, string]> = [
  ['company', 'Company'], ['ticker', 'Ticker'], ['price', 'Share price'], ['shares', 'Diluted shares'], ['netDebt', 'Net debt'],
  ['revenueLtm', 'Revenue LTM'], ['revenueNtm', 'Revenue NTM'], ['ebitdaLtm', 'EBITDA LTM'], ['ebitdaNtm', 'EBITDA NTM'], ['epsLtm', 'EPS LTM'], ['epsNtm', 'EPS NTM'],
]

const peerDraft = (p: Peer): PeerDraft => ({
  company: p.company, ticker: p.ticker, price: p.price === null ? '' : String(p.price), stockCell: p.stockCell ?? '', shares: String(p.shares), netDebt: String(p.netDebt),
  revenueLtm: String(p.revenueLtm), revenueNtm: String(p.revenueNtm), ebitdaLtm: String(p.ebitdaLtm), ebitdaNtm: String(p.ebitdaNtm), epsLtm: String(p.epsLtm), epsNtm: String(p.epsNtm),
})
const peerOf = (p: PeerDraft): Peer => ({
  company: p.company, ticker: p.ticker, price: p.stockCell ? null : num(p.price), ...(p.stockCell ? { stockCell: p.stockCell } : {}), shares: num(p.shares), netDebt: num(p.netDebt),
  revenueLtm: num(p.revenueLtm), revenueNtm: num(p.revenueNtm), ebitdaLtm: num(p.ebitdaLtm), ebitdaNtm: num(p.ebitdaNtm), epsLtm: num(p.epsLtm), epsNtm: num(p.epsNtm),
})

interface CompsDraft { targetName: string; currency: string; units: 'thousands' | 'millions'; peers: PeerDraft[]; target: PeerDraft; multiples: MultipleKey[] }

export function CompsDialog({ host }: { host: DialogHost }) {
  const { api } = host
  const fWorkbook = api.getActiveWorkbook()
  const unitId = fWorkbook?.getId() ?? ''
  // Stocks linked-data cells in the selection can become the peers (price = Cell.Price).
  const stocks = useMemo(() => {
    const sheet = fWorkbook?.getActiveSheet()
    const range = fWorkbook?.getActiveRange()?.getRange()
    if (!sheet || !range || !unitId) return { cells: [] as ReturnType<typeof stockCellsIn>, sheetName: '' }
    return { cells: stockCellsIn(unitId, sheet.getSheetId(), range).slice(0, 60), sheetName: sheet.getSheetName() }
  }, [fWorkbook, unitId])
  const defaults = useMemo(() => defaultCompsOptions(), [])
  const [draft, setDraft] = useState<CompsDraft>(() => ({
    targetName: defaults.targetName, currency: defaults.currency, units: defaults.units,
    peers: defaults.peers.map(peerDraft),
    target: peerDraft({ ...defaults.target, company: defaults.targetName }),
    multiples: [...defaults.multiples],
  }))
  const [error, setError] = useState<string | null>(null)
  const [busy, setBusy] = useState(false)
  const first = useFirstFocus()
  const set = (patch: Partial<CompsDraft>) => {
    setError(null)
    setDraft((d) => ({ ...d, ...patch }))
  }
  const setPeer = (i: number, patch: Partial<PeerDraft>) => set({ peers: draft.peers.map((p, j) => (j === i ? { ...p, ...patch } : p)) })
  const options = useMemo((): CompsOptions => {
    const t = peerOf(draft.target)
    return {
      unitId, targetName: draft.targetName, currency: draft.currency.trim().toUpperCase(), units: draft.units, peers: draft.peers.map(peerOf),
      target: { ticker: draft.target.ticker, price: Number.isFinite(t.price) ? t.price : null, shares: t.shares, netDebt: t.netDebt, revenueLtm: t.revenueLtm, revenueNtm: t.revenueNtm, ebitdaLtm: t.ebitdaLtm, ebitdaNtm: t.ebitdaNtm, epsLtm: t.epsLtm, epsNtm: t.epsNtm },
      multiples: MULTIPLE_KEYS.filter((m) => draft.multiples.includes(m)),
    }
  }, [draft, unitId])
  const problem = unitId ? compsOptionsProblem(options) : 'No workbook is open.'
  const preview = problem ? null : `A Comps sheet: ${options.peers.length} peers, statistics of six multiples (n.m. left out), and ${options.targetName.trim()}’s implied value per share from ${options.multiples.map((m) => MULTIPLE_LABELS[m]).join(', ')}. One undo step.`
  const useStocks = () => {
    const peers = stocks.cells.map((cell, i): PeerDraft => {
      const example = draft.peers[i % draft.peers.length] ?? peerDraft(defaults.peers[i % defaults.peers.length])
      return { ...example, company: cell.name, ticker: cell.display, price: '', stockCell: `${quoteSheet(stocks.sheetName)}!${columnLabel(cell.column)}${cell.row + 1}` }
    })
    set({ peers })
  }
  const build = () => {
    if (problem) {
      setError(problem)
      return
    }
    void run(host, setBusy, setError, async () => {
      const model = await buildComps(api, options)
      return `Built the trading comps on ${model.sheet.name}.`
    })
  }
  const input = (value: string, label: string, onChange: (v: string) => void, kind: 'text' | 'number' = 'number', ref?: Ref<HTMLInputElement>) => (
    <input ref={ref} aria-label={label} type={kind} step={kind === 'number' ? 'any' : undefined} inputMode={kind === 'number' ? 'decimal' : undefined} value={value} onChange={(event) => onChange(event.target.value)} />
  )

  return (
    <Dialog title="Trading Comps" host={host} preview={preview} problem={problem} error={error} busy={busy} onBuild={build}>
      <p className="msb-muted msb-wide">Peers’ multiples (EV / Revenue, EV / EBITDA, P / E; last and next twelve months) and their statistics; a multiple is n.m. when its denominator is zero or negative and is left out. The chosen multiples at the 25th percentile, median and 75th percentile value the target. The example peers are fictional: replace their figures.</p>
      <fieldset className="msb-group">
        <legend>Target</legend>
        <Field label="Target name"><input ref={first} type="text" maxLength={80} value={draft.targetName} onChange={(event) => set({ targetName: event.target.value })} /></Field>
        <Field label="Currency"><input type="text" maxLength={3} value={draft.currency} onChange={(event) => set({ currency: event.target.value })} /></Field>
        <Field label="Units">
          <select value={draft.units} onChange={(event) => set({ units: event.target.value as CompsDraft['units'] })}>
            {UNIT_CHOICES.map(([v, t]) => <option key={v} value={v}>{t}</option>)}
          </select>
        </Field>
        {PEER_FIELDS.filter(([key]) => key !== 'company').map(([key, label]) => (
          <Field key={key} label={`Target ${label.toLowerCase()}${key === 'price' ? ' (optional)' : ''}`}>
            <input type={key === 'ticker' ? 'text' : 'number'} step={key === 'ticker' ? undefined : 'any'} value={draft.target[key]} onChange={(event) => set({ target: { ...draft.target, [key]: event.target.value } })} />
          </Field>
        ))}
      </fieldset>

      <fieldset className="msb-group">
        <legend>Peers</legend>
        {stocks.cells.length > 0 && (
          <p className="msb-wide">
            <button type="button" onClick={useStocks}>{`Use the ${stocks.cells.length} Stocks cells selected as the peers (price = Cell.Price)`}</button>
          </p>
        )}
        <div className="msb-wide msb-table-wrap">
          <table className="msb-table">
            <thead>
              <tr>{PEER_FIELDS.map(([key, label]) => <th key={key} scope="col">{label}</th>)}<th scope="col"><span className="msb-sr">Remove</span></th></tr>
            </thead>
            <tbody>
              {draft.peers.map((p, i) => (
                <tr key={i}>
                  {PEER_FIELDS.map(([key, label]) => (
                    <td key={key}>
                      {key === 'price' && p.stockCell
                        ? <span title={`=${p.stockCell}.Price`}>{`=${p.stockCell}.Price`}</span>
                        : input(p[key], `Peer ${i + 1} ${label.toLowerCase()}`, (v) => setPeer(i, { [key]: v }), key === 'company' || key === 'ticker' ? 'text' : 'number')}
                    </td>
                  ))}
                  <td><button type="button" aria-label={`Remove peer ${i + 1}`} disabled={draft.peers.length <= 2} onClick={() => set({ peers: draft.peers.filter((_, j) => j !== i) })}>−</button></td>
                </tr>
              ))}
            </tbody>
          </table>
        </div>
        <p className="msb-wide"><button type="button" disabled={draft.peers.length >= 60} onClick={() => set({ peers: [...draft.peers, { ...peerDraft(defaults.peers[draft.peers.length % defaults.peers.length]), company: `Peer ${draft.peers.length + 1}`, ticker: '' }] })}>Add peer</button></p>
      </fieldset>

      <fieldset className="msb-group">
        <legend>Multiples that value the target</legend>
        {MULTIPLE_KEYS.map((m) => (
          <label key={m} className="msb-check">
            <input type="checkbox" checked={draft.multiples.includes(m)} onChange={(event) => set({ multiples: event.target.checked ? [...draft.multiples, m] : draft.multiples.filter((x) => x !== m) })} />
            <span>{MULTIPLE_LABELS[m]}</span>
          </label>
        ))}
      </fieldset>
    </Dialog>
  )
}

// ------------------------------------------------------------------ LBO

interface TrancheDraft { name: string; multiple: string; rate: string; amortisation: string; sweep: string }

interface LboDraft {
  companyName: string
  currency: string
  units: 'thousands' | 'millions'
  source: string
  start: string
  periodicity: Periodicity
  fye: string
  hold: string
  revenue: string
  ebitda: string
  growth: string
  margin: string
  da: string
  capex: string
  nwc: string
  tax: string
  entryMultiple: string
  fees: string
  minimumCash: string
  exitMultiple: string
  tranches: TrancheDraft[]
  sensitivity: boolean
}

function lboDraft(o: LboOptions): LboDraft {
  const s = o.source.kind === 'standalone' ? o.source : null
  const d = o.operations
  return {
    companyName: o.companyName, currency: o.currency, units: o.units, source: '',
    start: s?.firstPeriodStart ?? '', periodicity: s?.periodicity ?? 'year', fye: String(s?.fiscalYearEndMonth ?? 12), hold: String(s?.holdPeriods ?? 5),
    revenue: String(d.revenue), ebitda: String(d.ebitda), growth: pct(d.growth), margin: pct(d.ebitdaMargin), da: pct(d.daPercent), capex: pct(d.capexPercent), nwc: pct(d.nwcPercent), tax: pct(d.taxRate),
    entryMultiple: String(o.entryMultiple), fees: pct(o.feesPercent), minimumCash: String(o.minimumCash), exitMultiple: String(o.exitMultiple),
    tranches: o.tranches.map((t) => ({ name: t.name, multiple: String(t.multiple), rate: pct(t.rate), amortisation: pct(t.amortisation), sweep: pct(t.sweep) })),
    sensitivity: o.sensitivity,
  }
}

function lboOptions(d: LboDraft, unitId: string, models: LinkedModel[]): LboOptions {
  const model = d.source === '' ? null : models[Number(d.source)] ?? null
  return {
    unitId,
    companyName: d.companyName,
    currency: d.currency.trim().toUpperCase(),
    units: d.units,
    source: model ? { kind: 'linked', model } : { kind: 'standalone', firstPeriodStart: d.start, periodicity: d.periodicity, fiscalYearEndMonth: Number(d.fye), holdPeriods: num(d.hold) },
    operations: { revenue: num(d.revenue), ebitda: num(d.ebitda), growth: rate(d.growth), ebitdaMargin: rate(d.margin), daPercent: rate(d.da), capexPercent: rate(d.capex), nwcPercent: rate(d.nwc), taxRate: rate(d.tax) },
    entryMultiple: num(d.entryMultiple),
    feesPercent: rate(d.fees),
    minimumCash: num(d.minimumCash),
    exitMultiple: num(d.exitMultiple),
    tranches: d.tranches.map((t) => ({ name: t.name, multiple: num(t.multiple), rate: rate(t.rate), amortisation: rate(t.amortisation), sweep: rate(t.sweep) })),
    sensitivity: d.sensitivity,
  }
}

export function LboDialog({ host }: { host: DialogHost }) {
  const { api } = host
  const unitId = api.getActiveWorkbook()?.getId() ?? ''
  const models = useModels(api, unitId)
  const { draft, set, error, setError } = useForm(() => lboDraft(defaultLboOptions()))
  const [busy, setBusy] = useState(false)
  const first = useFirstFocus()
  const options = useMemo(() => lboOptions(draft, unitId, models), [draft, unitId, models])
  const problem = unitId ? lboOptionsProblem(options) : 'No workbook is open.'
  const linked = options.source.kind === 'linked'
  const { text, check, select } = fields(draft, set)
  const preview = useMemo(() => {
    if (problem) return null
    const leverage = options.tranches.reduce((sum, t) => sum + t.multiple, 0)
    const ebitda = options.source.kind === 'standalone' ? options.operations.ebitda : null
    const money = ebitda === null ? '' : ` On ${show(ebitda)} of LTM EBITDA: EV ${show(ebitda * options.entryMultiple)}, debt ${show(ebitda * leverage)}, sponsor equity ${show(ebitda * (options.entryMultiple * (1 + options.feesPercent) - leverage) + options.minimumCash)}.`
    return `Entry ${show(options.entryMultiple)}x, debt ${show(leverage)}x EBITDA in ${options.tranches.length} tranche${options.tranches.length === 1 ? '' : 's'}, exit ${show(options.exitMultiple)}x.${money}${linked ? ' Operations linked to the model.' : ''} One undo step.`
  }, [options, problem, linked])
  const setTranche = (i: number, patch: Partial<TrancheDraft>) => set({ tranches: draft.tranches.map((t, j) => (j === i ? { ...t, ...patch } : t)) })
  const build = () => {
    if (problem) {
      setError(problem)
      return
    }
    void run(host, setBusy, setError, async () => {
      const model = await buildLbo(api, options)
      return `Built the LBO on ${model.sheet.name}: IRR in ${model.a1('irr')}, MOIC in ${model.a1('moic')}.${problemsNote(model.problems)}`
    })
  }
  const TRANCHE_FIELDS: Array<[keyof TrancheDraft, string]> = [['name', 'Tranche'], ['multiple', '× EBITDA'], ['rate', 'Rate (%)'], ['amortisation', 'Amortisation a year (%)'], ['sweep', 'Cash sweep (%)']]

  return (
    <Dialog title="LBO Model" host={host} preview={preview} problem={problem} error={error} busy={busy} onBuild={build}>
      <p className="msb-muted msb-wide">A leveraged buyout: sources and uses at close, operating projections, debt with amortisation and an optional cash sweep (interest on opening balances: no circular reference), exit at the end of the last period, IRR (XIRR on the dates) and MOIC.</p>
      <fieldset className="msb-group">
        <legend>Company</legend>
        <Field label="Company name"><input ref={first} type="text" maxLength={80} value={draft.companyName} onChange={(event) => set({ companyName: event.target.value })} /></Field>
        {text('currency', 'Currency', { type: 'text', maxLength: 3 })}
        {select('units', 'Units', UNIT_CHOICES, linked)}
      </fieldset>

      <fieldset className="msb-group">
        <legend>Operations</legend>
        {select('source', 'Projections from', [['', 'Their own drivers (a new timeline)'], ...models.map((m, i): [string, string] => [String(i), `Linked: ${m.label}`])], false, true)}
        {!linked && (<>
          {text('start', 'LTM period starts', { type: 'date' })}
          {select('periodicity', 'Period length', PERIOD_CHOICES)}
          {select('fye', 'Fiscal year ends', FYE_CHOICES)}
          {text('hold', 'Holding periods')}
          {text('revenue', 'LTM revenue')}
          {text('ebitda', 'LTM EBITDA')}
          {text('growth', 'Revenue growth a year', { percent: true })}
          {text('margin', 'EBITDA margin', { percent: true })}
          {text('da', 'D&A, of revenue', { percent: true })}
          {text('capex', 'Capex, of revenue', { percent: true })}
          {text('nwc', 'Net working capital, of revenue', { percent: true })}
          {text('tax', 'Tax rate', { percent: true })}
        </>)}
      </fieldset>

      <fieldset className="msb-group">
        <legend>Transaction and exit</legend>
        {text('entryMultiple', 'Entry multiple (EV / LTM EBITDA)')}
        {text('fees', 'Transaction fees, of EV', { percent: true })}
        {text('minimumCash', 'Cash to the balance sheet at close')}
        {text('exitMultiple', 'Exit multiple (EV / EBITDA)')}
      </fieldset>

      <fieldset className="msb-group">
        <legend>Debt tranches</legend>
        <div className="msb-wide msb-table-wrap">
          <table className="msb-table">
            <thead>
              <tr>{TRANCHE_FIELDS.map(([key, label]) => <th key={key} scope="col">{label}</th>)}<th scope="col"><span className="msb-sr">Remove</span></th></tr>
            </thead>
            <tbody>
              {draft.tranches.map((t, i) => (
                <tr key={i}>
                  {TRANCHE_FIELDS.map(([key, label]) => (
                    <td key={key}>
                      <input aria-label={`Tranche ${i + 1} ${label}`} type={key === 'name' ? 'text' : 'number'} step={key === 'name' ? undefined : 'any'} value={t[key]} onChange={(event) => setTranche(i, { [key]: event.target.value })} />
                    </td>
                  ))}
                  <td><button type="button" aria-label={`Remove tranche ${i + 1}`} disabled={draft.tranches.length <= 1} onClick={() => set({ tranches: draft.tranches.filter((_, j) => j !== i) })}>−</button></td>
                </tr>
              ))}
            </tbody>
          </table>
        </div>
        <p className="msb-wide"><button type="button" disabled={draft.tranches.length >= 6} onClick={() => set({ tranches: [...draft.tranches, { name: `Tranche ${draft.tranches.length + 1}`, multiple: '0.5', rate: '10', amortisation: '0', sweep: '0' }] })}>Add tranche</button></p>
      </fieldset>

      <fieldset className="msb-group">
        <legend>Options</legend>
        {check('sensitivity', 'Sensitivity grid of IRR (entry × exit multiple), as values')}
      </fieldset>
    </Dialog>
  )
}
