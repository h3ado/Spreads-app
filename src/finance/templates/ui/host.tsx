/**
 * Finance › Build Model dialogs (lazy chunk): the Three-Statement Model builder here, the
 * DCF / Trading Comps / LBO builders (./valuation-dialogs.tsx), and the Debt Schedule and
 * Distribution Waterfall blocks (src/finance/blocks/ui), and Variance Analysis
 * (src/finance/variance/ui). Everything from the workbook
 * (timeline names) is rendered as text. Building is one undo step (../three-statement.ts);
 * registering scenario inputs, when ticked, is a second one.
 */
import type { FUniver } from '@univerjs/presets'
import { lazy, type ReactNode, Suspense, useEffect, useMemo, useRef, useState, useSyncExternalStore } from 'react'
import { createRoot, type Root } from 'react-dom/client'
import { useEscapeToClose } from '../../../app/use-escape'
import { DebtDialog } from '../../blocks/ui/DebtDialog'
import { WaterfallDialog } from '../../blocks/ui/WaterfallDialog'
import { VarianceDialog } from '../../variance/ui/VarianceDialog'
import { registerScenarioInputs } from '../../scenarios'
import { listTimelines } from '../../timeline/api'
import { PERIODICITIES, PERIODICITY_LABEL, type Periodicity, MONTHS_PER_PERIOD } from '../../timeline/model'
import { computePeriods, isoOf } from '../../timeline/periods'
import {
  buildThreeStatement, defaultOptions, keyDrivers, MAX_SCENARIO_CELLS, previewProblem, type ThreeStatementOptions,
} from '../three-statement'
import { CompsDialog, DcfDialog, LboDialog } from './valuation-dialogs'
import { MenuItem } from '../../../app/menu-item'
import { SCHEDULE_COMMANDS } from '../catalog'
import './model-builder.css'

// Consolidation and the schedules: their own chunks, loaded when first opened.
const ConsolidationDialog = lazy(() => import('../../consolidation/ui/ConsolidationDialog').then((m) => ({ default: m.ConsolidationDialog })))
const schedules = () => import('../../schedules/ui/ScheduleDialogs')
const DepreciationDialog = lazy(() => schedules().then((m) => ({ default: m.DepreciationDialog })))
const LeaseDialog = lazy(() => schedules().then((m) => ({ default: m.LeaseDialog })))
const DeferredRevenueDialog = lazy(() => schedules().then((m) => ({ default: m.DeferredRevenueDialog })))
const CapTableDialog = lazy(() => schedules().then((m) => ({ default: m.CapTableDialog })))
// The portfolio tracker (src/finance/portfolio): its own chunk with its builder.
const PortfolioDialog = lazy(() => import('../../portfolio/ui/PortfolioDialog').then((m) => ({ default: m.PortfolioDialog })))

export class ModelBuilderHost {
  private root: Root | null = null
  private element: HTMLElement | null = null
  private open = false
  builder = 'three-statement'
  session = 0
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

  isOpen(): boolean {
    return this.open
  }

  show(builder: string): void {
    if (!this.root) {
      this.element = document.createElement('div')
      document.body.appendChild(this.element)
      this.root = createRoot(this.element)
      this.root.render(<Host host={this} />)
    }
    if (!this.open) this.returnFocus = document.activeElement instanceof HTMLElement ? document.activeElement : null
    this.open = true
    this.builder = builder
    this.session++
    this.changed()
  }

  close(): void {
    this.open = false
    this.changed()
    this.returnFocus?.focus?.()
    this.returnFocus = null
  }

  dispose(): void {
    const root = this.root
    this.root = null
    if (root) queueMicrotask(() => root.unmount())
    this.element?.remove()
  }
}

function Host({ host }: { host: ModelBuilderHost }) {
  useSyncExternalStore(host.subscribe, host.getVersion)
  if (!host.isOpen()) return null
  switch (host.builder) {
    case 'debt': return <DebtDialog key={host.session} host={host} />
    case 'waterfall': return <WaterfallDialog key={host.session} host={host} />
    case 'dcf': return <DcfDialog key={host.session} host={host} />
    case 'comps': return <CompsDialog key={host.session} host={host} />
    case 'lbo': return <LboDialog key={host.session} host={host} />
    case 'variance': return <VarianceDialog key={host.session} host={host} />
    case 'schedules': return <SchedulesMenu key={host.session} host={host} />
    case 'consolidation': return <Suspense fallback={null}><ConsolidationDialog key={host.session} host={host} /></Suspense>
    case 'depreciation': return <Suspense fallback={null}><DepreciationDialog key={host.session} host={host} /></Suspense>
    case 'lease': return <Suspense fallback={null}><LeaseDialog key={host.session} host={host} /></Suspense>
    case 'deferred-revenue': return <Suspense fallback={null}><DeferredRevenueDialog key={host.session} host={host} /></Suspense>
    case 'cap-table': return <Suspense fallback={null}><CapTableDialog key={host.session} host={host} /></Suspense>
    case 'portfolio': return <Suspense fallback={null}><PortfolioDialog key={host.session} host={host} /></Suspense>
    default: return <ThreeStatementDialog key={host.session} host={host} />
  }
}

/**
 * Finance › Build Model › Schedules ▸: the four schedules as a menu next to the Build Model button
 * (Univer's ribbon dropdowns have no submenus). Arrow keys move, Enter opens, Escape closes.
 */
function SchedulesMenu({ host }: { host: ModelBuilderHost }) {
  const list = useRef<HTMLDivElement>(null)
  useEscapeToClose(() => host.close())
  useEffect(() => list.current?.querySelector<HTMLElement>('[role=menuitem]')?.focus(), [])
  const anchor = typeof document !== 'undefined' ? document.querySelector('[data-u-command="finance.menu.build"]')?.getBoundingClientRect() : null
  const style = anchor && anchor.width > 0 ? { left: Math.max(8, Math.min(anchor.left, window.innerWidth - 230)), top: anchor.bottom + 4 } : undefined
  const move = (event: React.KeyboardEvent) => {
    const items = [...(list.current?.querySelectorAll<HTMLElement>('[role=menuitem]') ?? [])]
    const at = items.indexOf(document.activeElement as HTMLElement)
    if (event.key === 'ArrowDown' || event.key === 'ArrowUp') {
      event.preventDefault()
      items[(at + (event.key === 'ArrowDown' ? 1 : items.length - 1)) % items.length]?.focus()
    } else if (event.key === 'Home' || event.key === 'End') {
      event.preventDefault()
      items[event.key === 'Home' ? 0 : items.length - 1]?.focus()
    } else if (event.key === 'Tab') host.close()
  }
  return (
    <div className="msb-menu-overlay" role="presentation" onMouseDown={(event) => event.target === event.currentTarget && host.close()}>
      <div ref={list} className={`msb-menu${style ? '' : ' msb-menu--centred'}`} style={style} role="menu" aria-label="Schedules" onKeyDown={move}>
        {SCHEDULE_COMMANDS.map(([, builder, title, description]) => (
          <MenuItem key={builder} className="msb-menu__item" label={title} description={description} tabIndex={-1} onClick={() => host.show(builder)} />
        ))}
      </div>
    </div>
  )
}

const MONTH_NAMES = ['January', 'February', 'March', 'April', 'May', 'June', 'July', 'August', 'September', 'October', 'November', 'December']

/** Every number the form holds, as typed (percentages in %). */
interface Draft {
  companyName: string
  currency: string
  units: 'thousands' | 'millions'
  timeline: string // '' = new
  start: string
  periodicity: Periodicity
  fye: string
  actual: string
  forecast: string
  revenueMethod: 'growth' | 'price-volume'
  growth: string
  volumeGrowth: string
  priceGrowth: string
  cogs: string
  sgaInclude: boolean
  sgaMethod: 'percent' | 'growth'
  sga: string
  rndInclude: boolean
  rndMethod: 'percent' | 'growth'
  rnd: string
  capex: string
  depMethod: 'percent-opening' | 'straight-line'
  depRate: string
  depYears: string
  dso: string
  dio: string
  dpo: string
  debtInclude: boolean
  debtOpening: string
  repayment: string
  rate: string
  basis: 'opening' | 'average'
  tax: string
  payout: string
  examples: boolean
  scenarios: boolean
}

const pct = (n: number) => String(Math.round(n * 10_000) / 100)

function draftOf(o: ThreeStatementOptions): Draft {
  const t = o.timeline.kind === 'new' ? o.timeline : null
  return {
    companyName: o.companyName, currency: o.currency, units: o.units, timeline: '',
    start: t?.firstPeriodStart ?? '', periodicity: t?.periodicity ?? 'year', fye: String(t?.fiscalYearEndMonth ?? 12), actual: String(t?.actualPeriods ?? 2), forecast: String(t?.forecastPeriods ?? 5),
    revenueMethod: o.revenue.method, growth: pct(o.revenue.growth), volumeGrowth: pct(o.revenue.volumeGrowth), priceGrowth: pct(o.revenue.priceGrowth),
    cogs: pct(o.cogsPercent),
    sgaInclude: o.sga.include, sgaMethod: o.sga.method, sga: pct(o.sga.value),
    rndInclude: o.rnd.include, rndMethod: o.rnd.method, rnd: pct(o.rnd.value),
    capex: pct(o.capexPercent), depMethod: o.depreciation.method, depRate: pct(o.depreciation.rate), depYears: String(o.depreciation.years),
    dso: String(o.workingCapital.dso), dio: String(o.workingCapital.dio), dpo: String(o.workingCapital.dpo),
    debtInclude: o.debt.include, debtOpening: String(o.debt.opening), repayment: String(o.debt.repaymentPerYear), rate: pct(o.debt.rate), basis: o.debt.basis,
    tax: pct(o.taxRate), payout: pct(o.payout), examples: o.exampleActuals, scenarios: o.scenarioDrivers,
  }
}

const num = (text: string) => (text.trim() === '' ? Number.NaN : Number(text))
const rate = (text: string) => num(text) / 100

function optionsOf(d: Draft, unitId: string): ThreeStatementOptions {
  return {
    unitId,
    companyName: d.companyName,
    currency: d.currency.trim().toUpperCase(),
    units: d.units,
    timeline: d.timeline
      ? { kind: 'existing', name: d.timeline }
      : { kind: 'new', firstPeriodStart: d.start, periodicity: d.periodicity, fiscalYearEndMonth: Number(d.fye), actualPeriods: num(d.actual), forecastPeriods: num(d.forecast) },
    revenue: { method: d.revenueMethod, growth: rate(d.growth), volumeGrowth: rate(d.volumeGrowth), priceGrowth: rate(d.priceGrowth) },
    cogsPercent: rate(d.cogs),
    sga: { include: d.sgaInclude, method: d.sgaMethod, value: rate(d.sga) },
    rnd: { include: d.rndInclude, method: d.rndMethod, value: rate(d.rnd) },
    capexPercent: rate(d.capex),
    depreciation: { method: d.depMethod, rate: rate(d.depRate), years: num(d.depYears) },
    workingCapital: { dso: num(d.dso), dio: num(d.dio), dpo: num(d.dpo) },
    debt: { include: d.debtInclude, opening: num(d.debtOpening), repaymentPerYear: num(d.repayment), rate: rate(d.rate), basis: d.basis },
    taxRate: rate(d.tax),
    payout: rate(d.payout),
    exampleActuals: d.examples,
    scenarioDrivers: d.scenarios,
  }
}

function ThreeStatementDialog({ host }: { host: ModelBuilderHost }) {
  const { api } = host
  useEscapeToClose(() => host.close())
  const unitId = api.getActiveWorkbook()?.getId() ?? ''
  const timelines = unitId ? listTimelines(unitId) : []
  const [draft, setDraft] = useState<Draft>(() => draftOf(defaultOptions()))
  const [error, setError] = useState<string | null>(null)
  const [busy, setBusy] = useState(false)
  const first = useRef<HTMLInputElement>(null)
  useEffect(() => first.current?.focus(), [])
  const set = (patch: Partial<Draft>) => {
    setError(null)
    setDraft((current) => ({ ...current, ...patch }))
  }
  const options = useMemo(() => optionsOf(draft, unitId), [draft, unitId])
  const problem = useMemo(() => (unitId ? previewProblem(options, unitId) : 'No workbook is open.'), [options, unitId])

  // How many forecast periods, for the preview and the scenario limit.
  const shape = useMemo(() => {
    try {
      if (options.timeline.kind === 'existing') {
        const t = timelines.find((x) => x.name === draft.timeline)
        if (!t) return null
        const periods = computePeriods(t)
        return { periods, actual: periods.filter((p) => p.actual).length, periodicity: t.periodicity }
      }
      const tl = options.timeline
      const count = tl.actualPeriods + tl.forecastPeriods
      if (!Number.isInteger(count) || count < 2 || count > 240) return null
      const periods = computePeriods({ firstPeriodStart: tl.firstPeriodStart, periodicity: tl.periodicity, count, fiscalYearEndMonth: tl.fiscalYearEndMonth })
      return { periods, actual: tl.actualPeriods, periodicity: tl.periodicity }
    } catch {
      return null
    }
  }, [options, timelines, draft.timeline])
  const forecastCount = shape ? shape.periods.length - shape.actual : 0
  const scenarioCells = keyDrivers(options).length * forecastCount
  const scenarioTooMany = scenarioCells > MAX_SCENARIO_CELLS

  const preview = useMemo(() => {
    if (!shape || problem) return null
    const { periods, actual } = shape
    const first = periods[0]
    const last = periods[periods.length - 1]
    const unit = { month: 'months', quarter: 'quarters', half: 'half years', year: 'years' }[shape.periodicity]
    return `Sheets Assumptions, IS, BS, CF and Schedules over ${periods.length} ${unit} (${actual} actual to ${isoOf(periods[actual - 1].end)}, ${periods.length - actual} forecast to ${isoOf(last.end)}; FY${first.fiscalYear}–FY${last.fiscalYear}). One undo step.`
  }, [shape, problem])

  const changeFye = (fye: string) => {
    // Start the first period the day after a fiscal year end, so the years line up.
    const year = Number(draft.start.slice(0, 4)) || new Date().getFullYear() - 2
    const month = (Number(fye) % 12) + 1
    set({ fye, start: `${month === 1 ? year : year - 1}-${String(month).padStart(2, '0')}-01` })
  }
  const changePeriodicity = (periodicity: Periodicity) => {
    // Keep the same span: 2 actual years become 8 quarters.
    const scale = MONTHS_PER_PERIOD[draft.periodicity] / MONTHS_PER_PERIOD[periodicity]
    const scaled = (text: string) => {
      const n = num(text)
      return Number.isInteger(n) && n > 0 ? String(Math.max(1, Math.round(n * scale))) : text
    }
    set({ periodicity, actual: scaled(draft.actual), forecast: scaled(draft.forecast) })
  }

  const submit = async () => {
    if (problem) {
      setError(problem)
      return
    }
    if (options.scenarioDrivers && scenarioTooMany) {
      setError(`The key drivers would make ${scenarioCells} scenario inputs; a scenario set holds at most ${MAX_SCENARIO_CELLS}. Untick the scenario option or use fewer forecast periods.`)
      return
    }
    setBusy(true)
    try {
      const model = await buildThreeStatement(api, options)
      if (model.scenarioDrivers.length) {
        try {
          await registerScenarioInputs(model.scenarioDrivers, model.unitId)
        } catch (reason) {
          api.showMessage?.({ content: `The model was built, but its drivers could not be made scenario inputs: ${reason instanceof Error ? reason.message : String(reason)}`, type: 'warning' as never, duration: 8000 })
        }
      }
      host.close()
      api.showMessage?.({ content: `Built the three-statement model on ${model.sheets.assumptions.name}, ${model.sheets.is.name}, ${model.sheets.bs.name}, ${model.sheets.cf.name} and ${model.sheets.schedules.name}.`, type: 'success' as never, duration: 5000 })
    } catch (reason) {
      setError(reason instanceof Error ? reason.message : String(reason))
    } finally {
      setBusy(false)
    }
  }

  const title = 'Three-Statement Model'
  const field = (label: string, input: ReactNode, wide = false) => (
    <label className={`msb-field${wide ? ' msb-wide' : ''}`}>
      <span>{label}</span>
      {input}
    </label>
  )
  const percent = (key: keyof Draft, label: string, disabled = false) => field(`${label} (%)`, (
    <input type="number" step="any" inputMode="decimal" disabled={disabled} value={draft[key] as string} onChange={(event) => set({ [key]: event.target.value } as Partial<Draft>)} />
  ))
  const number = (key: keyof Draft, label: string, disabled = false) => field(label, (
    <input type="number" step="any" inputMode="decimal" disabled={disabled} value={draft[key] as string} onChange={(event) => set({ [key]: event.target.value } as Partial<Draft>)} />
  ))
  const check = (key: keyof Draft, label: string, disabled = false) => (
    <label className="msb-check">
      <input type="checkbox" disabled={disabled} checked={draft[key] as boolean} onChange={(event) => set({ [key]: event.target.checked } as Partial<Draft>)} />
      <span>{label}</span>
    </label>
  )

  return (
    <div className="msb-overlay" role="presentation" onMouseDown={(event) => event.target === event.currentTarget && host.close()}>
      <div className="msb-dialog" role="dialog" aria-modal="true" aria-labelledby="msb-title">
        <div className="msb-head">
          <h2 id="msb-title">{title}</h2>
          <button type="button" className="msb-close" aria-label="Close" onClick={() => host.close()}>×</button>
        </div>
        <form className="msb-body" aria-label={title} onSubmit={(event) => { event.preventDefault(); void submit() }}>
          <fieldset className="msb-group">
            <legend>Company</legend>
            {field('Company name', <input ref={first} type="text" maxLength={80} value={draft.companyName} onChange={(event) => set({ companyName: event.target.value })} />)}
            {field('Currency', <input type="text" maxLength={3} value={draft.currency} onChange={(event) => set({ currency: event.target.value })} />)}
            {field('Units', (
              <select value={draft.units} onChange={(event) => set({ units: event.target.value as Draft['units'] })}>
                <option value="thousands">Thousands (000)</option>
                <option value="millions">Millions (m)</option>
              </select>
            ))}
          </fieldset>

          <fieldset className="msb-group">
            <legend>Timeline</legend>
            {field('Timeline', (
              <select value={draft.timeline} onChange={(event) => set({ timeline: event.target.value })}>
                <option value="">New timeline on the Assumptions sheet</option>
                {timelines.map((t) => <option key={t.id} value={t.name}>{`Existing: ${t.name}`}</option>)}
              </select>
            ), true)}
            {!draft.timeline && (<>
              {field('First period starts', <input type="date" value={draft.start} onChange={(event) => set({ start: event.target.value })} />)}
              {field('Period length', (
                <select value={draft.periodicity} onChange={(event) => changePeriodicity(event.target.value as Periodicity)}>
                  {PERIODICITIES.map((p) => <option key={p} value={p}>{PERIODICITY_LABEL[p]}</option>)}
                </select>
              ))}
              {field('Fiscal year ends', (
                <select value={draft.fye} onChange={(event) => changeFye(event.target.value)}>
                  {MONTH_NAMES.map((month, i) => <option key={month} value={String(i + 1)}>{month}</option>)}
                </select>
              ))}
              {number('actual', 'Actual periods')}
              {number('forecast', 'Forecast periods')}
            </>)}
          </fieldset>

          <fieldset className="msb-group">
            <legend>Revenue and costs</legend>
            {field('Revenue build', (
              <select value={draft.revenueMethod} onChange={(event) => set({ revenueMethod: event.target.value as Draft['revenueMethod'] })}>
                <option value="growth">Single growth rate</option>
                <option value="price-volume">Price × volume</option>
              </select>
            ))}
            {draft.revenueMethod === 'growth' ? percent('growth', 'Revenue growth a year') : (<>
              {percent('volumeGrowth', 'Volume growth a year')}
              {percent('priceGrowth', 'Price growth a year')}
            </>)}
            {percent('cogs', 'Cost of goods sold, of revenue')}
            {check('sgaInclude', 'SG&A')}
            {field('SG&A method', (
              <select disabled={!draft.sgaInclude} value={draft.sgaMethod} onChange={(event) => set({ sgaMethod: event.target.value as Draft['sgaMethod'] })}>
                <option value="percent">% of revenue</option>
                <option value="growth">Growth a year</option>
              </select>
            ))}
            {percent('sga', 'SG&A', !draft.sgaInclude)}
            {check('rndInclude', 'R&D')}
            {field('R&D method', (
              <select disabled={!draft.rndInclude} value={draft.rndMethod} onChange={(event) => set({ rndMethod: event.target.value as Draft['rndMethod'] })}>
                <option value="percent">% of revenue</option>
                <option value="growth">Growth a year</option>
              </select>
            ))}
            {percent('rnd', 'R&D', !draft.rndInclude)}
          </fieldset>

          <fieldset className="msb-group">
            <legend>PP&amp;E and working capital</legend>
            {percent('capex', 'Capex, of revenue')}
            {field('Depreciation', (
              <select value={draft.depMethod} onChange={(event) => set({ depMethod: event.target.value as Draft['depMethod'] })}>
                <option value="percent-opening">% of opening PP&amp;E a year</option>
                <option value="straight-line">Straight line over a useful life</option>
              </select>
            ))}
            {draft.depMethod === 'percent-opening' ? percent('depRate', 'Depreciation rate a year') : number('depYears', 'Useful life (years)')}
            {number('dso', 'Receivable days (DSO)')}
            {number('dio', 'Inventory days (DIO)')}
            {number('dpo', 'Payable days (DPO)')}
          </fieldset>

          <fieldset className="msb-group">
            <legend>Debt, tax and equity</legend>
            {check('debtInclude', 'Term loan')}
            {number('debtOpening', 'Debt at the last actual period (example figures)', !draft.debtInclude || !draft.examples)}
            {number('repayment', 'Repayment a year', !draft.debtInclude)}
            {percent('rate', 'Interest rate a year', !draft.debtInclude)}
            {field('Interest on', (
              <select disabled={!draft.debtInclude} value={draft.basis} onChange={(event) => set({ basis: event.target.value as Draft['basis'] })}>
                <option value="opening">Opening balance</option>
                <option value="average">Average balance</option>
              </select>
            ))}
            {percent('tax', 'Tax rate')}
            {percent('payout', 'Dividend payout, of net income')}
            <p className="msb-muted msb-wide">Interest on the average balance is circular in models where debt depends on cash (a revolver or cash sweep). Here repayments are scheduled, so it is not, but it is off by default. Share issuance starts at none: a row of blue zeros on Assumptions.</p>
          </fieldset>

          <fieldset className="msb-group">
            <legend>Options</legend>
            {check('examples', 'Fill the actual periods with example figures that balance (replace them with your historicals)')}
            {check('scenarios', scenarioTooMany && forecastCount
              ? `Register the key drivers as scenario inputs (needs ${scenarioCells} inputs; at most ${MAX_SCENARIO_CELLS})`
              : `Register the key drivers as scenario inputs (${scenarioCells || '–'} forecast cells, a second undo step)`, scenarioTooMany)}
          </fieldset>

          <p className="msb-preview msb-wide" aria-live="polite">{preview ?? problem ?? ''}</p>
          {error && <p className="msb-error msb-wide" role="alert">{error}</p>}
          <button type="submit" hidden aria-hidden="true" tabIndex={-1} />
        </form>
        <div className="msb-foot">
          <button type="button" onClick={() => host.close()}>Cancel</button>
          <button type="button" className="msb-primary" disabled={busy || !!problem} onClick={() => void submit()}>{busy ? 'Building…' : 'Build'}</button>
        </div>
      </div>
    </div>
  )
}
