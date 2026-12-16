/**
 * Finance › Build Model › Schedules › Depreciation… / Leases… / Deferred Revenue… / Cap Table…
 * (a lazy chunk inside the model-builder host). Each builds its block as ONE undo step
 * (../depreciation.ts, ../leases.ts, ../deferred-revenue.ts, ../cap-table.ts), optionally linked
 * into a three-statement model.
 */
import type { FUniver } from '@univerjs/presets'
import { useMemo, useState } from 'react'
import { Field, num, pct, rate } from '../../blocks/ui/form'
import type { BlockDialogHost } from '../../blocks/ui/DebtDialog'
import { buildCapTable, type CapTableOptions, defaultCapTableOptions, previewCapTable } from '../cap-table'
import { findModelTargets, type Schedule, type SchedulePreview } from '../common'
import { buildDeferredRevenue, defaultDeferredRevenueOptions, type DeferredRevenueOptions, previewDeferredRevenue } from '../deferred-revenue'
import {
  buildDepreciation, CONVENTION_LABEL, defaultDepreciationOptions, type DepreciationConvention, type DepreciationMethod, type DepreciationOptions, METHOD_LABEL, previewDepreciation,
} from '../depreciation'
import { buildLease, defaultLeaseOptions, type LeaseOptions, type LeaseStandard, previewLease, STANDARD_LABEL } from '../leases'
import { describePreview, DialogFrame, initialSite, message, type Row, type SiteDraft, SiteFields, siteOptions, TableEditor } from './parts'

function useModels(api: FUniver) {
  return useMemo(() => {
    const unitId = api.getActiveWorkbook()?.getId()
    try {
      return unitId ? findModelTargets(api, unitId) : []
    } catch {
      return []
    }
  }, [api])
}

const firstSheet = (api: FUniver) => api.getActiveWorkbook()?.getSheets()[0]?.getSheetId() ?? ''

/** Preview and Build for a schedule's options. */
function useBuild<O>(host: BlockDialogHost, options: O | null, cellProblem: string | null, preview: (api: FUniver, o: O) => SchedulePreview, build: (api: FUniver, o: O) => Promise<Schedule>, what: string, unit = 'periods') {
  const { api } = host
  const [error, setError] = useState<string | null>(null)
  const [busy, setBusy] = useState(false)
  const shown = useMemo(() => {
    if (!options) return { text: null, problem: 'No workbook is open.' }
    if (cellProblem) return { text: null, problem: cellProblem }
    try {
      const p = preview(api, options)
      if (p.overwrites) return { text: null, problem: `The block would write over ${p.overwrites} cell${p.overwrites === 1 ? '' : 's'} on ${p.sheetName}: choose another cell or a new sheet.` }
      return { text: describePreview(p, unit), problem: null }
    } catch (reason) {
      return { text: null, problem: message(reason) }
    }
  }, [api, options, cellProblem, preview, unit])
  const submit = async () => {
    if (shown.problem || !options) {
      setError(shown.problem ?? 'No workbook is open.')
      return
    }
    setBusy(true)
    try {
      const built = await build(api, options)
      host.close()
      api.showMessage?.({ content: `Built the ${what} on ${built.sheet.name}${built.linkedCells ? ` and linked it into the model (${built.linkedCells} cells)` : ''}.`, type: 'success' as never, duration: 5000 })
    } catch (reason) {
      setError(message(reason))
    } finally {
      setBusy(false)
    }
  }
  return { preview: shown.text, problem: shown.problem, error, busy, submit: () => void submit(), clearError: () => setError(null) }
}

const LINK_HELP = {
  depreciation: 'The model’s capex and depreciation in its forecast periods read this schedule (register the existing PP&E as assets so it keeps depreciating). The schedule uses the model’s timeline.',
  lease: 'The ROU asset goes into the model’s capex and depreciation, the liability into its drawdowns, repayments and interest (forecast periods). Needs the model’s term loan rows.',
  revenue: 'The model’s revenue in its forecast periods reads the recognised revenue.',
  cap: 'The model’s share issuance in its forecast periods takes the rounds’ investments and the SAFE/note cash.',
}

// ------------------------------------------------------------------ depreciation

const METHODS = Object.entries(METHOD_LABEL) as Array<[DepreciationMethod, string]>
const CONVENTIONS = Object.entries(CONVENTION_LABEL) as Array<[DepreciationConvention, string]>

export function DepreciationDialog({ host }: { host: BlockDialogHost }) {
  const { api } = host
  const models = useModels(api)
  const base = useMemo(() => defaultDepreciationOptions(), [])
  const [site, setSite] = useState<SiteDraft>(() => initialSite(base.timeline, firstSheet(api)))
  const [convention, setConvention] = useState<DepreciationConvention>(base.convention)
  const [assets, setAssets] = useState<Row[]>(() => base.assets.map((a) => ({ name: a.name, cost: String(a.cost), inService: a.inService, life: String(a.life), salvage: String(a.salvage), method: a.method, factor: String(a.factor ?? 1.5), convention: '' })))
  const unitId = api.getActiveWorkbook()?.getId()
  const s = siteOptions(site, models)
  const options = useMemo((): DepreciationOptions | null => (unitId ? {
    unitId, timeline: s.timeline, placement: s.placement, link: s.link, convention,
    assets: assets.map((a) => ({ name: a.name, cost: num(a.cost), inService: a.inService, life: num(a.life), salvage: num(a.salvage), method: a.method as DepreciationMethod, factor: num(a.factor), ...(a.convention ? { convention: a.convention as DepreciationConvention } : {}) })),
  } : null), [unitId, site, convention, assets, models]) // eslint-disable-line react-hooks/exhaustive-deps
  const b = useBuild(host, options, s.cellProblem, previewDepreciation, buildDepreciation, 'depreciation schedule')
  const set = (patch: Partial<SiteDraft>) => { b.clearError(); setSite((d) => ({ ...d, ...patch })) }
  return (
    <DialogFrame host={host} id="dep" title="Depreciation Schedule" preview={b.preview} problem={b.problem} error={b.error} busy={b.busy} onSubmit={b.submit}>
      <SiteFields host={host} draft={site} set={set} models={models} newSheetName="Depreciation" countHelp="Periods of the schedule (2 to 240)." linkHelp={LINK_HELP.depreciation} />
      <fieldset className="msb-group">
        <legend>Convention</legend>
        <Field label="Depreciation starts" help="Full period: from the start of the period it goes into service in. Mid-period: from the middle of that period. Half-year: from the middle of its fiscal year.">
          <select value={convention} onChange={(event) => { b.clearError(); setConvention(event.target.value as DepreciationConvention) }}>
            {CONVENTIONS.map(([value, text]) => <option key={value} value={value}>{text}</option>)}
          </select>
        </Field>
      </fieldset>
      <TableEditor
        caption="Asset register" item="Asset" rows={assets} max={40}
        onChange={(rows) => { b.clearError(); setAssets(rows) }}
        make={(i) => ({ name: `Asset ${i + 1}`, cost: '100', inService: new Date().toISOString().slice(0, 10), life: '5', salvage: '0', method: 'SL', factor: '1.5', convention: '' })}
        columns={[
          { key: 'name', label: 'Name', kind: 'text' }, { key: 'cost', label: 'Cost' }, { key: 'inService', label: 'In service', kind: 'date' }, { key: 'life', label: 'Life (years)' },
          { key: 'salvage', label: 'Salvage' }, { key: 'method', label: 'Method', kind: 'select', options: METHODS }, { key: 'factor', label: 'DB factor' },
          { key: 'convention', label: 'Convention', kind: 'select', options: [['', 'As above'], ...CONVENTIONS] },
        ]}
      />
    </DialogFrame>
  )
}

// ------------------------------------------------------------------ leases

export function LeaseDialog({ host }: { host: BlockDialogHost }) {
  const { api } = host
  const models = useModels(api)
  const base = useMemo(() => defaultLeaseOptions(), [])
  const [site, setSite] = useState<SiteDraft>(() => initialSite(base.timeline, firstSheet(api)))
  const [d, setD] = useState({
    name: base.name, standard: base.standard as LeaseStandard, commencement: String(base.commencement), term: String(base.term), payment: String(base.payment),
    escalation: pct(base.escalation), timing: base.timing, rate: pct(base.rate), idc: String(base.initialDirectCosts), incentives: String(base.incentives),
  })
  const unitId = api.getActiveWorkbook()?.getId()
  const s = siteOptions(site, models)
  const options = useMemo((): LeaseOptions | null => (unitId ? {
    unitId, timeline: s.timeline, placement: s.placement, link: s.link, name: d.name, standard: d.standard, commencement: num(d.commencement), term: num(d.term),
    payment: num(d.payment), escalation: rate(d.escalation), timing: d.timing, rate: rate(d.rate), initialDirectCosts: num(d.idc), incentives: num(d.incentives),
  } : null), [unitId, site, d, models]) // eslint-disable-line react-hooks/exhaustive-deps
  const b = useBuild(host, options, s.cellProblem, previewLease, buildLease, 'lease schedule')
  const set = (patch: Partial<SiteDraft>) => { b.clearError(); setSite((x) => ({ ...x, ...patch })) }
  const put = (patch: Partial<typeof d>) => { b.clearError(); setD((x) => ({ ...x, ...patch })) }
  const input = (key: keyof typeof d, type: 'number' | 'text' = 'number') => (
    <input type={type} step="any" inputMode={type === 'number' ? 'decimal' : undefined} value={d[key]} onChange={(event) => put({ [key]: event.target.value } as Partial<typeof d>)} />
  )
  return (
    <DialogFrame host={host} id="lease" title="Lease Schedule" preview={b.preview} problem={b.problem} error={b.error} busy={b.busy} onSubmit={b.submit}>
      <SiteFields host={host} draft={site} set={set} models={models} newSheetName="Leases" countHelp="Periods of the schedule; the lease must end inside them." linkHelp={LINK_HELP.lease} />
      <fieldset className="msb-group">
        <legend>Lease</legend>
        <Field label="Name">{input('name', 'text')}</Field>
        <Field label="Standard" help="IFRS 16 and ASC 842 finance leases: interest plus straight-line amortisation. ASC 842 operating: one straight-line cost.">
          <select value={d.standard} onChange={(event) => put({ standard: event.target.value as LeaseStandard })}>
            {(Object.entries(STANDARD_LABEL) as Array<[LeaseStandard, string]>).map(([value, text]) => <option key={value} value={value}>{text}</option>)}
          </select>
        </Field>
        <Field label="Starts in period" help="Period number, 1 = the first.">{input('commencement')}</Field>
        <Field label="Term (periods)">{input('term')}</Field>
        <Field label="Payment per period">{input('payment')}</Field>
        <Field label="Escalation a year (%)" help="Payments rise by this every 12 months; edit the payment row later for anything else.">{input('escalation')}</Field>
        <Field label="Payments">
          <select value={d.timing} onChange={(event) => put({ timing: event.target.value as 'advance' | 'arrears' })}>
            <option value="advance">In advance (start of each period)</option>
            <option value="arrears">In arrears (end of each period)</option>
          </select>
        </Field>
        <Field label="Discount rate a year (%)" help="The rate implicit in the lease, or your incremental borrowing rate.">{input('rate')}</Field>
        <Field label="Initial direct costs">{input('idc')}</Field>
        <Field label="Incentives received">{input('incentives')}</Field>
      </fieldset>
    </DialogFrame>
  )
}

// ------------------------------------------------------------------ deferred revenue

export function DeferredRevenueDialog({ host }: { host: BlockDialogHost }) {
  const { api } = host
  const models = useModels(api)
  const base = useMemo(() => defaultDeferredRevenueOptions(), [])
  const [site, setSite] = useState<SiteDraft>(() => initialSite(base.timeline, firstSheet(api)))
  const [contracts, setContracts] = useState<Row[]>(() => base.contracts.map((c) => ({ name: c.name, amount: String(c.amount), billingDate: c.billingDate, serviceStart: c.serviceStart, serviceEnd: c.serviceEnd, recognition: c.recognition })))
  const unitId = api.getActiveWorkbook()?.getId()
  const s = siteOptions(site, models)
  const options = useMemo((): DeferredRevenueOptions | null => (unitId ? {
    unitId, timeline: s.timeline, placement: s.placement, link: s.link,
    contracts: contracts.map((c) => ({ name: c.name, amount: num(c.amount), billingDate: c.billingDate, serviceStart: c.serviceStart, serviceEnd: c.serviceEnd, recognition: c.recognition as 'daily' | 'monthly' })),
  } : null), [unitId, site, contracts, models]) // eslint-disable-line react-hooks/exhaustive-deps
  const b = useBuild(host, options, s.cellProblem, previewDeferredRevenue, buildDeferredRevenue, 'deferred revenue schedule')
  const set = (patch: Partial<SiteDraft>) => { b.clearError(); setSite((x) => ({ ...x, ...patch })) }
  return (
    <DialogFrame host={host} id="defrev" title="Deferred Revenue Schedule" preview={b.preview} problem={b.problem} error={b.error} busy={b.busy} onSubmit={b.submit}>
      <SiteFields host={host} draft={site} set={set} models={models} newSheetName="Deferred revenue" countHelp="Periods of the schedule (2 to 240)." linkHelp={LINK_HELP.revenue} />
      <TableEditor
        caption="Contracts" item="Contract" rows={contracts} max={60}
        onChange={(rows) => { b.clearError(); setContracts(rows) }}
        make={(i) => ({ name: `Contract ${i + 1}`, amount: '1200', billingDate: new Date().toISOString().slice(0, 10), serviceStart: new Date().toISOString().slice(0, 10), serviceEnd: new Date(Date.now() + 364 * 864e5).toISOString().slice(0, 10), recognition: 'monthly' })}
        columns={[
          { key: 'name', label: 'Name', kind: 'text' }, { key: 'amount', label: 'Billed' }, { key: 'billingDate', label: 'Billing date', kind: 'date' },
          { key: 'serviceStart', label: 'Service starts', kind: 'date' }, { key: 'serviceEnd', label: 'Service ends', kind: 'date' },
          { key: 'recognition', label: 'Recognition', kind: 'select', options: [['monthly', 'Monthly'], ['daily', 'Daily']] },
        ]}
      />
    </DialogFrame>
  )
}

// ------------------------------------------------------------------ cap table

export function CapTableDialog({ host }: { host: BlockDialogHost }) {
  const { api } = host
  const models = useModels(api)
  const base = useMemo(() => defaultCapTableOptions(), [])
  const [site, setSite] = useState<SiteDraft>(() => initialSite({ kind: 'new', firstPeriodStart: '', periodicity: 'year', count: 2, fiscalYearEndMonth: 12 }, firstSheet(api)))
  const [founders, setFounders] = useState<Row[]>(() => base.founders.map((f) => ({ name: f.name, shares: String(f.shares) })))
  const [rounds, setRounds] = useState<Row[]>(() => base.rounds.map((r) => ({ name: r.name, date: r.date, preMoney: String(r.preMoney), investment: String(r.investment), poolTarget: pct(r.poolTarget), poolTiming: r.poolTiming })))
  const [notes, setNotes] = useState<Row[]>(() => base.notes.map((n) => ({ name: n.name, kind: n.kind, amount: String(n.amount), cap: String(n.cap), discount: pct(n.discount), interestRate: pct(n.interestRate), issueDate: n.issueDate, round: String(n.round) })))
  const [pool, setPool] = useState(String(base.pool))
  const [exit, setExit] = useState(String(base.exitValue))
  const unitId = api.getActiveWorkbook()?.getId()
  const s = siteOptions(site, models)
  const options = useMemo((): CapTableOptions | null => (unitId ? {
    unitId, placement: s.placement, link: s.link, pool: num(pool), exitValue: num(exit),
    founders: founders.map((f) => ({ name: f.name, shares: num(f.shares) })),
    rounds: rounds.map((r) => ({ name: r.name, date: r.date, preMoney: num(r.preMoney), investment: num(r.investment), poolTarget: rate(r.poolTarget), poolTiming: r.poolTiming as 'pre' | 'post' })),
    notes: notes.map((n) => ({ name: n.name, kind: n.kind as 'safe' | 'note', amount: num(n.amount), cap: num(n.cap), discount: rate(n.discount), interestRate: rate(n.interestRate), issueDate: n.issueDate, round: num(n.round) })),
  } : null), [unitId, site, founders, rounds, notes, pool, exit, models]) // eslint-disable-line react-hooks/exhaustive-deps
  const b = useBuild(host, options, s.cellProblem, previewCapTable, buildCapTable, 'cap table', 'rounds and founding')
  const clear = <T,>(fn: (v: T) => void) => (v: T) => { b.clearError(); fn(v) }
  const roundOptions = rounds.map((r, i) => [String(i), r.name || `Round ${i + 1}`] as const)
  return (
    <DialogFrame host={host} id="cap" title="Cap Table" preview={b.preview} problem={b.problem} error={b.error} busy={b.busy} onSubmit={b.submit}>
      <SiteFields host={host} draft={site} set={(patch) => { b.clearError(); setSite((x) => ({ ...x, ...patch })) }} models={models} newSheetName="Cap Table" countHelp="" linkHelp={LINK_HELP.cap} timeline={false} />
      <TableEditor caption="Founders (common shares)" item="Founder" rows={founders} max={10} onChange={clear(setFounders)} make={(i) => ({ name: `Founder ${String.fromCharCode(65 + i)}`, shares: '1000000' })} columns={[{ key: 'name', label: 'Name', kind: 'text' }, { key: 'shares', label: 'Shares' }]} />
      <fieldset className="msb-group">
        <legend>Option pool and exit</legend>
        <Field label="Option pool at founding (shares)"><input type="number" step="any" inputMode="decimal" value={pool} onChange={(event) => clear(setPool)(event.target.value)} /></Field>
        <Field label="Exit equity value" help="For the waterfall: 1x non-participating preferred against common.">
          <input type="number" step="any" inputMode="decimal" value={exit} onChange={(event) => clear(setExit)(event.target.value)} />
        </Field>
      </fieldset>
      <TableEditor
        caption="Rounds" item="Round" rows={rounds} max={5} onChange={clear(setRounds)}
        make={(i) => ({ name: `Series ${String.fromCharCode(64 + i)}`, date: new Date().toISOString().slice(0, 10), preMoney: '50000000', investment: '10000000', poolTarget: '0', poolTiming: 'pre' })}
        columns={[
          { key: 'name', label: 'Name', kind: 'text' }, { key: 'date', label: 'Date', kind: 'date' }, { key: 'preMoney', label: 'Pre-money' }, { key: 'investment', label: 'Investment' },
          { key: 'poolTarget', label: 'Pool target (%)' }, { key: 'poolTiming', label: 'Pool top-up', kind: 'select', options: [['pre', 'Before the money'], ['post', 'After the money']] },
        ]}
      />
      <TableEditor
        caption="SAFEs and convertible notes" item="Note" rows={notes} min={0} max={8} onChange={clear(setNotes)}
        make={(i) => ({ name: `SAFE ${i + 1}`, kind: 'safe', amount: '250000', cap: '0', discount: '20', interestRate: '0', issueDate: new Date().toISOString().slice(0, 10), round: '0' })}
        columns={[
          { key: 'name', label: 'Name', kind: 'text' }, { key: 'kind', label: 'Kind', kind: 'select', options: [['safe', 'SAFE'], ['note', 'Note']] }, { key: 'amount', label: 'Amount' },
          { key: 'cap', label: 'Cap (0 = none)' }, { key: 'discount', label: 'Discount (%)' }, { key: 'interestRate', label: 'Interest (%)' }, { key: 'issueDate', label: 'Issued', kind: 'date' },
          { key: 'round', label: 'Converts at', kind: 'select', options: roundOptions },
        ]}
      />
    </DialogFrame>
  )
}
