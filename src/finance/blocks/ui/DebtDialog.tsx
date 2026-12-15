/**
 * Finance › Build Model › Debt Schedule… (lazy, inside the model-builder host). Text from the
 * workbook (sheet, timeline and model names) is rendered as text. Building is one undo step
 * (../debt.ts); registering scenario inputs, when ticked, is a second one.
 */
import type { FUniver } from '@univerjs/presets'
import { useEffect, useMemo, useRef, useState } from 'react'
import { useEscapeToClose } from '../../../app/use-escape'
import { parseCell } from '../../../io/a1'
import { registerScenarioInputs } from '../../scenarios'
import { getTimeline, listTimelines } from '../../timeline/api'
import { columnLabel } from '../../../audit/formula/parse'
import { buildDebtSchedule, type DebtOptions, defaultDebtOptions, previewDebt, type TrancheOptions } from '../debt'
import { findModels, type ModelLink, modelOpeningDebt } from '../link'
import { Check, Field, list, num, pct, type PlacementDraft, PlacementFields, rate, type TimelineDraft, TimelineFields } from './form'

export interface BlockDialogHost {
  api: FUniver
  close(): void
}

type TrancheType = 'amortising' | 'fixed' | 'bullet' | 'revolver'

interface TrancheDraft {
  key: number
  name: string
  type: TrancheType
  opening: string
  rateKind: 'fixed' | 'base'
  rate: string
  margin: string
  basis: 'opening' | 'average'
  pik: string
  fee: string
  feeYears: string
  sweep: string
  amort: string
  maturity: string
  limit: string
  drawAmount: string
  drawPeriod: string
}

interface Draft extends TimelineDraft, PlacementDraft {
  link: string // '' = standalone, else index into the models found
  minCash: string
  openingCash: string
  baseRate: string
  cashFlow: string
  ebitda: string
  scenarios: boolean
  tranches: TrancheDraft[]
}

let keys = 0

function trancheDraft(t: TrancheOptions): TrancheDraft {
  const type: TrancheType = t.kind === 'term' ? (t.amortisation?.method === 'amount' ? 'fixed' : 'amortising') : t.kind
  return {
    key: ++keys,
    name: t.name,
    type,
    opening: String(t.opening),
    rateKind: t.rate.kind,
    rate: t.rate.kind === 'fixed' ? pct(t.rate.value) : '8',
    margin: t.rate.kind === 'base' ? pct(t.rate.margin) : '3',
    basis: t.basis,
    pik: pct(t.pikRate ?? 0),
    fee: pct(t.fee?.percent ?? 0),
    feeYears: String(t.fee?.years ?? 5),
    sweep: pct(t.sweepPercent ?? 0),
    amort: t.amortisation ? (t.amortisation.method === 'percent' ? pct(t.amortisation.value) : String(t.amortisation.value)) : '10',
    maturity: String(t.maturityPeriod ?? 5),
    limit: String(t.limit ?? 300),
    drawAmount: String(t.drawAmount ?? 0),
    drawPeriod: String(t.drawPeriod ?? 1),
  }
}

function trancheOf(d: TrancheDraft): TrancheOptions {
  const kind = d.type === 'amortising' || d.type === 'fixed' ? 'term' : d.type
  const t: TrancheOptions = {
    name: d.name,
    kind,
    opening: num(d.opening),
    rate: d.rateKind === 'fixed' ? { kind: 'fixed', value: rate(d.rate) } : { kind: 'base', margin: rate(d.margin) },
    basis: d.basis,
  }
  if (kind !== 'revolver' && rate(d.pik) > 0) t.pikRate = rate(d.pik)
  if (rate(d.fee) > 0) t.fee = { percent: rate(d.fee), years: num(d.feeYears) }
  if (kind === 'term') t.amortisation = d.type === 'amortising' ? { method: 'percent', value: rate(d.amort) } : { method: 'amount', value: num(d.amort) }
  if (kind === 'bullet') t.maturityPeriod = num(d.maturity)
  if (kind === 'revolver') t.limit = num(d.limit)
  if (kind !== 'revolver') {
    if (rate(d.sweep) > 0) t.sweepPercent = rate(d.sweep)
    if (num(d.drawAmount) > 0) {
      t.drawAmount = num(d.drawAmount)
      t.drawPeriod = num(d.drawPeriod)
    }
  }
  return t
}

function initialDraft(): Draft {
  const o = defaultDebtOptions()
  const t = o.timeline.kind === 'new' ? o.timeline : null
  return {
    link: '', timeline: '', start: t?.firstPeriodStart ?? '', periodicity: t?.periodicity ?? 'year', fye: String(t?.fiscalYearEndMonth ?? 12), count: String(t?.count ?? 5),
    where: 'new', sheetId: '', cell: 'A1',
    minCash: String(o.minimumCash), openingCash: String(o.openingCash ?? 0),
    baseRate: pct(o.baseRate?.[0] ?? 0.04), cashFlow: (o.cashFlow ?? []).join(', '), ebitda: (o.ebitda ?? []).join(', '),
    scenarios: false,
    tranches: o.tranches.map(trancheDraft),
  }
}

/** Tranches for a model: its debt as an amortising term loan, plus a revolver. */
function linkedTranches(opening: number): TrancheDraft[] {
  return [
    trancheDraft({ name: 'Term loan', kind: 'term', opening, amortisation: { method: 'percent', value: 0.1 }, rate: { kind: 'fixed', value: 0.06 }, basis: 'opening', sweepPercent: 0.25 }),
    trancheDraft({ name: 'Revolver', kind: 'revolver', opening: 0, limit: 300, rate: { kind: 'base', margin: 0.025 }, basis: 'opening' }),
  ]
}

export function DebtDialog({ host }: { host: BlockDialogHost }) {
  const { api } = host
  useEscapeToClose(() => host.close())
  const unitId = api.getActiveWorkbook()?.getId() ?? ''
  const timelines = unitId ? listTimelines(unitId) : []
  const sheets = useMemo(() => (api.getActiveWorkbook()?.getSheets() ?? []).map((s) => ({ id: s.getSheetId(), name: s.getSheetName() })), [api])
  const models = useMemo<ModelLink[]>(() => {
    try {
      return unitId ? findModels(api, unitId) : []
    } catch {
      return []
    }
  }, [api, unitId])
  const [draft, setDraft] = useState<Draft>(() => ({ ...initialDraft(), sheetId: sheets[0]?.id ?? '' }))
  const [error, setError] = useState<string | null>(null)
  const [busy, setBusy] = useState(false)
  const first = useRef<HTMLSelectElement>(null)
  useEffect(() => first.current?.focus(), [])
  const set = (patch: Partial<Draft>) => {
    setError(null)
    setDraft((current) => ({ ...current, ...patch }))
  }
  const setTranche = (key: number, patch: Partial<TrancheDraft>) => set({ tranches: draft.tranches.map((t) => (t.key === key ? { ...t, ...patch } : t)) })
  const link = draft.link === '' ? null : models[Number(draft.link)] ?? null

  const chooseLink = (value: string) => {
    const chosen = value === '' ? null : models[Number(value)] ?? null
    if (!chosen) {
      set({ link: '', tranches: initialDraft().tranches })
      return
    }
    const tl = getTimeline(unitId, chosen.timelineName)
    const lastActual = tl?.actualColumns.length ? tl.actualColumns[tl.actualColumns.length - 1] : null
    set({ link: value, tranches: linkedTranches(modelOpeningDebt(api, unitId, chosen, lastActual)), minCash: '100' })
  }

  const options = useMemo((): DebtOptions | null => {
    if (!unitId) return null
    const at = draft.where === 'at' ? parseCell(draft.cell) : null
    return {
      unitId,
      timeline: draft.timeline
        ? { kind: 'existing', name: draft.timeline }
        : { kind: 'new', firstPeriodStart: draft.start, periodicity: draft.periodicity, count: num(draft.count), fiscalYearEndMonth: Number(draft.fye) },
      placement: draft.where === 'new' ? { kind: 'new-sheet' } : { kind: 'at', sheetId: draft.sheetId, row: at?.row ?? -1, column: at?.column ?? 0 },
      link,
      tranches: draft.tranches.map(trancheOf),
      baseRate: [rate(draft.baseRate)],
      minimumCash: num(draft.minCash),
      openingCash: num(draft.openingCash),
      cashFlow: list(draft.cashFlow),
      ebitda: draft.ebitda.trim() ? list(draft.ebitda) : null,
      scenarioInputs: draft.scenarios,
    }
  }, [draft, unitId, link])

  const { preview, problem } = useMemo(() => {
    if (!options) return { preview: null, problem: 'No workbook is open.' }
    if (draft.where === 'at' && !parseCell(draft.cell)) return { preview: null, problem: 'Enter the top-left cell, such as A40.' }
    try {
      const p = previewDebt(api, options)
      if (p.overwrites) return { preview: null, problem: `The block would write over ${p.overwrites} cell${p.overwrites === 1 ? '' : 's'} on ${p.sheetName}: choose another cell or a new sheet.` }
      const where = `${p.isNewSheet ? 'New sheet' : 'Sheet'} ${p.sheetName}, ${columnLabel(p.firstColumn)}${p.firstRow + 1}:${columnLabel(p.lastColumn)}${p.lastRow + 1}`
      const average = options.tranches.some((t) => t.basis === 'average')
      return {
        preview: `${where} (${p.lastRow - p.firstRow + 1} rows), ${p.periods} periods, ${options.tranches.length} tranche${options.tranches.length === 1 ? '' : 's'}${link ? `, linked into ${link.title}` : ''}. One undo step.${average && !p.breaker ? ' No CircBreaker name yet: average-balance tranches accrue on the opening balance.' : ''}`,
        problem: null,
      }
    } catch (reason) {
      return { preview: null, problem: reason instanceof Error ? reason.message : String(reason) }
    }
  }, [api, options, draft.where, draft.cell, link])

  const submit = async () => {
    if (problem || !options) {
      setError(problem ?? 'No workbook is open.')
      return
    }
    setBusy(true)
    try {
      const built = await buildDebtSchedule(api, options)
      if (built.scenarioInputs.length) {
        try {
          await registerScenarioInputs(built.scenarioInputs, built.unitId)
        } catch (reason) {
          api.showMessage?.({ content: `The schedule was built, but its inputs could not be made scenario inputs: ${reason instanceof Error ? reason.message : String(reason)}`, type: 'warning' as never, duration: 8000 })
        }
      }
      host.close()
      api.showMessage?.({ content: `Built the debt schedule on ${built.sheet.name}${built.linked ? ', linked into the model' : ''}.`, type: 'success' as never, duration: 5000 })
    } catch (reason) {
      setError(reason instanceof Error ? reason.message : String(reason))
    } finally {
      setBusy(false)
    }
  }

  const input = (value: string, onChange: (v: string) => void, type: 'number' | 'text' = 'number', disabled = false) => (
    <input type={type} step="any" inputMode={type === 'number' ? 'decimal' : undefined} disabled={disabled} value={value} onChange={(event) => onChange(event.target.value)} />
  )
  const floating = draft.tranches.some((t) => t.rateKind === 'base')
  const title = 'Debt Schedule'

  return (
    <div className="msb-overlay" role="presentation" onMouseDown={(event) => event.target === event.currentTarget && host.close()}>
      <div className="msb-dialog" role="dialog" aria-modal="true" aria-labelledby="dsb-title">
        <div className="msb-head">
          <h2 id="dsb-title">{title}</h2>
          <button type="button" className="msb-close" aria-label="Close" onClick={() => host.close()}>×</button>
        </div>
        <form className="msb-body" aria-label={title} onSubmit={(event) => { event.preventDefault(); void submit() }}>
          <fieldset className="msb-group">
            <legend>Model</legend>
            <Field label="Link into" wide help="Standalone: you type the cash flow available for debt service. Linked: the schedule replaces the model’s term loan (interest to the income statement, draws and repayments to the cash flow, closing debt to the balance sheet) and reads its cash flow.">
              <select ref={first} value={draft.link} onChange={(event) => chooseLink(event.target.value)}>
                <option value="">Standalone schedule</option>
                {models.map((m, i) => <option key={m.title} value={String(i)} disabled={m.linked}>{`${m.title}${m.linked ? ' — already linked' : ''}`}</option>)}
              </select>
            </Field>
          </fieldset>
          {!link && <TimelineFields draft={draft} set={set} timelines={timelines} newLabel="New timeline on the block’s sheet" countHelp="How many periods to schedule (2 to 240)." />}
          <PlacementFields draft={draft} set={set} sheets={sheets} newSheetName="Debt" />

          <fieldset className="msb-group">
            <legend>Cash</legend>
            <Field label="Minimum cash" help="The revolver draws to keep at least this much cash; the sweep only takes cash above it.">
              {input(draft.minCash, (v) => set({ minCash: v }))}
            </Field>
            {!link && (<>
              <Field label="Opening cash" help="Cash at the start of the first period.">
                {input(draft.openingCash, (v) => set({ openingCash: v }))}
              </Field>
              <Field label="Cash flow available for debt service, per period" wide help="Before interest and debt flows, comma separated; the last number repeats. Blue cells on the sheet you can change later.">
                {input(draft.cashFlow, (v) => set({ cashFlow: v }), 'text')}
              </Field>
              <Field label="EBITDA, per period (optional)" wide help="For net debt / EBITDA and interest cover. Leave empty for no ratios.">
                {input(draft.ebitda, (v) => set({ ebitda: v }), 'text')}
              </Field>
            </>)}
            {floating && (
              <Field label="Base rate a year (%)" help="Floating tranches pay this plus their margin; one blue cell per period on the sheet.">
                {input(draft.baseRate, (v) => set({ baseRate: v }))}
              </Field>
            )}
          </fieldset>

          {draft.tranches.map((t, i) => (
            <fieldset key={t.key} className="msb-group">
              <legend>{`Tranche ${i + 1}${i === 0 ? ' (most senior)' : ''}`}</legend>
              <Field label="Name" help="Becomes part of the defined names (Debt_<Name>_Rate…).">
                {input(t.name, (v) => setTranche(t.key, { name: v }), 'text')}
              </Field>
              <Field label="Type">
                <select value={t.type} onChange={(event) => setTranche(t.key, { type: event.target.value as TrancheType })}>
                  <option value="amortising">Term loan, % of the amount repaid each period</option>
                  <option value="fixed">Term loan, fixed repayment each period</option>
                  <option value="bullet">Bullet (repaid at maturity)</option>
                  <option value="revolver">Revolver</option>
                </select>
              </Field>
              <Field label="Opening balance" help={link ? 'The model’s debt at its last actual period is the starting point; the debt check shows any difference.' : undefined}>
                {input(t.opening, (v) => setTranche(t.key, { opening: v }))}
              </Field>
              <Field label="Interest">
                <select value={t.rateKind} onChange={(event) => setTranche(t.key, { rateKind: event.target.value as TrancheDraft['rateKind'] })}>
                  <option value="fixed">Fixed rate</option>
                  <option value="base">Base rate + margin</option>
                </select>
              </Field>
              {t.rateKind === 'fixed'
                ? <Field label="Interest rate a year (%)">{input(t.rate, (v) => setTranche(t.key, { rate: v }))}</Field>
                : <Field label="Margin a year (%)">{input(t.margin, (v) => setTranche(t.key, { margin: v }))}</Field>}
              <Field label="Interest on" help="Average balance uses the CircBreaker switch (circular when cash pays debt down).">
                <select value={t.basis} onChange={(event) => setTranche(t.key, { basis: event.target.value as TrancheDraft['basis'] })}>
                  <option value="opening">Opening balance</option>
                  <option value="average">Average balance</option>
                </select>
              </Field>
              {t.type === 'amortising' && <Field label="Repaid each period (% of amount)">{input(t.amort, (v) => setTranche(t.key, { amort: v }))}</Field>}
              {t.type === 'fixed' && <Field label="Repaid each period (amount)">{input(t.amort, (v) => setTranche(t.key, { amort: v }))}</Field>}
              {t.type === 'bullet' && <Field label="Matures in period" help="Calculated period number (1 = the first); later than the last period = not repaid here.">{input(t.maturity, (v) => setTranche(t.key, { maturity: v }))}</Field>}
              {t.type === 'revolver' && <Field label="Facility limit">{input(t.limit, (v) => setTranche(t.key, { limit: v }))}</Field>}
              {t.type !== 'revolver' && (<>
                <Field label="PIK rate a year (%)" help="Capitalised onto the balance; 0 for none.">{input(t.pik, (v) => setTranche(t.key, { pik: v }))}</Field>
                <Field label="Cash sweep (% of excess)" help="Share of cash above the minimum paid to this tranche, in this order; 0 for none.">{input(t.sweep, (v) => setTranche(t.key, { sweep: v }))}</Field>
                <Field label="Further drawdown">{input(t.drawAmount, (v) => setTranche(t.key, { drawAmount: v }))}</Field>
                <Field label="Drawn in period">{input(t.drawPeriod, (v) => setTranche(t.key, { drawPeriod: v }), 'number', !(num(t.drawAmount) > 0))}</Field>
              </>)}
              <Field label="Upfront fee (%)" help={t.type === 'revolver' ? 'Of the limit, paid in the first period.' : 'Of the amount drawn, paid when drawn.'}>{input(t.fee, (v) => setTranche(t.key, { fee: v }))}</Field>
              <Field label="Fee amortised over (years)">{input(t.feeYears, (v) => setTranche(t.key, { feeYears: v }), 'number', !(num(t.fee) > 0))}</Field>
              <div className="msb-group-head">
                <span className="msb-grow" />
                <button type="button" disabled={i === 0} onClick={() => set({ tranches: [...draft.tranches.slice(0, i - 1), t, draft.tranches[i - 1], ...draft.tranches.slice(i + 1)] })}>{`Move ${t.name || 'tranche'} up`}</button>
                <button type="button" disabled={draft.tranches.length === 1} onClick={() => set({ tranches: draft.tranches.filter((x) => x.key !== t.key) })}>{`Remove ${t.name || 'tranche'}`}</button>
              </div>
            </fieldset>
          ))}
          <div className="msb-group-head">
            <span className="msb-grow" />
            <button type="button" disabled={draft.tranches.length >= 8} onClick={() => set({ tranches: [...draft.tranches, trancheDraft({ name: `Tranche ${draft.tranches.length + 1}`, kind: 'term', opening: 0, amortisation: { method: 'percent', value: 0.1 }, rate: { kind: 'fixed', value: 0.08 }, basis: 'opening' })] })}>Add tranche</button>
          </div>

          <fieldset className="msb-group">
            <legend>Options</legend>
            <Check label="Register the key inputs (rates or margins, sweeps, minimum cash) as scenario inputs (a second undo step)" checked={draft.scenarios} onChange={(scenarios) => set({ scenarios })} />
          </fieldset>

          <button type="submit" hidden aria-hidden="true" tabIndex={-1} />
        </form>
        <div className="msb-foot">
          <div className="msb-foot-status">
            <p className="msb-preview" aria-live="polite">{preview ?? problem ?? ''}</p>
            {error && <p className="msb-error" role="alert">{error}</p>}
          </div>
          <button type="button" onClick={() => host.close()}>Cancel</button>
          <button type="button" className="msb-primary" disabled={busy || !!problem} onClick={() => void submit()}>{busy ? 'Building…' : 'Build'}</button>
        </div>
      </div>
    </div>
  )
}
