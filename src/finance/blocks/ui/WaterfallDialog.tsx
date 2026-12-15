/**
 * Finance › Build Model › Distribution Waterfall… (lazy, inside the model-builder host). Text from
 * the workbook (sheet and timeline names) is rendered as text. Building is one undo step
 * (../waterfall.ts); registering scenario inputs, when ticked, is a second one.
 */
import { useEffect, useMemo, useRef, useState } from 'react'
import { useEscapeToClose } from '../../../app/use-escape'
import { columnLabel } from '../../../audit/formula/parse'
import { parseCell } from '../../../io/a1'
import { registerScenarioInputs } from '../../scenarios'
import { listTimelines } from '../../timeline/api'
import { buildWaterfall, defaultWaterfallOptions, previewWaterfall, type WaterfallOptions } from '../waterfall'
import type { BlockDialogHost } from './DebtDialog'
import { Check, Field, num, pct, type PlacementDraft, PlacementFields, rate, type TimelineDraft, TimelineFields } from './form'

interface DealDraft {
  key: number
  name: string
  invest: string
  investPeriod: string
  proceeds: string
  exitPeriod: string
}

interface Draft extends TimelineDraft, PlacementDraft {
  structure: 'european' | 'american'
  mode: 'cashflows' | 'commitments'
  gpShare: string
  deals: DealDraft[]
  lp: string
  gp: string
  callPeriod: string
  exitPeriod: string
  exitProceeds: string
  pref: string
  compounding: 'annual' | 'irr'
  catchUp: string
  carry: string
  tier2: boolean
  hurdle2: string
  carry2: string
  scenarios: boolean
}

let keys = 0

function initialDraft(): Draft {
  const o = defaultWaterfallOptions()
  const t = o.timeline.kind === 'new' ? o.timeline : null
  const deals = o.input.kind === 'cashflows' ? o.input.deals : []
  const firstNonZero = (xs: number[]) => Math.max(0, xs.findIndex((x) => x > 0))
  return {
    timeline: '', start: t?.firstPeriodStart ?? '', periodicity: t?.periodicity ?? 'year', fye: String(t?.fiscalYearEndMonth ?? 12), count: String(t?.count ?? 6),
    where: 'new', sheetId: '', cell: 'A1',
    structure: o.structure,
    mode: 'cashflows',
    gpShare: pct(o.input.kind === 'cashflows' ? o.input.gpShare : 0.02),
    deals: deals.map((d) => {
      const i = firstNonZero(d.contributions)
      const j = firstNonZero(d.distributions)
      return { key: ++keys, name: d.name, invest: String(d.contributions[i] ?? 0), investPeriod: String(i + 1), proceeds: String(d.distributions[j] ?? 0), exitPeriod: String(j + 1) }
    }),
    lp: '980', gp: '20', callPeriod: '1', exitPeriod: '5', exitProceeds: '1800',
    pref: pct(o.pref.rate), compounding: o.pref.compounding, catchUp: pct(o.catchUp), carry: pct(o.carry),
    tier2: false, hurdle2: '15', carry2: '30',
    scenarios: false,
  }
}

/** A deal's single investment and exit as per-period rows. */
function rows(amount: number, period: number): number[] {
  if (!Number.isInteger(period) || period < 1 || period > 600) return [Number.NaN]
  const out = Array<number>(period).fill(0)
  out[period - 1] = amount
  return out
}

export function WaterfallDialog({ host }: { host: BlockDialogHost }) {
  const { api } = host
  useEscapeToClose(() => host.close())
  const unitId = api.getActiveWorkbook()?.getId() ?? ''
  const timelines = unitId ? listTimelines(unitId) : []
  const sheets = useMemo(() => (api.getActiveWorkbook()?.getSheets() ?? []).map((s) => ({ id: s.getSheetId(), name: s.getSheetName() })), [api])
  const [draft, setDraft] = useState<Draft>(() => ({ ...initialDraft(), sheetId: sheets[0]?.id ?? '' }))
  const [error, setError] = useState<string | null>(null)
  const [busy, setBusy] = useState(false)
  const first = useRef<HTMLSelectElement>(null)
  useEffect(() => first.current?.focus(), [])
  const set = (patch: Partial<Draft>) => {
    setError(null)
    setDraft((current) => ({ ...current, ...patch }))
  }
  const setDeal = (key: number, patch: Partial<DealDraft>) => set({ deals: draft.deals.map((d) => (d.key === key ? { ...d, ...patch } : d)) })

  const options = useMemo((): WaterfallOptions | null => {
    if (!unitId) return null
    const at = draft.where === 'at' ? parseCell(draft.cell) : null
    return {
      unitId,
      timeline: draft.timeline
        ? { kind: 'existing', name: draft.timeline }
        : { kind: 'new', firstPeriodStart: draft.start, periodicity: draft.periodicity, count: num(draft.count), fiscalYearEndMonth: Number(draft.fye) },
      placement: draft.where === 'new' ? { kind: 'new-sheet' } : { kind: 'at', sheetId: draft.sheetId, row: at?.row ?? -1, column: at?.column ?? 0 },
      structure: draft.structure,
      input: draft.mode === 'cashflows'
        ? { kind: 'cashflows', gpShare: rate(draft.gpShare), deals: draft.deals.map((d) => ({ name: d.name, contributions: rows(num(d.invest), num(d.investPeriod)), distributions: rows(num(d.proceeds), num(d.exitPeriod)) })) }
        : { kind: 'commitments', lpCommitment: num(draft.lp), gpCommitment: num(draft.gp), callPeriod: num(draft.callPeriod), exitPeriod: num(draft.exitPeriod), exitProceeds: num(draft.exitProceeds) },
      pref: { rate: rate(draft.pref), compounding: draft.compounding },
      catchUp: rate(draft.catchUp),
      carry: rate(draft.carry),
      secondTier: draft.tier2 ? { hurdle: rate(draft.hurdle2), carry: rate(draft.carry2) } : null,
      scenarioInputs: draft.scenarios,
    }
  }, [draft, unitId])

  const { preview, problem } = useMemo(() => {
    if (!options) return { preview: null, problem: 'No workbook is open.' }
    if (draft.where === 'at' && !parseCell(draft.cell)) return { preview: null, problem: 'Enter the top-left cell, such as A40.' }
    if (options.input.kind === 'cashflows' && options.input.deals.some((d) => d.contributions.some(Number.isNaN) || d.distributions.some(Number.isNaN))) return { preview: null, problem: 'Give each deal’s investment and exit a period number from 1.' }
    try {
      const p = previewWaterfall(api, options)
      if (options.input.kind === 'cashflows' && options.input.deals.some((d) => d.contributions.length > p.periods || d.distributions.length > p.periods)) return { preview: null, problem: `A deal’s period is past the timeline’s ${p.periods} periods.` }
      if (p.overwrites) return { preview: null, problem: `The block would write over ${p.overwrites} cell${p.overwrites === 1 ? '' : 's'} on ${p.sheetName}: choose another cell or a new sheet.` }
      return { preview: `${p.isNewSheet ? 'New sheet' : 'Sheet'} ${p.sheetName}, ${columnLabel(p.firstColumn)}${p.firstRow + 1}:${columnLabel(p.lastColumn)}${p.lastRow + 1} (${p.lastRow - p.firstRow + 1} rows), ${p.periods} periods. One undo step.`, problem: null }
    } catch (reason) {
      return { preview: null, problem: reason instanceof Error ? reason.message : String(reason) }
    }
  }, [api, options, draft.where, draft.cell])

  const submit = async () => {
    if (problem || !options) {
      setError(problem ?? 'No workbook is open.')
      return
    }
    setBusy(true)
    try {
      const built = await buildWaterfall(api, options)
      if (built.scenarioInputs.length) {
        try {
          await registerScenarioInputs(built.scenarioInputs, built.unitId)
        } catch (reason) {
          api.showMessage?.({ content: `The waterfall was built, but its inputs could not be made scenario inputs: ${reason instanceof Error ? reason.message : String(reason)}`, type: 'warning' as never, duration: 8000 })
        }
      }
      host.close()
      api.showMessage?.({ content: `Built the distribution waterfall on ${built.sheet.name}.`, type: 'success' as never, duration: 5000 })
    } catch (reason) {
      setError(reason instanceof Error ? reason.message : String(reason))
    } finally {
      setBusy(false)
    }
  }

  const input = (value: string, onChange: (v: string) => void, type: 'number' | 'text' = 'number', disabled = false) => (
    <input type={type} step="any" inputMode={type === 'number' ? 'decimal' : undefined} disabled={disabled} value={value} onChange={(event) => onChange(event.target.value)} />
  )
  const title = 'Distribution Waterfall'

  return (
    <div className="msb-overlay" role="presentation" onMouseDown={(event) => event.target === event.currentTarget && host.close()}>
      <div className="msb-dialog" role="dialog" aria-modal="true" aria-labelledby="wfb-title">
        <div className="msb-head">
          <h2 id="wfb-title">{title}</h2>
          <button type="button" className="msb-close" aria-label="Close" onClick={() => host.close()}>×</button>
        </div>
        <form className="msb-body" aria-label={title} onSubmit={(event) => { event.preventDefault(); void submit() }}>
          <fieldset className="msb-group">
            <legend>Structure</legend>
            <Field label="Waterfall" help="European: one waterfall over the whole fund (losses net against gains). American: each deal has its own waterfall, summed (carry can be earned on one deal while another loses).">
              <select ref={first} value={draft.structure} onChange={(event) => set({ structure: event.target.value as Draft['structure'] })}>
                <option value="european">European (whole fund)</option>
                <option value="american">American (deal by deal)</option>
              </select>
            </Field>
            <Field label="Cash flows from" help="Deal cash flows: blue rows per deal you can edit later. Commitments: LP and GP capital called in one period, one exit.">
              <select value={draft.mode} onChange={(event) => set({ mode: event.target.value as Draft['mode'] })}>
                <option value="cashflows">Deal cash flows</option>
                <option value="commitments">LP / GP commitments and an exit</option>
              </select>
            </Field>
          </fieldset>
          <TimelineFields draft={draft} set={set} timelines={timelines} newLabel="New timeline on the block’s sheet" countHelp="The fund’s life in periods (2 to 240)." />
          <PlacementFields draft={draft} set={set} sheets={sheets} newSheetName="Waterfall" />

          <fieldset className="msb-group">
            <legend>Terms</legend>
            <Field label="Preferred return a year (%)" help="Investors get their capital back plus this return before any carried interest.">
              {input(draft.pref, (v) => set({ pref: v }))}
            </Field>
            <Field label="Preferred return compounds" help="Annually: simple within a fiscal year, compounded at its end. IRR hurdle: compounded daily, as XIRR measures it.">
              <select value={draft.compounding} onChange={(event) => set({ compounding: event.target.value as Draft['compounding'] })}>
                <option value="annual">Annually</option>
                <option value="irr">As an IRR hurdle</option>
              </select>
            </Field>
            <Field label="GP catch-up (%)" help="Share of distributions to the GP after the preferred return until the GP has its carry of all profit; 0 for no catch-up.">
              {input(draft.catchUp, (v) => set({ catchUp: v }))}
            </Field>
            <Field label="Carried interest (%)" help="The GP’s share of profit: 20 gives an 80/20 split.">
              {input(draft.carry, (v) => set({ carry: v }))}
            </Field>
            <Check label="Second hurdle tier" checked={draft.tier2} onChange={(tier2) => set({ tier2 })} help="A higher carry once investors reach a second IRR." />
            <Field label="Second hurdle IRR (%)">{input(draft.hurdle2, (v) => set({ hurdle2: v }), 'number', !draft.tier2)}</Field>
            <Field label="Carried interest above it (%)">{input(draft.carry2, (v) => set({ carry2: v }), 'number', !draft.tier2)}</Field>
          </fieldset>

          {draft.mode === 'cashflows' ? (<>
            <fieldset className="msb-group">
              <legend>Investors</legend>
              <Field label="GP share of contributions (%)" help="The GP’s own commitment, invested alongside the LPs and paid pro rata in every tier.">
                {input(draft.gpShare, (v) => set({ gpShare: v }))}
              </Field>
            </fieldset>
            {draft.deals.map((d, i) => (
              <fieldset key={d.key} className="msb-group">
                <legend>{`Deal ${i + 1}`}</legend>
                <Field label="Deal name">{input(d.name, (v) => setDeal(d.key, { name: v }), 'text')}</Field>
                <Field label="Invested">{input(d.invest, (v) => setDeal(d.key, { invest: v }))}</Field>
                <Field label="In period" help="Period number, 1 = the first.">{input(d.investPeriod, (v) => setDeal(d.key, { investPeriod: v }))}</Field>
                <Field label="Proceeds">{input(d.proceeds, (v) => setDeal(d.key, { proceeds: v }))}</Field>
                <Field label="Exit in period">{input(d.exitPeriod, (v) => setDeal(d.key, { exitPeriod: v }))}</Field>
                <div className="msb-group-head">
                  <span className="msb-grow" />
                  <button type="button" disabled={draft.deals.length === 1} onClick={() => set({ deals: draft.deals.filter((x) => x.key !== d.key) })}>{`Remove ${d.name || 'deal'}`}</button>
                </div>
              </fieldset>
            ))}
            <div className="msb-group-head">
              <span className="msb-grow" />
              <button type="button" disabled={draft.deals.length >= 8} onClick={() => set({ deals: [...draft.deals, { key: ++keys, name: `Deal ${String.fromCharCode(65 + draft.deals.length)}`, invest: '100', investPeriod: '1', proceeds: '150', exitPeriod: '3' }] })}>Add deal</button>
            </div>
          </>) : (
            <fieldset className="msb-group">
              <legend>Commitments and exit</legend>
              <Field label="LP commitment">{input(draft.lp, (v) => set({ lp: v }))}</Field>
              <Field label="GP commitment">{input(draft.gp, (v) => set({ gp: v }))}</Field>
              <Field label="Called in period" help="Period number, 1 = the first.">{input(draft.callPeriod, (v) => set({ callPeriod: v }))}</Field>
              <Field label="Exit proceeds">{input(draft.exitProceeds, (v) => set({ exitProceeds: v }))}</Field>
              <Field label="Exit in period">{input(draft.exitPeriod, (v) => set({ exitPeriod: v }))}</Field>
            </fieldset>
          )}

          <fieldset className="msb-group">
            <legend>Options</legend>
            <Check label="Register the preferred return and carry as scenario inputs (a second undo step)" checked={draft.scenarios} onChange={(scenarios) => set({ scenarios })} />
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
