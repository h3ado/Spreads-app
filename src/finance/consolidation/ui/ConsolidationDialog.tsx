/**
 * Finance › Build Model › Consolidation… (a lazy chunk inside the model-builder host): pick 2–10
 * entities (three-statement models or sheets with an account column), review the auto-mapping of
 * their lines to the group chart of accounts, set currencies, rates, ownership and the
 * intercompany pairs, and build (../build.ts, ONE undo step). Workbook text (sheet names, line
 * labels) is rendered as text.
 */
import { useMemo, useState } from 'react'
import type { FUniver } from '@univerjs/presets'
import { Check, Field, MONTH_NAMES, num, rate } from '../../blocks/ui/form'
import type { BlockDialogHost } from '../../blocks/ui/DebtDialog'
import { findModelTargets } from '../../schedules/common'
import { DialogFrame, message } from '../../schedules/ui/parts'
import { PERIODICITIES, PERIODICITY_LABEL, type Periodicity } from '../../timeline/model'
import { MAPPABLE_ACCOUNTS } from '../accounts'
import {
  autoMap, buildConsolidation, type ConsolidationOptions, type EntitySource, type IntercompanyPair, MAX_ENTITIES, type MappingLine, modelSource, previewConsolidation, sheetSource,
  suggestPairs, timelineOfSource,
} from '../build'

interface SourceChoice { id: string; title: string; source: EntitySource }

interface EntityDraft {
  key: number
  sourceId: string
  name: string
  currency: string
  ownership: string
  closing: string
  average: string
  historical: string
  lines: MappingLine[]
}

let keys = 0

/** Models first, then the sheets that look like trial balances (labels with numbers beside them). */
function sourcesOf(api: FUniver, unitId: string): SourceChoice[] {
  const out: SourceChoice[] = []
  const used = new Set<string>()
  try {
    findModelTargets(api, unitId).forEach((m, i) => {
      const source = modelSource(m, unitId)
      if (!source) return
      out.push({ id: `model:${i}`, title: m.title, source })
      for (const id of Object.values(m.sheets).map((s) => s?.id)) if (id) used.add(id)
    })
  } catch {
    // no models
  }
  for (const sheet of api.getActiveWorkbook()?.getSheets() ?? []) {
    const id = sheet.getSheetId()
    if (used.has(id)) continue
    const source = sheetSource(api, unitId, id)
    if (source) out.push({ id: `sheet:${id}`, title: `Sheet ${sheet.getSheetName()}`, source })
  }
  return out
}

export function ConsolidationDialog({ host }: { host: BlockDialogHost }) {
  const { api } = host
  const unitId = api.getActiveWorkbook()?.getId() ?? ''
  const sources = useMemo(() => (unitId ? sourcesOf(api, unitId) : []), [api, unitId])
  const entityFrom = (choice: SourceChoice | undefined, i: number): EntityDraft => ({
    key: ++keys, sourceId: choice?.id ?? '', name: choice ? (i === 0 ? 'Parent' : `Subsidiary ${i}`) : `Entity ${i + 1}`, currency: 'USD', ownership: '100',
    closing: '1', average: '1', historical: '1', lines: choice ? autoMap(api, unitId, choice.source) : [],
  })
  const [entities, setEntities] = useState<EntityDraft[]>(() => [entityFrom(sources[0], 0), entityFrom(sources[1], 1)])
  const [presentation, setPresentation] = useState('USD')
  const [tolerance, setTolerance] = useState('1')
  const [market, setMarket] = useState(false)
  const [pairs, setPairs] = useState<IntercompanyPair[]>(() => suggestPairs([entityFrom(sources[0], 0), entityFrom(sources[1], 1)]))
  const [periods, setPeriods] = useState({ start: `${new Date().getFullYear()}-01-01`, periodicity: 'year' as Periodicity, fye: '12', count: '3' })
  const [error, setError] = useState<string | null>(null)
  const [busy, setBusy] = useState(false)
  const clear = () => setError(null)
  const setEntity = (key: number, patch: Partial<EntityDraft>) => {
    clear()
    setEntities((list) => list.map((e) => (e.key === key ? { ...e, ...patch } : e)))
  }
  const chooseSource = (key: number, sourceId: string) => {
    const choice = sources.find((s) => s.id === sourceId)
    setEntity(key, { sourceId, lines: choice ? autoMap(api, unitId, choice.source) : [] })
  }
  const setLine = (key: number, index: number, patch: Partial<MappingLine>) => setEntities((list) => list.map((e) => (e.key === key ? { ...e, lines: e.lines.map((l, i) => (i === index ? { ...l, ...patch } : l)) } : e)))

  const sourceOf = (e: EntityDraft) => sources.find((s) => s.id === e.sourceId)?.source
  const groupTimeline = useMemo(() => {
    const first = entities.map(sourceOf).find(Boolean)
    return first ? timelineOfSource(unitId, first) : null
  }, [entities, unitId]) // eslint-disable-line react-hooks/exhaustive-deps
  const count = groupTimeline?.count ?? num(periods.count)

  const options = useMemo((): ConsolidationOptions | null => {
    if (!unitId) return null
    const timeline = groupTimeline ?? { firstPeriodStart: periods.start, periodicity: periods.periodicity, count: num(periods.count), fiscalYearEndMonth: Number(periods.fye) }
    const n = Number.isInteger(timeline.count) && timeline.count > 0 ? timeline.count : 0
    return {
      unitId, presentationCurrency: presentation.trim().toUpperCase(), timeline, tolerance: num(tolerance), marketRates: market, pairs,
      entities: entities.map((e, i) => ({
        name: e.name, currency: e.currency.trim().toUpperCase(), ownership: i === 0 ? 1 : rate(e.ownership), parent: i === 0,
        source: sourceOf(e) ?? { sheetIds: [], labelColumn: 0, firstColumn: 1 }, lines: e.lines,
        rates: { closing: Array(n).fill(num(e.closing)), average: Array(n).fill(num(e.average)), historical: num(e.historical) },
      })),
    }
  }, [unitId, groupTimeline, periods, presentation, tolerance, market, pairs, entities]) // eslint-disable-line react-hooks/exhaustive-deps

  const { preview, problem } = useMemo(() => {
    if (!options) return { preview: null, problem: 'No workbook is open.' }
    if (sources.length < 2) return { preview: null, problem: 'The consolidation needs at least two entities: three-statement models, or sheets with account names and numbers beside them.' }
    try {
      const p = previewConsolidation(api, options)
      return { preview: `New sheets ${p.sheetName} and ${p.workingsName} (${p.rows} rows of workings), ${p.periods} periods, ${p.mapped} mapped lines. One undo step.`, problem: null }
    } catch (reason) {
      return { preview: null, problem: message(reason) }
    }
  }, [api, options, sources.length])

  const submit = async () => {
    if (problem || !options) {
      setError(problem ?? 'No workbook is open.')
      return
    }
    setBusy(true)
    try {
      const built = await buildConsolidation(api, options)
      host.close()
      api.showMessage?.({ content: `Built the consolidation on ${built.sheet.name} (workings on ${built.workings.name}).`, type: 'success' as never, duration: 5000 })
    } catch (reason) {
      setError(message(reason))
    } finally {
      setBusy(false)
    }
  }

  const accountOptions = [['', '(not mapped)'] as const, ...MAPPABLE_ACCOUNTS.map((a) => [a.id, a.label] as const)]
  const presentationCode = presentation.trim().toUpperCase()
  return (
    <DialogFrame host={host} id="cons" title="Consolidation" preview={preview} problem={problem} error={error} busy={busy} onSubmit={() => void submit()}>
      <fieldset className="msb-group">
        <legend>Group</legend>
        <Field label="Presentation currency" help="Three letters, such as USD. Entities in another currency are translated.">
          <input type="text" maxLength={3} value={presentation} onChange={(event) => { clear(); setPresentation(event.target.value) }} />
        </Field>
        <Field label="Mismatch tolerance" help="Intercompany differences above this (in the presentation currency) are flagged by Check Model.">
          <input type="number" step="any" inputMode="decimal" value={tolerance} onChange={(event) => { clear(); setTolerance(event.target.value) }} />
        </Field>
        <Check label="Exchange rates from the market-data provider (FXRATE)" checked={market} onChange={(v) => { clear(); setMarket(v) }} help="Off: the rates below go in as blue input cells for every period (edit them period by period on the sheet)." />
      </fieldset>
      {!groupTimeline && (
        <fieldset className="msb-group">
          <legend>Periods</legend>
          <Field label="First period starts"><input type="date" value={periods.start} onChange={(event) => setPeriods((p) => ({ ...p, start: event.target.value }))} /></Field>
          <Field label="Period length">
            <select value={periods.periodicity} onChange={(event) => setPeriods((p) => ({ ...p, periodicity: event.target.value as Periodicity }))}>
              {PERIODICITIES.map((p) => <option key={p} value={p}>{PERIODICITY_LABEL[p]}</option>)}
            </select>
          </Field>
          <Field label="Fiscal year ends">
            <select value={periods.fye} onChange={(event) => setPeriods((p) => ({ ...p, fye: event.target.value }))}>{MONTH_NAMES.map((m, i) => <option key={m} value={String(i + 1)}>{m}</option>)}</select>
          </Field>
          <Field label="Periods" help="The entity sheets’ columns, from the first period column right."><input type="number" step="1" value={periods.count} onChange={(event) => setPeriods((p) => ({ ...p, count: event.target.value }))} /></Field>
        </fieldset>
      )}
      {entities.map((e, i) => (
        <fieldset key={e.key} className="msb-group">
          <legend>{i === 0 ? `Entity 1 (parent)` : `Entity ${i + 1}`}</legend>
          <Field label="Figures from" wide>
            <select value={e.sourceId} onChange={(event) => chooseSource(e.key, event.target.value)}>
              <option value="">Choose a model or sheet</option>
              {sources.map((s) => <option key={s.id} value={s.id}>{s.title}</option>)}
            </select>
          </Field>
          <Field label="Name"><input type="text" maxLength={40} value={e.name} onChange={(event) => setEntity(e.key, { name: event.target.value })} /></Field>
          <Field label="Functional currency"><input type="text" maxLength={3} value={e.currency} onChange={(event) => setEntity(e.key, { currency: event.target.value })} /></Field>
          {i > 0 && <Field label="Group ownership (%)" help="The rest is non-controlling interests."><input type="number" step="any" inputMode="decimal" value={e.ownership} onChange={(event) => setEntity(e.key, { ownership: event.target.value })} /></Field>}
          {e.currency.trim().toUpperCase() !== presentationCode && (<>
            {!market && <Field label={`Closing rate (${presentationCode} per ${e.currency.trim().toUpperCase() || '…'})`}><input type="number" step="any" inputMode="decimal" value={e.closing} onChange={(event) => setEntity(e.key, { closing: event.target.value })} /></Field>}
            {!market && <Field label="Average rate"><input type="number" step="any" inputMode="decimal" value={e.average} onChange={(event) => setEntity(e.key, { average: event.target.value })} /></Field>}
            <Field label="Historical rate (equity)"><input type="number" step="any" inputMode="decimal" value={e.historical} onChange={(event) => setEntity(e.key, { historical: event.target.value })} /></Field>
          </>)}
          <details className="msb-wide">
            <summary>{`Mapping: ${e.lines.filter((l) => l.account).length} of ${e.lines.length} lines mapped`}</summary>
            <div className="msb-table-wrap">
              <table className="msb-table">
                <thead><tr><th scope="col">Line</th><th scope="col">Group account</th><th scope="col">Sign</th></tr></thead>
                <tbody>
                  {e.lines.map((l, j) => (
                    <tr key={`${l.sheetId}-${l.row}`}>
                      <td>{l.label}</td>
                      <td>
                        <select aria-label={`${e.name || `Entity ${i + 1}`} ${l.label}: group account`} value={l.account} onChange={(event) => { clear(); setLine(e.key, j, { account: event.target.value }) }}>
                          {accountOptions.map(([value, text]) => <option key={value} value={value}>{text}</option>)}
                        </select>
                      </td>
                      <td>
                        <select aria-label={`${e.name || `Entity ${i + 1}`} ${l.label}: sign`} value={String(l.sign)} onChange={(event) => { clear(); setLine(e.key, j, { sign: event.target.value === '-1' ? -1 : 1 }) }}>
                          <option value="1">As stored</option>
                          <option value="-1">Reversed</option>
                        </select>
                      </td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          </details>
          <div className="msb-group-head">
            <span className="msb-grow" />
            <button type="button" disabled={entities.length <= 2} onClick={() => { clear(); setEntities((list) => list.filter((x) => x.key !== e.key)); setPairs([]) }}>{`Remove ${e.name || `entity ${i + 1}`}`}</button>
          </div>
        </fieldset>
      ))}
      <div className="msb-group-head">
        <span className="msb-grow" />
        <button type="button" disabled={entities.length >= MAX_ENTITIES} onClick={() => { clear(); setEntities((list) => [...list, entityFrom(sources[list.length], list.length)]) }}>Add entity</button>
      </div>
      <fieldset className="msb-group">
        <legend>Intercompany pairs</legend>
        <p className="msb-muted msb-wide">Each pair is eliminated after translation; a mismatch stays on an “unreconciled” line and is flagged above the tolerance. The investment in subsidiaries is eliminated against their share capital and other equity.</p>
        {pairs.map((p, k) => (
          <div key={k} className="msb-group-head">
            <select aria-label={`Pair ${k + 1} kind`} value={p.kind} onChange={(event) => { clear(); setPairs((list) => list.map((x, j) => (j === k ? { ...x, kind: event.target.value as IntercompanyPair['kind'] } : x))) }}>
              <option value="balance">Receivable / payable</option>
              <option value="trading">Revenue / cost</option>
            </select>
            <select aria-label={`Pair ${k + 1} receivable or revenue side`} value={String(p.from)} onChange={(event) => { clear(); setPairs((list) => list.map((x, j) => (j === k ? { ...x, from: Number(event.target.value) } : x))) }}>
              {entities.map((e, i) => <option key={e.key} value={String(i)}>{e.name || `Entity ${i + 1}`}</option>)}
            </select>
            <span aria-hidden="true">↔</span>
            <select aria-label={`Pair ${k + 1} payable or cost side`} value={String(p.to)} onChange={(event) => { clear(); setPairs((list) => list.map((x, j) => (j === k ? { ...x, to: Number(event.target.value) } : x))) }}>
              {entities.map((e, i) => <option key={e.key} value={String(i)}>{e.name || `Entity ${i + 1}`}</option>)}
            </select>
            <button type="button" aria-label={`Remove pair ${k + 1}`} onClick={() => { clear(); setPairs((list) => list.filter((_, j) => j !== k)) }}>−</button>
          </div>
        ))}
        <div className="msb-group-head">
          <span className="msb-grow" />
          <button type="button" onClick={() => { clear(); setPairs(suggestPairs(entities)) }}>Suggest pairs from the mapping</button>
          <button type="button" onClick={() => { clear(); setPairs((list) => [...list, { kind: 'balance', from: 0, to: 1 }]) }}>Add pair</button>
        </div>
      </fieldset>
      <p className="msb-muted msb-wide">{`${count || '–'} periods${groupTimeline ? ' (the first entity’s timeline)' : ''}. Entities must be on the same periods.`}</p>
    </DialogFrame>
  )
}
