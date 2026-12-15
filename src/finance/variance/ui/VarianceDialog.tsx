/**
 * Finance › Variance Analysis… (lazy, inside the model-builder host): the line items, two or three
 * sources (a range on any sheet, timeline rows, or a pivot's output), period choice for timeline
 * sources, thresholds, how costs are stored, the bridge, and a review of the label matching with
 * each line's type. Text from the workbook (labels, sheet and pivot names) is rendered as text.
 * Building is one undo step (../build.ts). CSS: ../../templates/ui/model-builder.css (`msb-`).
 */
import type { FUniver } from '@univerjs/presets'
import { useEffect, useMemo, useRef, useState } from 'react'
import { useEscapeToClose } from '../../../app/use-escape'
import { formatRange, parseA1 } from '../../../ai/a1'
import { getController as dataController } from '../../../data/current'
import { parseCell } from '../../../io/a1'
import { Check, Field, num, type PlacementDraft, PlacementFields } from '../../blocks/ui/form'
import { buildVariance, DEFAULT_TOP_N, previewVariance, type VarianceOptions, type VariancePreview, type VarianceSourceOptions } from '../build'
import { type CompareRole, type LineType, LINE_TYPES, PERIOD_MODE_TEXT, type PeriodMode, ROLE_HEADER, TYPE_TEXT } from '../model'

export interface VarianceDialogHost {
  api: FUniver
  close(): void
}

interface SourceDraft {
  header: string
  values: string
  labels: string
  /** '' = a range; otherwise a pivot id (looked up by label). */
  pivot: string
}

interface Draft extends PlacementDraft {
  lines: string
  actual: SourceDraft
  budget: SourceDraft
  third: 'none' | 'forecast' | 'prior'
  thirdSource: SourceDraft
  periodMode: PeriodMode
  period: string
  thresholdPct: string
  thresholdAbs: string
  costs: 'auto' | 'positive' | 'negative'
  bridge: boolean
  topN: string
  /** '' = the last profit line, '\u0000sum' = the sum of the drivers, else a line label. */
  totalLine: string
  notebook: boolean
  types: Record<string, LineType>
  mapping: Partial<Record<CompareRole, Record<string, string | null>>>
}

const SUM = '\u0000sum'
const emptySource = (header: string): SourceDraft => ({ header, values: '', labels: '', pivot: '' })

/** Guesses the line items and sources from the selection: a header row naming Actual / Budget / Forecast / Prior year. */
function guess(api: FUniver): Pick<Draft, 'lines' | 'actual' | 'budget' | 'third' | 'thirdSource'> {
  const fallback = { lines: '', actual: emptySource('Actual'), budget: emptySource('Budget'), third: 'none' as const, thirdSource: emptySource('Forecast') }
  const workbook = api.getActiveWorkbook()
  const sheet = workbook?.getActiveSheet()
  const active = workbook?.getActiveRange()
  if (!sheet || !active) return fallback
  let range = active.getRange()
  if (range.startRow === range.endRow && range.startColumn === range.endColumn) range = active.getDataRegion().getRange()
  if (range.endRow - range.startRow < 1 || range.endColumn - range.startColumn < 1) return fallback
  const raw = sheet.getSheet()
  const text = (r: number, c: number) => String(raw.getCellRaw(r, c)?.v ?? '').trim()
  const isText = (r: number, c: number) => typeof raw.getCellRaw(r, c)?.v === 'string'
  const name = sheet.getSheetName()
  const top = range.startRow
  const headerRow = Array.from({ length: range.endColumn - range.startColumn + 1 }, (_, i) => range.startColumn + i).every((c) => !raw.getCellRaw(top, c)?.v || isText(top, c))
  const first = headerRow ? top + 1 : top
  if (first > range.endRow) return fallback
  // The labels: the first column holding mostly text.
  let labelColumn = range.startColumn
  for (let c = range.startColumn; c <= range.endColumn; c++) {
    let texts = 0
    for (let r = first; r <= range.endRow; r++) if (isText(r, c)) texts++
    if (texts >= (range.endRow - first + 1) / 2) {
      labelColumn = c
      break
    }
  }
  const col = (c: number) => formatRange({ sheet: name, startRow: first, endRow: range.endRow, startColumn: c, endColumn: c })
  const numeric = Array.from({ length: range.endColumn - range.startColumn + 1 }, (_, i) => range.startColumn + i).filter((c) => c !== labelColumn)
  const find = (pattern: RegExp) => (headerRow ? numeric.find((c) => pattern.test(text(top, c))) : undefined)
  const actual = find(/\bactuals?\b|^act\b/i) ?? numeric[0]
  const budget = find(/\bbudget|\bplan\b|\btarget\b/i) ?? numeric.find((c) => c !== actual)
  if (actual === undefined || budget === undefined) return fallback
  const forecast = find(/\bforecast|\bfcst\b|\boutlook\b|\bestimate/i)
  const prior = find(/\bprior|\blast year\b|\bpy\b|\bprevious/i)
  const head = (c: number, fallbackText: string) => (headerRow && text(top, c) ? text(top, c).slice(0, 40) : fallbackText)
  const third = forecast !== undefined ? 'forecast' : prior !== undefined ? 'prior' : 'none'
  const thirdColumn = forecast ?? prior
  return {
    lines: col(labelColumn),
    actual: { header: head(actual, 'Actual'), values: col(actual), labels: '', pivot: '' },
    budget: { header: head(budget, 'Budget'), values: col(budget), labels: '', pivot: '' },
    third,
    thirdSource: thirdColumn !== undefined ? { header: head(thirdColumn, third === 'prior' ? 'Prior year' : 'Forecast'), values: col(thirdColumn), labels: '', pivot: '' } : emptySource('Forecast'),
  }
}

interface PivotChoice { id: string; name: string; sheetName: string; labels: string; values: string }

/** The workbook's pivots with an output, as label and value ranges (a little room below for new rows). */
function pivotChoices(api: FUniver): PivotChoice[] {
  const controller = dataController()
  const workbook = api.getActiveWorkbook()
  if (!controller || !workbook) return []
  try {
    return controller.pivots.list(workbook.getId()).flatMap((def) => {
      const sheet = workbook.getSheetBySheetId(def.anchor.sheetId)
      if (!def.footprint || !sheet || def.footprint.columns < 2) return []
      const start = def.anchor.row + 1
      const end = def.anchor.row + def.footprint.rows - 1 + 50
      const range = (c: number) => formatRange({ sheet: sheet.getSheetName(), startRow: start, endRow: end, startColumn: c, endColumn: c })
      return [{ id: def.id, name: def.name, sheetName: sheet.getSheetName(), labels: range(def.anchor.column), values: range(def.anchor.column + def.footprint.columns - 1) }]
    })
  } catch {
    return []
  }
}

function sourceOptions(role: CompareRole, d: SourceDraft): VarianceSourceOptions {
  return { role, header: d.header.trim() || ROLE_HEADER[role], values: d.values.trim(), ...(d.labels.trim() ? { labels: d.labels.trim() } : {}), ...(d.pivot ? { lookup: true } : {}) }
}

export function VarianceDialog({ host }: { host: VarianceDialogHost }) {
  const { api } = host
  useEscapeToClose(() => host.close())
  const unitId = api.getActiveWorkbook()?.getId() ?? ''
  const sheets = useMemo(() => api.getActiveWorkbook()?.getSheets().map((s) => ({ id: s.getSheetId(), name: s.getSheetName() })) ?? [], [api])
  const pivots = useMemo(() => pivotChoices(api), [api])
  const [draft, setDraft] = useState<Draft>(() => ({
    ...guess(api),
    periodMode: 'single', period: '',
    thresholdPct: '10', thresholdAbs: '0', costs: 'auto',
    bridge: true, topN: String(DEFAULT_TOP_N), totalLine: '', notebook: false,
    where: 'new', sheetId: sheets[0]?.id ?? '', cell: 'A1',
    types: {}, mapping: {},
  }))
  const [error, setError] = useState<string | null>(null)
  const [busy, setBusy] = useState(false)
  const first = useRef<HTMLInputElement>(null)
  useEffect(() => first.current?.focus(), [])
  const set = (patch: Partial<Draft>) => {
    setError(null)
    setDraft((current) => ({ ...current, ...patch }))
  }
  const setSource = (key: 'actual' | 'budget' | 'thirdSource', patch: Partial<SourceDraft>) => set({ [key]: { ...draft[key], ...patch } } as Partial<Draft>)
  const thirdRole: CompareRole | null = draft.third === 'none' ? null : draft.third

  const options = useMemo((): VarianceOptions | null => {
    if (!unitId) return null
    const at = draft.where === 'at' ? parseCell(draft.cell) : null
    const period = Number(draft.period)
    return {
      unitId,
      lines: draft.lines.trim(),
      sources: [sourceOptions('actual', draft.actual), sourceOptions('budget', draft.budget), ...(thirdRole ? [sourceOptions(thirdRole, draft.thirdSource)] : [])],
      mapping: draft.mapping,
      types: draft.types,
      costs: draft.costs,
      period: { mode: draft.periodMode, ...(draft.period ? { period } : {}) },
      thresholds: { percent: num(draft.thresholdPct) / 100, amount: num(draft.thresholdAbs) },
      bridge: draft.bridge ? { topN: num(draft.topN), ...(draft.totalLine === SUM ? { totalLine: null } : draft.totalLine ? { totalLine: draft.totalLine } : {}) } : false,
      notebook: draft.notebook,
      placement: draft.where === 'new' ? { kind: 'new-sheet' } : { kind: 'at', sheetId: draft.sheetId, row: at?.row ?? -1, column: at?.column ?? 0 },
    }
  }, [draft, unitId, thirdRole])

  const { preview, problem } = useMemo((): { preview: VariancePreview | null; problem: string | null } => {
    if (!options) return { preview: null, problem: 'No workbook is open.' }
    if (!options.lines) return { preview: null, problem: 'Enter the line-item labels, such as Sheet1!A2:A14.' }
    if (options.sources.some((s) => !s.values)) return { preview: null, problem: 'Enter the values of each source.' }
    if (draft.where === 'at' && !parseCell(draft.cell)) return { preview: null, problem: 'Enter the top-left cell, such as A40.' }
    try {
      const p = previewVariance(api, options)
      if (p.overwrites) return { preview: p, problem: `The block would write over ${p.overwrites} cell${p.overwrites === 1 ? '' : 's'} on ${p.sheetName}: choose another cell or a new sheet.` }
      return { preview: p, problem: null }
    } catch (reason) {
      return { preview: null, problem: reason instanceof Error ? reason.message : String(reason) }
    }
  }, [api, options, draft.where, draft.cell])

  const resolved = preview?.resolved ?? null
  const summary = useMemo(() => {
    if (!preview || !resolved) return null
    const unmatched = Object.entries(preview.unmatched).filter(([, list]) => list.length).map(([header, list]) => `${list.length} not matched in ${header}`)
    const where = `${preview.isNewSheet ? 'New sheet' : 'Sheet'} ${preview.sheetName}, ${preview.range}`
    return `${where}: ${resolved.lines.length} lines${unmatched.length ? ` (${unmatched.join(', ')}; review below)` : ', all matched'}. Costs ${resolved.costs.storage === 'negative' ? 'stored negative' : 'stored positive'}${resolved.costs.auto ? ' (detected)' : ''}.${resolved.bridge ? ` Bridge of ${resolved.bridge.totalLabel}.` : ''} One undo step.`
  }, [preview, resolved])

  const useSelection = (apply: (ref: string) => void) => {
    const workbook = api.getActiveWorkbook()
    const range = workbook?.getActiveRange()?.getRange()
    const sheet = workbook?.getActiveSheet()
    if (!range || !sheet) return
    apply(formatRange({ sheet: sheet.getSheetName(), startRow: range.startRow, endRow: range.endRow, startColumn: range.startColumn, endColumn: range.endColumn }))
  }

  const submit = async () => {
    if (problem || !options) {
      setError(problem ?? 'No workbook is open.')
      return
    }
    setBusy(true)
    try {
      const built = await buildVariance(api, options)
      host.close()
      api.showMessage?.({ content: `Built the variance analysis on ${built.sheet.name}${built.bridge?.chartId ? ' with its bridge chart' : ''}.`, type: 'success' as never, duration: 5000 })
    } catch (reason) {
      setError(reason instanceof Error ? reason.message : String(reason))
    } finally {
      setBusy(false)
    }
  }

  const sourceFields = (key: 'actual' | 'budget' | 'thirdSource', role: CompareRole) => {
    const d = draft[key]
    const title = role === 'actual' ? 'Actual' : role === 'budget' ? 'Budget' : ROLE_HEADER[role]
    return (
      <fieldset className="msb-group">
        <legend>{title}</legend>
        <Field label={`${title}: column header`}>
          <input type="text" maxLength={40} value={d.header} onChange={(event) => setSource(key, { header: event.target.value })} />
        </Field>
        {pivots.length > 0 && (
          <Field label={`${title}: from`} help="A pivot table’s output is looked up by label (its rows move when it refreshes).">
            <select value={d.pivot} onChange={(event) => {
              const pivot = pivots.find((p) => p.id === event.target.value)
              setSource(key, pivot ? { pivot: pivot.id, labels: pivot.labels, values: pivot.values } : { pivot: '' })
            }}
            >
              <option value="">A range</option>
              {pivots.map((p) => <option key={p.id} value={p.id}>{`Pivot ${p.name} (${p.sheetName})`}</option>)}
            </select>
          </Field>
        )}
        <Field label={`${title}: values`} wide help="One column beside the labels, labels and values (two columns), or rows across a timeline’s period columns (for example Actual!C9:N30).">
          <input type="text" maxLength={200} value={d.values} onChange={(event) => setSource(key, { values: event.target.value })} />
        </Field>
        <Field label={`${title}: labels (optional)`} wide help="The labels of those rows, when they are not in the line-items column or the column to the left.">
          <input type="text" maxLength={200} value={d.labels} onChange={(event) => setSource(key, { labels: event.target.value })} />
        </Field>
        <div className="msb-group-head msb-wide">
          <span className="msb-grow" />
          <button type="button" onClick={() => useSelection((ref) => setSource(key, { values: ref, pivot: '' }))}>{`Use selection for ${title} values`}</button>
        </div>
      </fieldset>
    )
  }

  const title = 'Variance Analysis'
  const periodLabel = (i: number) => {
    const t = resolved?.period?.timeline
    if (!t) return String(i + 1)
    const p = t.periods[i]
    return `${i + 1}: ends ${t.dates(i).end} (FY${p.fiscalYear}${p.actual ? ', actual' : ''})`
  }
  const sourceList = (i: number) => {
    const s = resolved?.sources[i]
    return s ? [...new Set(s.labels.filter((l) => l))] : []
  }

  return (
    <div className="msb-overlay" role="presentation" onMouseDown={(event) => event.target === event.currentTarget && host.close()}>
      <div className="msb-dialog" role="dialog" aria-modal="true" aria-labelledby="var-title">
        <div className="msb-head">
          <h2 id="var-title">{title}</h2>
          <button type="button" className="msb-close" aria-label="Close" onClick={() => host.close()}>×</button>
        </div>
        <form className="msb-body" aria-label={title} onSubmit={(event) => { event.preventDefault(); void submit() }}>
          <fieldset className="msb-group">
            <legend>Line items</legend>
            <Field label="Line-item labels" wide help="One column of labels (Revenue, Cost of sales, …). Each source is matched to them by label: exact text first, then ignoring case, spaces and punctuation.">
              <input ref={first} type="text" maxLength={200} value={draft.lines} onChange={(event) => set({ lines: event.target.value })} />
            </Field>
            <div className="msb-group-head msb-wide">
              <span className="msb-grow" />
              <button type="button" onClick={() => useSelection((ref) => {
                const a1 = parseA1(ref)
                set({ lines: a1 ? formatRange({ ...a1, endColumn: a1.startColumn }) : ref })
              })}
              >Use selection for line items</button>
            </div>
          </fieldset>
          {sourceFields('actual', 'actual')}
          {sourceFields('budget', 'budget')}
          <fieldset className="msb-group">
            <legend>Third comparison</legend>
            <Field label="Also compare with" help="Adds its column, Var vs it and its %.">
              <select value={draft.third} onChange={(event) => {
                const third = event.target.value as Draft['third']
                set({ third, thirdSource: { ...draft.thirdSource, header: third === 'prior' ? 'Prior year' : third === 'forecast' ? 'Forecast' : draft.thirdSource.header } })
              }}
              >
                <option value="none">Nothing else</option>
                <option value="forecast">A forecast</option>
                <option value="prior">The prior year</option>
              </select>
            </Field>
          </fieldset>
          {thirdRole && sourceFields('thirdSource', thirdRole)}

          {resolved?.period && (
            <fieldset className="msb-group">
              <legend>Period</legend>
              <Field label="Compare" help="Sums over the timeline’s columns with its names (TL_…_Index, TL_…_FY); change the period cell on the sheet later.">
                <select value={draft.periodMode} onChange={(event) => set({ periodMode: event.target.value as PeriodMode })}>
                  {(Object.keys(PERIOD_MODE_TEXT) as PeriodMode[]).map((m) => <option key={m} value={m}>{m === 'ytd' ? 'Year to date (through the period)' : m === 'full' ? 'Full fiscal year (of the period)' : 'A single period'}</option>)}
                </select>
              </Field>
              <Field label="Period">
                <select value={draft.period || String(resolved.period.period)} onChange={(event) => set({ period: event.target.value })}>
                  {Array.from({ length: resolved.period.count }, (_, i) => <option key={i} value={String(i + 1)}>{periodLabel(i)}</option>)}
                </select>
              </Field>
            </fieldset>
          )}

          <fieldset className="msb-group">
            <legend>Highlighting and signs</legend>
            <Field label="Flag when |Var %| is at least (%)" help="0 turns it off. Flagged lines show “◆ Review” and are bold on grey.">
              <input type="number" step="any" min="0" inputMode="decimal" value={draft.thresholdPct} onChange={(event) => set({ thresholdPct: event.target.value })} />
            </Field>
            <Field label="…or when |Var| is at least" help="0 turns it off.">
              <input type="number" step="any" min="0" inputMode="decimal" value={draft.thresholdAbs} onChange={(event) => set({ thresholdAbs: event.target.value })} />
            </Field>
            <Field label="Costs are stored as" help="Favourable means a lower cost; when costs are entered as negative numbers the test flips. Auto reads the numbers like the model check’s sign convention.">
              <select value={draft.costs} onChange={(event) => set({ costs: event.target.value as Draft['costs'] })}>
                <option value="auto">{`Detect (${resolved ? (resolved.costs.detected === 'negative' ? 'negative' : 'positive') : '…'})`}</option>
                <option value="positive">Positive numbers</option>
                <option value="negative">Negative numbers</option>
              </select>
            </Field>
          </fieldset>

          <fieldset className="msb-group">
            <legend>Bridge chart</legend>
            <Check label="Variance bridge: a waterfall from the budget total to the actual total" checked={draft.bridge} onChange={(bridge) => set({ bridge })} help="Its data is a helper table beside the block; favourable steps blue, unfavourable orange." />
            <Field label="Largest drivers shown" help="The rest are summed as Other, so the bars always add up to the actual total.">
              <input type="number" step="1" min="1" max="20" inputMode="numeric" disabled={!draft.bridge} value={draft.topN} onChange={(event) => set({ topN: event.target.value })} />
            </Field>
            <Field label="Total">
              <select disabled={!draft.bridge} value={draft.totalLine} onChange={(event) => set({ totalLine: event.target.value })}>
                <option value="">{`The last profit line${resolved?.bridge?.totalLine !== null && resolved?.bridge && !draft.totalLine ? ` (${resolved.bridge.totalLabel})` : ''}`}</option>
                {resolved?.lines.filter((l) => !l.heading).map((l, i) => <option key={`${l.label}-${i}`} value={l.label}>{l.label}</option>)}
                <option value={SUM}>The sum of the drivers</option>
              </select>
            </Field>
          </fieldset>

          <PlacementFields draft={draft} set={set} sheets={sheets} newSheetName="Variance" />

          <fieldset className="msb-group">
            <legend>Options</legend>
            <Check label="Also add a notebook page with the block and the chart" checked={draft.notebook} onChange={(notebook) => set({ notebook })} />
          </fieldset>

          {resolved && (
            <fieldset className="msb-group msb-wide">
              <legend>Lines, types and matching</legend>
              <p className="msb-muted msb-wide">Check each line’s type (favourable means higher for revenue and profit, lower for costs) and pick the right source label where one was not matched. You can change a type later in the block’s Type column.</p>
              <div className="msb-table-wrap msb-wide">
                <table className="msb-table">
                  <caption className="msb-sr">Line items with their type and the matched label in each source</caption>
                  <thead>
                    <tr>
                      <th scope="col">Line</th>
                      <th scope="col">Type</th>
                      {resolved.sources.map((s) => <th key={s.role} scope="col">{`${s.header} label`}</th>)}
                    </tr>
                  </thead>
                  <tbody>
                    {resolved.lines.map((line, i) => (
                      <tr key={`${line.label}-${i}`}>
                        <th scope="row">{line.label}</th>
                        <td>
                          <select aria-label={`Type of ${line.label}`} value={line.type} onChange={(event) => set({ types: { ...draft.types, [line.label]: event.target.value as LineType } })}>
                            {LINE_TYPES.map((t) => <option key={t} value={t}>{TYPE_TEXT[t]}</option>)}
                          </select>
                        </td>
                        {resolved.sources.map((s, k) => {
                          const j = s.match.matches[i]
                          const current = j === null ? '' : s.labels[j]
                          return (
                            <td key={s.role}>
                              <select
                                aria-label={`${s.header} label for ${line.label}${j === null ? ' (not matched)' : ''}`}
                                value={current}
                                onChange={(event) => set({ mapping: { ...draft.mapping, [s.role]: { ...(draft.mapping[s.role] ?? {}), [line.label]: event.target.value || null } } })}
                              >
                                <option value="">{j === null ? '— not matched —' : '— none —'}</option>
                                {sourceList(k).map((label) => <option key={label} value={label}>{label}</option>)}
                              </select>
                            </td>
                          )
                        })}
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
            </fieldset>
          )}

          <button type="submit" hidden aria-hidden="true" tabIndex={-1} />
        </form>
        <div className="msb-foot">
          <div className="msb-foot-status">
            <p className="msb-preview" aria-live="polite">{problem ?? summary ?? ''}</p>
            {error && <p className="msb-error" role="alert">{error}</p>}
          </div>
          <button type="button" onClick={() => host.close()}>Cancel</button>
          <button type="button" className="msb-primary" disabled={busy || !!problem} onClick={() => void submit()}>{busy ? 'Building…' : 'Build'}</button>
        </div>
      </div>
    </div>
  )
}
