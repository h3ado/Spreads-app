/**
 * The Insert Timeline / Edit Timeline dialog (Finance › Timeline, lazy chunk). Everything from
 * the workbook is rendered as text. Changes go through the service (one undo step each).
 */
import type { FUniver } from '@univerjs/presets'
import { useMemo, useState, useSyncExternalStore } from 'react'
import { createRoot, type Root } from 'react-dom/client'
import { useEscapeToClose } from '../../../app/use-escape'
import { columnName, parseCell } from '../../../io/a1'
import { HEADER_HEIGHT } from '../header'
import type { TimelineDialogMode } from '../index'
import { MAX_PERIODS, PERIODICITIES, PERIODICITY_LABEL, type Periodicity, type Timeline, type TimelineInput } from '../model'
import { computePeriods, equivalentCount, isoOf, periodProblem } from '../periods'
import type { TimelineService } from '../service'
import './timeline.css'

export class TimelineDialogHost {
  private root: Root | null = null
  private element: HTMLElement | null = null
  private open = false
  mode: TimelineDialogMode = 'insert'
  /** Bumped on every show, so the form starts from the workbook's current state. */
  session = 0
  private version = 0
  private readonly listeners = new Set<() => void>()
  private returnFocus: HTMLElement | null = null

  constructor(readonly api: FUniver, readonly service: TimelineService) {}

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

  show(mode: TimelineDialogMode): void {
    if (!this.root) {
      this.element = document.createElement('div')
      document.body.appendChild(this.element)
      this.root = createRoot(this.element)
      this.root.render(<Host host={this} />)
    }
    if (!this.open) this.returnFocus = document.activeElement instanceof HTMLElement ? document.activeElement : null
    this.open = true
    this.mode = mode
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

function Host({ host }: { host: TimelineDialogHost }) {
  useSyncExternalStore(host.subscribe, host.getVersion)
  return host.isOpen() ? <TimelineDialog key={host.session} host={host} /> : null
}

interface Draft {
  id: string
  name: string
  anchor: string
  firstPeriodStart: string
  periodicity: Periodicity
  count: string
  fiscalYearEndMonth: string
  stubStart: string
  stubEnd: string
  actualsThrough: string
  shiftColumns: boolean
}

const MONTH_NAMES = ['January', 'February', 'March', 'April', 'May', 'June', 'July', 'August', 'September', 'October', 'November', 'December']
const UNIT: Record<Periodicity, [string, string]> = { month: ['month', 'months'], quarter: ['quarter', 'quarters'], half: ['half year', 'half years'], year: ['year', 'years'] }

const draftOf = (timeline: Timeline): Draft => ({
  id: timeline.id,
  name: timeline.name,
  anchor: `${columnName(timeline.anchor.column)}${timeline.anchor.row + 1}`,
  firstPeriodStart: timeline.firstPeriodStart,
  periodicity: timeline.periodicity,
  count: String(timeline.count),
  fiscalYearEndMonth: String(timeline.fiscalYearEndMonth),
  stubStart: timeline.stubStart ?? '',
  stubEnd: timeline.stubEnd ?? '',
  actualsThrough: timeline.actualsThrough ?? '',
  shiftColumns: false,
})

function TimelineDialog({ host }: { host: TimelineDialogHost }) {
  const { api, service, mode } = host
  useEscapeToClose(() => host.close())
  const workbook = api.getActiveWorkbook()
  const unitId = workbook?.getId() ?? ''
  const sheet = workbook?.getActiveSheet()
  const timelines = unitId ? service.list(unitId) : []
  const [error, setError] = useState<string | null>(null)
  const [busy, setBusy] = useState(false)
  const [draft, setDraft] = useState<Draft | null>(() => {
    if (mode === 'edit') {
      const sheetId = sheet?.getSheetId()
      const preferred = timelines.find((t) => t.sheetId === sheetId) ?? timelines[0]
      return preferred ? draftOf(preferred) : null
    }
    const cell = sheet?.getSelection()?.getCurrentCell()
    const taken = new Set(timelines.map((t) => t.name.toUpperCase()))
    let name = 'Main'
    for (let n = 2; taken.has(name.toUpperCase()); n++) name = `Main${n}`
    return {
      id: '',
      name,
      anchor: cell ? `${columnName(cell.actualColumn)}${cell.actualRow + 1}` : 'A1',
      firstPeriodStart: `${new Date().getFullYear()}-01-01`,
      periodicity: 'month',
      count: '12',
      fiscalYearEndMonth: '12',
      stubStart: '',
      stubEnd: '',
      actualsThrough: '',
      shiftColumns: false,
    }
  })
  const original = draft?.id ? timelines.find((t) => t.id === draft.id) ?? null : null

  const input = useMemo((): TimelineInput | string => {
    if (!draft) return 'There is no timeline to edit.'
    const anchor = parseCell(draft.anchor.trim().toUpperCase())
    if (!anchor) return 'Enter the top-left cell of the header block, such as B2.'
    const count = Number(draft.count)
    if (!Number.isInteger(count) || count < 1 || count > MAX_PERIODS) return `The number of periods must be a whole number from 1 to ${MAX_PERIODS}.`
    const value: TimelineInput = {
      name: draft.name.trim(),
      sheetId: original?.sheetId ?? sheet?.getSheetId() ?? '',
      anchor: original?.anchor ?? anchor,
      firstPeriodStart: draft.firstPeriodStart,
      periodicity: draft.periodicity,
      count,
      fiscalYearEndMonth: Number(draft.fiscalYearEndMonth),
      ...(draft.stubStart ? { stubStart: draft.stubStart } : {}),
      ...(draft.stubEnd ? { stubEnd: draft.stubEnd } : {}),
      ...(draft.actualsThrough ? { actualsThrough: draft.actualsThrough } : {}),
    }
    return periodProblem(value) ?? value
  }, [draft, original, sheet])

  const preview = useMemo(() => {
    if (typeof input === 'string') return null
    const periods = computePeriods(input)
    const first = periods[0]
    const last = periods[periods.length - 1]
    const actual = periods.filter((p) => p.actual).length
    const unit = UNIT[input.periodicity][periods.length === 1 ? 0 : 1]
    const block = `${columnName(input.anchor.column)}${input.anchor.row + 1}:${columnName(input.anchor.column + input.count)}${input.anchor.row + HEADER_HEIGHT}`
    const years = first.fiscalYear === last.fiscalYear ? `FY${first.fiscalYear}` : `FY${first.fiscalYear}–FY${last.fiscalYear}`
    return `${periods.length} ${unit} from ${isoOf(first.start)} to ${isoOf(last.end)} (${years}); ${actual} actual, ${periods.length - actual} forecast. Header block ${block}.`
  }, [input])

  const set = (patch: Partial<Draft>) => {
    setError(null)
    setDraft((current) => (current ? { ...current, ...patch } : current))
  }

  const changePeriodicity = (periodicity: Periodicity) => {
    if (!draft) return
    const count = Number(draft.count)
    // Keep the same span: 8 quarters become 24 months.
    set({ periodicity, ...(Number.isInteger(count) && count > 0 ? { count: String(Math.min(MAX_PERIODS, equivalentCount(count, draft.periodicity, periodicity))) } : {}) })
  }

  const submit = async () => {
    if (typeof input === 'string') {
      setError(input)
      return
    }
    const problem = service.problem(unitId, input, original?.id)
    if (problem) {
      setError(problem)
      return
    }
    setBusy(true)
    try {
      if (original) await service.update(unitId, original.id, input, { shiftColumns: draft?.shiftColumns })
      else await service.insert(unitId, input)
      host.close()
    } catch (reason) {
      setError(reason instanceof Error ? reason.message : String(reason))
    } finally {
      setBusy(false)
    }
  }

  const remove = async () => {
    if (!original) return
    setBusy(true)
    try {
      await service.remove(unitId, original.id, { clearHeader: true })
      host.close()
    } catch (reason) {
      setError(reason instanceof Error ? reason.message : String(reason))
    } finally {
      setBusy(false)
    }
  }

  const title = mode === 'edit' ? 'Edit Timeline' : 'Insert Timeline'
  const countChanged = !!original && typeof input !== 'string' && input.count !== original.count
  const delta = countChanged && typeof input !== 'string' ? input.count - original!.count : 0

  return (
    <div className="tl-overlay" role="presentation" onMouseDown={(event) => event.target === event.currentTarget && host.close()}>
      <div className="tl-dialog" role="dialog" aria-modal="true" aria-labelledby="tl-title">
        <div className="tl-head">
          <h2 id="tl-title">{title}</h2>
          <button type="button" className="tl-close" aria-label="Close" onClick={() => host.close()}>×</button>
        </div>
        {!draft ? (
          <div className="tl-body">
            <p className="tl-wide tl-muted">This workbook has no timeline yet. Use Finance › Insert Timeline… first.</p>
          </div>
        ) : (
          <form className="tl-body" aria-label={title} onSubmit={(event) => { event.preventDefault(); void submit() }}>
            {mode === 'edit' && timelines.length > 1 && (
              <label className="tl-field tl-wide">
                <span>Timeline</span>
                <select value={draft.id} onChange={(event) => { const t = timelines.find((x) => x.id === event.target.value); if (t) { setError(null); setDraft(draftOf(t)) } }}>
                  {timelines.map((t) => <option key={t.id} value={t.id}>{t.name}</option>)}
                </select>
              </label>
            )}
            <label className="tl-field">
              <span>Name</span>
              <input type="text" value={draft.name} maxLength={31} onChange={(event) => set({ name: event.target.value })} />
            </label>
            <label className="tl-field">
              <span>Top-left cell</span>
              <input type="text" value={draft.anchor} readOnly={mode === 'edit'} aria-readonly={mode === 'edit'} maxLength={10} onChange={(event) => set({ anchor: event.target.value })} />
            </label>
            <label className="tl-field">
              <span>First period starts</span>
              <input type="date" value={draft.firstPeriodStart} onChange={(event) => set({ firstPeriodStart: event.target.value })} />
            </label>
            <label className="tl-field">
              <span>Period length</span>
              <select value={draft.periodicity} onChange={(event) => changePeriodicity(event.target.value as Periodicity)}>
                {PERIODICITIES.map((p) => <option key={p} value={p}>{PERIODICITY_LABEL[p]}</option>)}
              </select>
            </label>
            <label className="tl-field">
              <span>Number of periods</span>
              <input type="number" min={1} max={MAX_PERIODS} step={1} value={draft.count} onChange={(event) => set({ count: event.target.value })} />
            </label>
            <label className="tl-field">
              <span>Fiscal year ends</span>
              <select value={draft.fiscalYearEndMonth} onChange={(event) => set({ fiscalYearEndMonth: event.target.value })}>
                {MONTH_NAMES.map((month, i) => <option key={month} value={String(i + 1)}>{month}</option>)}
              </select>
            </label>
            <label className="tl-field">
              <span>Actuals through (optional)</span>
              <input type="date" value={draft.actualsThrough} onChange={(event) => set({ actualsThrough: event.target.value })} />
            </label>
            <label className="tl-field">
              <span>Stub start (optional)</span>
              <input type="date" value={draft.stubStart} onChange={(event) => set({ stubStart: event.target.value })} />
            </label>
            <label className="tl-field">
              <span>Stub end (optional)</span>
              <input type="date" value={draft.stubEnd} onChange={(event) => set({ stubEnd: event.target.value })} />
            </label>
            {countChanged && (
              <label className="tl-check tl-wide">
                <input type="checkbox" checked={draft.shiftColumns} onChange={(event) => set({ shiftColumns: event.target.checked })} />
                <span>
                  {delta > 0 ? `Insert ${delta} whole column${delta === 1 ? '' : 's'}` : `Delete ${-delta} whole column${delta === -1 ? '' : 's'}`} at the right end of the timeline, so cells to its right move with it (formulas keep pointing at the same cells). Otherwise only the header rows beside it are {delta > 0 ? 'written over' : 'cleared'}.
                </span>
              </label>
            )}
            <p className="tl-preview tl-wide" aria-live="polite">{preview ?? (typeof input === 'string' ? input : '')}</p>
            {error && <p className="tl-error tl-wide" role="alert">{error}</p>}
            <p className="tl-muted tl-wide">Formulas under the header read their column’s period: =PERIOD.DAYS(), =PERIOD.FLAG("forecast"), =FY(). The rows also have names, such as TL_{draft.name || 'Main'}_Days.</p>
            <button type="submit" hidden aria-hidden="true" tabIndex={-1} />
          </form>
        )}
        <div className="tl-foot">
          {original && <button type="button" className="tl-danger" disabled={busy} onClick={() => void remove()}>Delete timeline</button>}
          <button type="button" onClick={() => host.close()}>Cancel</button>
          {draft && <button type="button" className="tl-primary" disabled={busy || typeof input === 'string'} onClick={() => void submit()}>{mode === 'edit' ? 'Apply' : 'Insert'}</button>}
        </div>
      </div>
    </div>
  )
}
