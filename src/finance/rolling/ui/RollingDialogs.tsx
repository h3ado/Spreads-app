/**
 * Finance › Rolling Forecast dialogs (lazy chunk): Roll Forward One Period (actuals from a range or
 * pasted, a preview of every replaced forecast, keep the horizon) and Re-forecast Drivers (trailing
 * actual growth proposed for growth-rate drivers; only what you tick is applied). The Forecast vs
 * Actual report needs no dialog. Everything from the workbook is rendered as text.
 */
import type { FUniver } from '@univerjs/presets'
import { useId, useMemo, useState, useSyncExternalStore } from 'react'
import { createRoot, type Root } from 'react-dom/client'
import type { KeyedResourceStore } from '../../../util/keyed-resource'
import { Dialog } from '../../../workbook/ui/common'
import '../../../workbook/ui/workbook.css'
import { injectorOf } from '../../blocks/common'
import { listTimelines } from '../../timeline/api'
import { parsePastedActuals, type RollingSettings } from '../model'
import { type ActualsSource, type DriverProposal, type RollPreview, RollingService } from '../service'
import './rolling.css'

export type RollingDialogKind = 'roll' | 'drivers'

export class RollingController {
  readonly service: RollingService
  dialog: RollingDialogKind | null = null
  private root: Root | null = null
  private element: HTMLElement | null = null
  private version = 0
  private readonly listeners = new Set<() => void>()
  private returnFocus: HTMLElement | null = null

  constructor(readonly api: FUniver, store: KeyedResourceStore<RollingSettings>) {
    this.service = new RollingService(injectorOf(api), api, { store })
  }

  readonly subscribe = (listener: () => void) => {
    this.listeners.add(listener)
    return () => this.listeners.delete(listener)
  }

  readonly getVersion = () => this.version

  changed(): void {
    this.version++
    for (const listener of [...this.listeners]) listener()
  }

  unitId(): string {
    const workbook = this.api.getActiveWorkbook()
    if (!workbook) throw new Error('No workbook is open.')
    return workbook.getId()
  }

  open(kind: RollingDialogKind): void {
    if (!this.root) {
      this.element = document.createElement('div')
      this.element.className = 'roll-root'
      document.body.appendChild(this.element)
      this.root = createRoot(this.element)
      this.root.render(<DialogHost controller={this} />)
    }
    if (!this.dialog) this.returnFocus = document.activeElement instanceof HTMLElement ? document.activeElement : null
    this.dialog = kind
    this.changed()
  }

  close = (): void => {
    this.dialog = null
    this.changed()
    const back = this.returnFocus
    this.returnFocus = null
    setTimeout(() => back?.focus?.(), 0)
  }

  notify(content: string, type: 'success' | 'warning' | 'error' = 'success'): void {
    this.api.showMessage({ content, type: type as never, duration: 6000 })
  }

  /** The selection: its sheet and area. */
  selection(): { sheetId: string; startRow: number; endRow: number; startColumn: number; endColumn: number } | null {
    const sheet = this.api.getActiveWorkbook()?.getActiveSheet()
    const range = sheet?.getSelection()?.getActiveRange()?.getRange()
    if (!sheet || !range) return null
    return { sheetId: sheet.getSheetId(), startRow: range.startRow, endRow: range.endRow, startColumn: range.startColumn, endColumn: range.endColumn }
  }

  async report(): Promise<void> {
    const unitId = this.unitId()
    const result = await this.service.buildReport(unitId)
    this.api.getActiveWorkbook()?.getSheetBySheetId(result.sheetId)?.activate()
    this.notify(`Forecast vs Actual: ${result.lines} line${result.lines === 1 ? '' : 's'}, ${result.points} closed period${result.points === 1 ? '' : 's'}.`)
  }

  dispose(): void {
    this.root?.unmount()
    this.element?.remove()
    this.service.dispose()
  }
}

type Props = { controller: RollingController }

function DialogHost({ controller }: Props) {
  useSyncExternalStore(controller.subscribe, controller.getVersion)
  if (controller.dialog === 'roll') return <RollDialog controller={controller} />
  if (controller.dialog === 'drivers') return <DriversDialog controller={controller} />
  return null
}

function useAction(): [string | null, boolean, (action: () => Promise<unknown> | unknown) => Promise<boolean>] {
  const [error, setError] = useState<string | null>(null)
  const [busy, setBusy] = useState(false)
  const run = async (action: () => Promise<unknown> | unknown) => {
    setBusy(true)
    setError(null)
    try {
      await action()
      return true
    } catch (e) {
      setError(e instanceof Error ? e.message : String(e))
      return false
    } finally {
      setBusy(false)
    }
  }
  return [error, busy, run]
}

const num = (v: number | null) => (v === null ? '–' : v.toLocaleString(undefined, { maximumFractionDigits: 2 }))
const pct = (v: number | null) => (v === null ? '–' : `${(v * 100).toFixed(2)}%`)
const col = (c: number) => {
  let n = c + 1
  let out = ''
  while (n > 0) {
    out = String.fromCharCode(65 + ((n - 1) % 26)) + out
    n = Math.floor((n - 1) / 26)
  }
  return out
}
const a1 = (r: { startRow: number; endRow: number; startColumn: number; endColumn: number }) => `${col(r.startColumn)}${r.startRow + 1}:${col(r.endColumn)}${r.endRow + 1}`
const parseRange = (text: string) => {
  const m = /^\$?([A-Z]{1,3})\$?(\d+)(?::\$?([A-Z]{1,3})\$?(\d+))?$/i.exec(text.trim().replace(/^.*!/, ''))
  if (!m) return null
  const c = (s: string) => [...s.toUpperCase()].reduce((n, ch) => n * 26 + ch.charCodeAt(0) - 64, 0) - 1
  const r1 = Number(m[2]) - 1
  const r2 = m[4] ? Number(m[4]) - 1 : r1
  const c1 = c(m[1])
  const c2 = m[3] ? c(m[3]) : c1
  return { startRow: Math.min(r1, r2), endRow: Math.max(r1, r2), startColumn: Math.min(c1, c2), endColumn: Math.max(c1, c2) }
}

function RollDialog({ controller }: Props) {
  const unitId = controller.unitId()
  const timelines = listTimelines(unitId)
  const [timeline, setTimeline] = useState(timelines[0]?.name ?? '')
  const [mode, setMode] = useState<'range' | 'paste'>('range')
  const initial = controller.selection()
  const [range, setRange] = useState(() => ({
    sheetId: initial?.sheetId ?? '',
    labels: initial && initial.endColumn > initial.startColumn ? a1({ ...initial, endColumn: initial.startColumn }) : '',
    values: initial && initial.endColumn > initial.startColumn ? a1({ ...initial, startColumn: initial.endColumn }) : '',
  }))
  const [pasted, setPasted] = useState('')
  const [keep, setKeep] = useState(true)
  const [skip, setSkip] = useState<Set<string>>(new Set())
  const [preview, setPreview] = useState<RollPreview | null>(null)
  const [error, busy, run] = useAction()
  const ids = { timeline: useId(), labels: useId(), values: useId(), paste: useId() }

  const source = (): ActualsSource => {
    if (mode === 'paste') {
      const pairs = parsePastedActuals(pasted)
      if (!pairs.length) throw new Error('Paste one line per actual: a label, a tab (or ; or ,) and a number.')
      return { kind: 'pairs', pairs, description: `Pasted actuals (${pairs.length} lines)` }
    }
    const labels = parseRange(range.labels)
    const values = parseRange(range.values)
    if (!labels || !values || !range.sheetId) throw new Error('Give the labels column and the numbers column as ranges such as A2:A20 and C2:C20 (select them, then Use selection).')
    return { kind: 'range', sheetId: range.sheetId, labels, values }
  }
  const sheetName = useMemo(() => controller.api.getActiveWorkbook()?.getSheetBySheetId(range.sheetId)?.getSheetName() ?? '', [controller, range.sheetId])

  const doPreview = () => run(() => {
    const p = controller.service.preview(unitId, { timeline, source: source() })
    setKeep(p.keepForecast !== null)
    setSkip(new Set())
    setPreview(p)
  })
  const roll = () => run(async () => {
    const p = preview!
    const result = await controller.service.rollForward(unitId, { timeline, source: source(), keepForecast: keep ? (p.keepForecast ?? p.forecastPeriods) : null, skip: [...skip] })
    controller.notify(`${result.periodEnd} is now Actual: ${result.replaced} forecast${result.replaced === 1 ? '' : 's'} replaced and archived${result.extend ? `, one period added (${result.filled} cells filled)` : ''}.`)
    controller.close()
  })

  if (!timelines.length) {
    return (
      <Dialog title="Roll Forward One Period" onClose={controller.close} className="roll-dialog" footer={<button type="button" onClick={controller.close}>Close</button>}>
        <p>This workbook has no timeline. A rolling forecast needs a model on a timeline with actual and forecast periods (Finance › Timeline › Insert Timeline).</p>
      </Dialog>
    )
  }

  return (
    <Dialog
      title="Roll Forward One Period"
      onClose={controller.close}
      className="roll-dialog"
      footer={<>
        <button type="button" onClick={controller.close}>Cancel</button>
        <button type="button" disabled={busy} onClick={doPreview}>Preview</button>
        <button type="button" className="roll-primary" disabled={busy || !preview || preview.lines.length === skip.size} onClick={roll}>Roll forward</button>
      </>}
    >
      <div className="roll-stack">
        <p>The first forecast period becomes Actual: its forecasts are replaced by the actuals you give and kept in the hidden “Forecast archive” sheet for forecast-vs-actual comparison. One undo step.</p>
        {timelines.length > 1 && (
          <div className="roll-field">
            <label htmlFor={ids.timeline}>Timeline</label>
            <select id={ids.timeline} value={timeline} onChange={(e) => { setTimeline(e.target.value); setPreview(null) }}>
              {timelines.map((t) => <option key={t.id} value={t.name}>{t.name}</option>)}
            </select>
          </div>
        )}
        <fieldset className="roll-fieldset">
          <legend>Closing actuals</legend>
          <div className="roll-row" role="radiogroup" aria-label="Where the actuals come from">
            <label className="wb-row"><input type="radio" name="roll-source" checked={mode === 'range'} onChange={() => { setMode('range'); setPreview(null) }} />From a range</label>
            <label className="wb-row"><input type="radio" name="roll-source" checked={mode === 'paste'} onChange={() => { setMode('paste'); setPreview(null) }} />Paste</label>
          </div>
          {mode === 'range' ? (
            <>
              <p className="wb-muted roll-hint">A column of line labels and a column of numbers: any sheet, a query or bank import’s output, or a period column of an SEC financials sheet. Select both columns and use the selection.</p>
              <div className="roll-row">
                <div className="roll-field"><label htmlFor={ids.labels}>Labels</label><input id={ids.labels} value={range.labels} placeholder="A2:A20" onChange={(e) => { setRange({ ...range, labels: e.target.value }); setPreview(null) }} /></div>
                <div className="roll-field"><label htmlFor={ids.values}>Numbers</label><input id={ids.values} value={range.values} placeholder="C2:C20" onChange={(e) => { setRange({ ...range, values: e.target.value }); setPreview(null) }} /></div>
                <button type="button" onClick={() => {
                  const s = controller.selection()
                  if (!s) return
                  setRange({ sheetId: s.sheetId, labels: a1({ ...s, endColumn: s.startColumn }), values: a1({ ...s, startColumn: s.endColumn }) })
                  setPreview(null)
                }}>Use selection</button>
              </div>
              {sheetName && <span className="wb-muted roll-hint">On sheet {sheetName}</span>}
            </>
          ) : (
            <div className="roll-field">
              <label htmlFor={ids.paste}>One line per actual: label, then the number</label>
              <textarea id={ids.paste} rows={5} value={pasted} placeholder={'Revenue\t1,100\nCOGS\t450'} onChange={(e) => { setPasted(e.target.value); setPreview(null) }} />
            </div>
          )}
        </fieldset>
        {preview && (
          <>
            <p><strong>{preview.periodEnd}</strong> (period {preview.period + 1} of {preview.timeline}) becomes Actual. {preview.lines.length} line{preview.lines.length === 1 ? '' : 's'} matched{preview.unusedSource.length ? `; not matched: ${preview.unusedSource.slice(0, 8).join(', ')}${preview.unusedSource.length > 8 ? '…' : ''}` : ''}.</p>
            <div className="roll-scroll">
              <table className="wb-table roll-table">
                <thead><tr><th scope="col">Replace</th><th scope="col">Line</th><th scope="col">Sheet</th><th scope="col">Forecast</th><th scope="col">Actual</th><th scope="col">Difference</th></tr></thead>
                <tbody>
                  {preview.lines.map((line) => (
                    <tr key={line.key}>
                      <td><input type="checkbox" aria-label={`Replace ${line.label}`} checked={!skip.has(line.key)} onChange={(e) => setSkip((set) => {
                        const next = new Set(set)
                        if (e.target.checked) next.delete(line.key)
                        else next.add(line.key)
                        return next
                      })} /></td>
                      <td>{line.label}</td>
                      <td>{line.sheetName}</td>
                      <td className="roll-num">{num(line.forecast)}</td>
                      <td className="roll-num">{num(line.actual)}</td>
                      <td className="roll-num">{line.forecast === null || line.actual === null ? '–' : num(line.actual - line.forecast)}</td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
            <label className="wb-row">
              <input type="checkbox" checked={keep} onChange={(e) => setKeep(e.target.checked)} />
              Keep {preview.keepForecast ?? preview.forecastPeriods} forecast periods: add one period at the end, filled from the last column’s formulas
            </label>
          </>
        )}
        <div className="wb-error" role="alert">{error ?? ''}</div>
      </div>
    </Dialog>
  )
}

function DriversDialog({ controller }: Props) {
  const unitId = controller.unitId()
  const [periods, setPeriods] = useState(3)
  const [proposals, setProposals] = useState<DriverProposal[] | null>(null)
  const [chosen, setChosen] = useState<Set<string>>(new Set())
  const [error, busy, run] = useAction()
  const periodsId = useId()
  const find = () => run(() => {
    const list = controller.service.driverProposals(unitId, { periods })
    setProposals(list)
    setChosen(new Set())
  })
  const apply = () => run(async () => {
    const n = await controller.service.applyProposals(unitId, (proposals ?? []).filter((p) => chosen.has(p.key)))
    controller.notify(`${n} growth driver${n === 1 ? '' : 's'} updated from trailing actuals.`)
    controller.close()
  })
  return (
    <Dialog
      title="Re-forecast Drivers"
      onClose={controller.close}
      className="roll-dialog"
      footer={<>
        <button type="button" onClick={controller.close}>Cancel</button>
        <button type="button" className="roll-primary" disabled={busy || !chosen.size} onClick={apply}>Apply {chosen.size || ''} selected</button>
      </>}
    >
      <div className="roll-stack">
        <p>Lines forecast as “previous period × (1 + growth rate)”: the growth the actuals showed over the last periods is proposed as the rate for the next forecast period. Nothing changes unless you tick a proposal and apply it.</p>
        <div className="roll-row">
          <div className="roll-field"><label htmlFor={periodsId}>Trailing periods</label><input id={periodsId} type="number" min={1} max={24} value={periods} onChange={(e) => setPeriods(Math.max(1, Math.min(24, Number(e.target.value) || 1)))} /></div>
          <button type="button" disabled={busy} onClick={find}>Find proposals</button>
        </div>
        {proposals && !proposals.length && <p className="wb-muted">No growth-rate drivers found in the first forecast period (or not enough actual periods).</p>}
        {proposals && proposals.length > 0 && (
          <table className="wb-table roll-table">
            <thead><tr><th scope="col">Apply</th><th scope="col">Line</th><th scope="col">Driver</th><th scope="col">Now</th><th scope="col">Proposed</th><th scope="col">Basis</th></tr></thead>
            <tbody>
              {proposals.map((p) => (
                <tr key={p.key}>
                  <td><input type="checkbox" aria-label={`Apply the proposal for ${p.line}`} checked={chosen.has(p.key)} onChange={(e) => setChosen((set) => {
                    const next = new Set(set)
                    if (e.target.checked) next.add(p.key)
                    else next.delete(p.key)
                    return next
                  })} /></td>
                  <td>{p.line}</td>
                  <td>{p.driver}</td>
                  <td className="roll-num">{pct(p.current)}</td>
                  <td className="roll-num">{pct(p.suggested)}</td>
                  <td>{p.basis}</td>
                </tr>
              ))}
            </tbody>
          </table>
        )}
        <div className="wb-error" role="alert">{error ?? ''}</div>
      </div>
    </Dialog>
  )
}
