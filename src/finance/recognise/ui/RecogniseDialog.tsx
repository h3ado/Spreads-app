/**
 * Recognise Model Structure: the review dialog (lazy chunk). Everything found is listed with its
 * confidence; the user unticks or corrects it (header row, period columns, dates, block ranges)
 * and applies it as ONE undo step. Workbook text is rendered as React text only.
 */
import type { FUniver } from '@univerjs/presets'
import { useId, useMemo, useState, useSyncExternalStore } from 'react'
import { createRoot, type Root } from 'react-dom/client'
import { Dialog } from '../../../workbook/ui/common'
import '../../../workbook/ui/workbook.css'
import { PERIODICITIES, type Periodicity, PERIODICITY_LABEL } from '../../timeline/model'
import { dayOf } from '../../timeline/periods'
import { type ApplyResult, applyRecognition, readRecogniseView } from '../apply'
import { areaAddress, BLOCK_LABEL, type BlockKind, COLOUR_ISSUE_LABEL, type DetectedBlock, type DetectedTimeline, detectTimelineAt, type Recognition, recogniseModel, type RecogniseWorkbook } from '../detect'
import type { RecognitionChoice } from '../plan'
import './recognise.css'

export class RecogniseController {
  open_ = false
  view: RecogniseWorkbook | null = null
  recognition: Recognition | null = null
  error: string | null = null
  private root: Root | null = null
  private element: HTMLElement | null = null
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

  unitId(): string {
    const workbook = this.api.getActiveWorkbook()
    if (!workbook) throw new Error('No workbook is open.')
    return workbook.getId()
  }

  /** Reads the workbook and recognises its structure (no dialog). */
  recognise(): Recognition {
    this.view = readRecogniseView(this.api, this.unitId())
    this.recognition = recogniseModel(this.view)
    return this.recognition
  }

  open(): void {
    try {
      this.recognise()
      this.error = null
    } catch (error) {
      this.recognition = null
      this.error = error instanceof Error ? error.message : String(error)
    }
    if (!this.root) {
      this.element = document.createElement('div')
      this.element.className = 'mdl-root'
      document.body.appendChild(this.element)
      this.root = createRoot(this.element)
      this.root.render(<Host controller={this} />)
    }
    if (!this.open_) this.returnFocus = document.activeElement instanceof HTMLElement ? document.activeElement : null
    this.open_ = true
    this.changed()
  }

  close = (): void => {
    this.open_ = false
    this.changed()
    const back = this.returnFocus
    this.returnFocus = null
    setTimeout(() => back?.focus?.(), 0)
  }

  /** The header read again at a row and columns the user gave. */
  redetect(t: DetectedTimeline, row: number, first: number, last: number): DetectedTimeline | null {
    const sheet = this.view?.sheets.find((s) => s.id === t.sheetId)
    if (!this.view || !sheet) return null
    const found = detectTimelineAt(this.view, sheet, row, { first, last })
    return found ? { ...found, name: t.name } : null
  }

  /** Applies the choice as one undo step; the full recognition is what the report and colouring use. */
  async apply(choice: RecognitionChoice): Promise<ApplyResult> {
    if (!this.recognition) throw new Error('Nothing was recognised.')
    const result = await applyRecognition(this.api, this.unitId(), this.recognition, choice)
    this.api.showMessage({
      content: `Model structure recognised: ${result.timelines.length} timeline${result.timelines.length === 1 ? '' : 's'}, ${result.names.length} name${result.names.length === 1 ? '' : 's'}${result.coloured ? `, ${result.coloured} cells coloured` : ''}${result.reportSheetId ? ', Model Map sheet added' : ''}. Undo removes it all.${result.skippedNames.length ? ` Names already used for something else were left alone: ${result.skippedNames.join(', ')}.` : ''}`,
      type: 'success' as never,
      duration: 8000,
    })
    return result
  }

  /** Everything ticked, as the dialog proposes it (tests and the automation handle). */
  defaultChoice(): RecognitionChoice {
    const r = this.recognition ?? this.recognise()
    return { timelines: r.timelines.filter((t) => t.adoptable), blocks: r.blocks, lines: r.lines, scalarInputs: r.scalarInputs, colourInputs: false, report: true }
  }

  dispose(): void {
    this.root?.unmount()
    this.element?.remove()
    this.root = null
  }
}

function Host({ controller }: { controller: RecogniseController }) {
  useSyncExternalStore(controller.subscribe, controller.getVersion)
  if (!controller.open_) return null
  if (!controller.recognition) {
    return (
      <Dialog title="Recognise Model Structure" onClose={controller.close} className="mdl-dialog" footer={<button type="button" onClick={controller.close}>Close</button>}>
        <p>{controller.error ?? 'Nothing to recognise.'}</p>
      </Dialog>
    )
  }
  return <ReviewDialog controller={controller} recognition={controller.recognition} key={controller.getVersion()} />
}

const pct = (n: number) => `${Math.round(n * 100)}%`
const letters = (c: number) => {
  let n = c + 1
  let out = ''
  while (n > 0) {
    out = String.fromCharCode(65 + ((n - 1) % 26)) + out
    n = Math.floor((n - 1) / 26)
  }
  return out
}
const columnOf = (text: string): number | null => (/^[A-Za-z]{1,3}$/.test(text.trim()) ? [...text.trim().toUpperCase()].reduce((n, ch) => n * 26 + ch.charCodeAt(0) - 64, 0) - 1 : null)
const parseArea = (text: string) => {
  const m = /^\$?([A-Z]{1,3})\$?(\d+):\$?([A-Z]{1,3})\$?(\d+)$/i.exec(text.trim().replace(/^.*!/, ''))
  if (!m) return null
  const c1 = columnOf(m[1])!
  const c2 = columnOf(m[3])!
  const r1 = Number(m[2]) - 1
  const r2 = Number(m[4]) - 1
  return { startRow: Math.min(r1, r2), endRow: Math.max(r1, r2), startColumn: Math.min(c1, c2), endColumn: Math.max(c1, c2) }
}
const MONTH_NAMES = ['January', 'February', 'March', 'April', 'May', 'June', 'July', 'August', 'September', 'October', 'November', 'December']

interface TimelineRow { include: boolean; t: DetectedTimeline; row: string; first: string; last: string; note: string | null }
interface BlockRow { include: boolean; b: DetectedBlock; range: string }

function ReviewDialog({ controller, recognition: r }: { controller: RecogniseController; recognition: Recognition }) {
  const id = useId()
  const [timelines, setTimelines] = useState<TimelineRow[]>(() => r.timelines.map((t) => ({ include: t.adoptable, t, row: String(t.headerRow + 1), first: letters(t.columns[0]), last: letters(t.columns[t.columns.length - 1]), note: t.adoptable ? null : 'The header starts in column A: there is no column for row labels.' })))
  const [blocks, setBlocks] = useState<BlockRow[]>(() => r.blocks.map((b) => ({ include: true, b, range: areaAddress(b.area, 'x').replace(/^x!/, '') })))
  const [lines, setLines] = useState(() => new Set(r.lines.map((l) => l.name)))
  const [scalars, setScalars] = useState(() => new Set(r.scalarInputs.map((s) => s.name)))
  const [colour, setColour] = useState(false)
  const [report, setReport] = useState(true)
  const [busy, setBusy] = useState(false)
  const [error, setError] = useState<string | null>(null)
  const sheetName = useMemo(() => new Map((controller.view?.sheets ?? []).map((s) => [s.id, s.name])), [controller.view])
  const name = (sheetId: string) => sheetName.get(sheetId) ?? sheetId

  const setTimeline = (i: number, change: Partial<TimelineRow>) => setTimelines((list) => list.map((row, j) => (j === i ? { ...row, ...change } : row)))
  const setT = (i: number, change: Partial<DetectedTimeline>) => setTimelines((list) => list.map((row, j) => (j === i ? { ...row, t: { ...row.t, ...change } } : row)))
  const reread = (i: number) => {
    const row = timelines[i]
    const header = Number(row.row) - 1
    const first = columnOf(row.first)
    const last = columnOf(row.last)
    if (!Number.isInteger(header) || header < 0 || first === null || last === null || last < first) {
      setTimeline(i, { note: 'Give a row number and the first and last period columns (letters).' })
      return
    }
    const found = controller.redetect(row.t, header, first, last)
    if (found) setTimeline(i, { t: found, note: `Read again: ${found.reasons[0]}` })
    else {
      const columns = Array.from({ length: last - first + 1 }, (_, k) => first + k)
      setTimeline(i, { t: { ...row.t, headerRow: header, columns, count: columns.length, labels: columns.map(letters), adoptable: first >= 1 }, note: `Row ${header + 1} has no period headers in ${letters(first)}–${letters(last)}: the dates below are used as set.` })
    }
  }

  const apply = async () => {
    setError(null)
    const chosenTimelines: DetectedTimeline[] = []
    for (const row of timelines) {
      if (!row.include) continue
      if (!row.t.adoptable || row.t.columns[0] < 1) return setError(`${row.t.sheetName}: the period columns must start in column B or later.`)
      if (dayOf(row.t.firstPeriodStart) === null) return setError(`${row.t.sheetName}: the first period start is not a date (YYYY-MM-DD).`)
      if (row.t.actualsThrough && dayOf(row.t.actualsThrough) === null) return setError(`${row.t.sheetName}: "actuals through" is not a date (YYYY-MM-DD).`)
      chosenTimelines.push(row.t)
    }
    const chosenBlocks: DetectedBlock[] = []
    for (const row of blocks) {
      if (!row.include) continue
      const area = parseArea(row.range)
      if (!area) return setError(`${row.b.name}: give the range as A1:K20.`)
      chosenBlocks.push({ ...row.b, area: { ...row.b.area, ...area } })
    }
    setBusy(true)
    try {
      await controller.apply({
        timelines: chosenTimelines,
        blocks: chosenBlocks,
        lines: r.lines.filter((l) => lines.has(l.name)),
        scalarInputs: r.scalarInputs.filter((s) => scalars.has(s.name)),
        colourInputs: colour,
        report,
      })
      controller.close()
    } catch (e) {
      setError(e instanceof Error ? e.message : String(e))
    } finally {
      setBusy(false)
    }
  }

  const toggle = (set: Set<string>, key: string, on: boolean) => {
    const next = new Set(set)
    if (on) next.add(key)
    else next.delete(key)
    return next
  }
  const inputs = r.inputs.reduce((n, s) => n + s.inputs, 0)

  return (
    <Dialog
      title="Recognise Model Structure"
      onClose={controller.close}
      className="mdl-dialog"
      footer={<>
        <button type="button" onClick={controller.close}>Cancel</button>
        <button type="button" className="mdl-primary" disabled={busy} onClick={() => void apply()}>Apply</button>
      </>}
    >
      <div className="mdl-stack">
        <p>What this model seems to be made of. Untick or correct anything before applying; nothing in the model’s own cells is rewritten (unless you tick input colouring), and one Undo removes it all.</p>

        <section aria-labelledby={`${id}-tl`}>
          <h3 id={`${id}-tl`}>Timelines ({timelines.length})</h3>
          {!timelines.length && <p className="wb-muted">No period header rows found (years, FY2025, Q1 2025, Jan-25 or dates across a row).</p>}
          {timelines.map((row, i) => (
            <fieldset key={row.t.sheetId} className="mdl-card">
              <legend>
                <label className="wb-row"><input type="checkbox" checked={row.include} disabled={!row.t.adoptable && row.t.columns[0] < 1} onChange={(e) => setTimeline(i, { include: e.target.checked })} /> {row.t.sheetName}: timeline “{row.t.name}”</label>
                <span className="mdl-conf" title="Confidence">{pct(row.t.confidence)}</span>
              </legend>
              <div className="mdl-row">
                <label>Header row <input aria-label={`Header row of ${row.t.sheetName}`} className="mdl-short" value={row.row} onChange={(e) => setTimeline(i, { row: e.target.value })} /></label>
                <label>Period columns <input aria-label={`First period column of ${row.t.sheetName}`} className="mdl-short" value={row.first} onChange={(e) => setTimeline(i, { first: e.target.value })} /></label>
                <label>to <input aria-label={`Last period column of ${row.t.sheetName}`} className="mdl-short" value={row.last} onChange={(e) => setTimeline(i, { last: e.target.value })} /></label>
                <button type="button" onClick={() => reread(i)}>Read again</button>
              </div>
              <div className="mdl-row">
                <label>Periods
                  <select aria-label={`Periodicity of ${row.t.sheetName}`} value={row.t.periodicity} onChange={(e) => setT(i, { periodicity: e.target.value as Periodicity })}>
                    {PERIODICITIES.map((p) => <option key={p} value={p}>{PERIODICITY_LABEL[p]}</option>)}
                  </select>
                </label>
                <label>First period starts <input aria-label={`First period start of ${row.t.sheetName}`} className="mdl-date" value={row.t.firstPeriodStart} onChange={(e) => setT(i, { firstPeriodStart: e.target.value })} /></label>
                <label>Year ends
                  <select aria-label={`Fiscal year end of ${row.t.sheetName}`} value={row.t.fiscalYearEndMonth} onChange={(e) => setT(i, { fiscalYearEndMonth: Number(e.target.value) })}>
                    {MONTH_NAMES.map((m, k) => <option key={m} value={k + 1}>{m}</option>)}
                  </select>
                </label>
                <label>Actuals through <input aria-label={`Actuals through of ${row.t.sheetName}`} className="mdl-date" placeholder="none" value={row.t.actualsThrough ?? ''} onChange={(e) => setT(i, { actualsThrough: e.target.value.trim() || undefined })} /></label>
              </div>
              <p className="wb-muted mdl-small">{row.t.count} periods, “{row.t.labels[0]}” … “{row.t.labels[row.t.labels.length - 1]}”. {row.t.reasons.slice(1).join('. ')}</p>
              {row.note && <p className="mdl-small" role="status">{row.note}</p>}
            </fieldset>
          ))}
        </section>

        <section aria-labelledby={`${id}-in`}>
          <h3 id={`${id}-in`}>Inputs and calculations</h3>
          <table className="wb-table mdl-table">
            <thead><tr><th scope="col">Sheet</th><th scope="col">Inputs</th><th scope="col">Formulas</th><th scope="col">Links</th><th scope="col">Inputs in blue</th></tr></thead>
            <tbody>{r.inputs.map((s) => <tr key={s.sheetId}><td>{s.sheetName}</td><td className="mdl-num">{s.inputs}</td><td className="mdl-num">{s.formulas}</td><td className="mdl-num">{s.links}</td><td className="mdl-num">{s.blueInputs}</td></tr>)}</tbody>
          </table>
          <p className="mdl-small">{r.convention.inputsBlue ? `Colour convention found (${pct(r.convention.blueShare)} of ${inputs} inputs are blue). ${r.colourIssues.length ? `${r.colourIssues.length} cell${r.colourIssues.length === 1 ? ' breaks' : 's break'} it:` : 'Every cell follows it.'}` : `No colour convention found: ${pct(r.convention.blueShare)} of ${inputs} inputs are blue.`}</p>
          {r.colourIssues.length > 0 && (
            <ul className="mdl-issues">
              {r.colourIssues.slice(0, 12).map((c, i) => <li key={i}>{name(c.sheetId)}!{letters(c.column)}{c.row + 1}: {COLOUR_ISSUE_LABEL[c.kind]}</li>)}
              {r.colourIssues.length > 12 && <li>… and {r.colourIssues.length - 12} more (all listed on the Model Map sheet)</li>}
            </ul>
          )}
          <label className="wb-row"><input type="checkbox" checked={colour} onChange={(e) => setColour(e.target.checked)} /> Apply input colouring: inputs blue, formulas black, links to other sheets green</label>
          {r.scalarInputs.length > 0 && (
            <details>
              <summary>Name {scalars.size} of {r.scalarInputs.length} single-cell inputs (scenarios pick inputs by name)</summary>
              <ul className="mdl-list">
                {r.scalarInputs.map((s) => <li key={s.name}><label className="wb-row"><input type="checkbox" checked={scalars.has(s.name)} onChange={(e) => setScalars((set) => toggle(set, s.name, e.target.checked))} /> {s.name} = {name(s.sheetId)}!{letters(s.column)}{s.row + 1} ({s.label}: {s.value})</label></li>)}
              </ul>
            </details>
          )}
        </section>

        <section aria-labelledby={`${id}-bl`}>
          <h3 id={`${id}-bl`}>Blocks ({blocks.length})</h3>
          {!blocks.length && <p className="wb-muted">No income statement, balance sheet, cash flow or valuation block found by its labels.</p>}
          {blocks.length > 0 && (
            <table className="wb-table mdl-table">
              <thead><tr><th scope="col">Use</th><th scope="col">Name</th><th scope="col">Kind</th><th scope="col">Sheet</th><th scope="col">Range</th><th scope="col">Subtotals</th><th scope="col">Confidence</th></tr></thead>
              <tbody>
                {blocks.map((row, i) => (
                  <tr key={row.b.name}>
                    <td><input type="checkbox" aria-label={`Use ${row.b.name}`} checked={row.include} onChange={(e) => setBlocks((list) => list.map((x, j) => (j === i ? { ...x, include: e.target.checked } : x)))} /></td>
                    <td>{row.b.name}</td>
                    <td>
                      <select aria-label={`Kind of ${row.b.name}`} value={row.b.kind} onChange={(e) => setBlocks((list) => list.map((x, j) => (j === i ? { ...x, b: { ...x.b, kind: e.target.value as BlockKind } } : x)))}>
                        {(Object.keys(BLOCK_LABEL) as BlockKind[]).map((k) => <option key={k} value={k}>{BLOCK_LABEL[k]}</option>)}
                      </select>
                    </td>
                    <td>{name(row.b.area.sheetId)}</td>
                    <td><input aria-label={`Range of ${row.b.name}`} className="mdl-range" value={row.range} onChange={(e) => setBlocks((list) => list.map((x, j) => (j === i ? { ...x, range: e.target.value } : x)))} /></td>
                    <td>{row.b.subtotals.map((s) => s.row + 1).join(', ') || '–'}</td>
                    <td className="mdl-num" title={row.b.evidence.join('; ')}>{pct(row.b.confidence)}</td>
                  </tr>
                ))}
              </tbody>
            </table>
          )}
        </section>

        <section aria-labelledby={`${id}-ln`}>
          <h3 id={`${id}-ln`}>Key lines and outputs ({r.lines.length})</h3>
          {!r.lines.length && <p className="wb-muted">None found.</p>}
          <ul className="mdl-list mdl-columns">
            {r.lines.map((l) => (
              <li key={l.name}><label className="wb-row"><input type="checkbox" checked={lines.has(l.name)} onChange={(e) => setLines((set) => toggle(set, l.name, e.target.checked))} /> {l.name}: “{l.label}”, {areaAddress(l.area, name(l.area.sheetId))}{l.kind === 'output' ? ' (output)' : ''}</label></li>
            ))}
          </ul>
          <p className="mdl-small">Checks this enables: balance {r.checks.balance ? 'yes' : 'no'}, cash tie {r.checks.cash ? 'yes' : 'no'}, forecast hard-codes {r.checks.forecastColumns ? 'yes' : 'no'} (Finance › Model › Check Model).</p>
        </section>

        <label className="wb-row"><input type="checkbox" checked={report} onChange={(e) => setReport(e.target.checked)} /> Add a “Model Map” sheet listing all of this</label>
        <div className="wb-error" role="alert">{error ?? ''}</div>
      </div>
    </Dialog>
  )
}
