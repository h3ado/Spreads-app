/**
 * Finance › Interest on Average Balance…: pick the closing-balance row, the opening balance
 * (a row, or the previous period's closing), the interest row, the rate and the period
 * columns (a timeline, or a first and last column). Writes breaker-wrapped interest formulas
 * and, if the user leaves the box ticked, turns on iterative calculation — one undo step.
 * Everything read from the workbook is rendered as text.
 */
import { useMemo, useState } from 'react'
import { columnLabel } from '../../../audit/formula/parse'
import { useEscapeToClose } from '../../../app/use-escape'
import { columnName, columnIndex } from '../../../io/a1'
import { listTimelines, resolveTimeline } from '../../timeline/api'
import { findBreaker } from '../breaker'
import { DAY_COUNT_LABEL, type DayCount, guessRows, type InterestPlan, interestFormula, ITERATION_DEFAULTS, planProblem } from '../interest'
import type { CircularityController } from '../runtime'

interface Draft {
  closeRow: string
  openMode: 'row' | 'previous'
  openRow: string
  interestRow: string
  rate: string
  columnsMode: 'timeline' | 'range'
  timelineId: string
  fromColumn: string
  toColumn: string
  dayCount: DayCount
  breaker: boolean
  iterate: boolean
  maxIterations: string
  maxChange: string
}

const rowText = (row: number | null) => (row === null ? '' : String(row + 1))

export function InterestDialog({ controller }: { controller: CircularityController }) {
  useEscapeToClose(() => controller.closeInterest())
  const api = controller.engine.univerAPI
  const workbook = api.getActiveWorkbook()
  const sheet = workbook?.getActiveSheet()
  const sheetId = sheet?.getSheetId() ?? ''
  const sheetName = sheet?.getSheetName() ?? ''
  const unitId = workbook?.getId() ?? ''
  const timelines = useMemo(() => (unitId ? listTimelines(unitId).filter((t) => t.sheetId === sheetId).map(resolveTimeline) : []), [unitId, sheetId])
  const breaker = findBreaker(workbook)
  const iterating = controller.status.state.settings.iterativeCalculation
  const [error, setError] = useState<string | null>(null)

  // Labels of the used rows (first text cell in the first columns), for the guesses and the hints.
  const labels = useMemo(() => {
    const out: Array<{ row: number; text: string; column: number }> = []
    if (!sheet) return out
    const last = Math.min(sheet.getLastRow(), 2_000)
    for (let row = 0; row <= last; row++) {
      for (let column = 0; column < 4; column++) {
        const value = sheet.getRange(row, column).getValue()
        if (typeof value === 'string' && value.trim()) {
          out.push({ row, text: value.trim(), column })
          break
        }
      }
    }
    return out
  }, [sheet])
  const labelOf = (row: number) => labels.find((l) => l.row === row)?.text ?? null

  const [draft, setDraft] = useState<Draft>(() => {
    const guess = guessRows(labels)
    const selected = sheet?.getSelection()?.getCurrentCell()?.actualRow ?? null
    const timeline = timelines[0]
    const labelColumn = guess.closeRow !== null ? labels.find((l) => l.row === guess.closeRow)?.column ?? 0 : 0
    // The rate: the first number right of the rate row's label.
    let rate = ''
    if (guess.rateRow !== null && sheet) {
      for (let column = labelColumn + 1; column < labelColumn + 12; column++) {
        if (typeof sheet.getRange(guess.rateRow, column).getValue() === 'number') {
          rate = `${columnLabel(column)}${guess.rateRow + 1}`
          break
        }
      }
    }
    // Columns without a timeline: the filled cells of the closing row right of its label.
    let from = labelColumn + 1
    let to = from
    if (guess.closeRow !== null && sheet) {
      const lastColumn = sheet.getLastColumn()
      for (let column = labelColumn + 1; column <= lastColumn; column++) {
        const v = sheet.getRange(guess.closeRow, column).getValue()
        if (v !== null && v !== undefined && v !== '') to = column
      }
    }
    return {
      closeRow: rowText(guess.closeRow ?? selected),
      openMode: guess.openRow === null ? 'previous' : 'row',
      openRow: rowText(guess.openRow),
      interestRow: rowText(guess.interestRow),
      rate,
      columnsMode: timeline ? 'timeline' : 'range',
      timelineId: timeline?.timeline.id ?? '',
      fromColumn: columnName(from),
      toColumn: columnName(to),
      dayCount: timeline ? 'actual365' : 'none',
      breaker: true,
      iterate: !iterating,
      maxIterations: String(ITERATION_DEFAULTS.maxIterations),
      maxChange: String(ITERATION_DEFAULTS.maxChange),
    }
  })
  const set = (patch: Partial<Draft>) => {
    setError(null)
    setDraft((current) => ({ ...current, ...patch }))
  }

  const plan = useMemo((): InterestPlan | string => {
    const row = (text: string) => (/^\d+$/.test(text.trim()) ? Number(text.trim()) - 1 : Number.NaN)
    let columns: number[] = []
    if (draft.columnsMode === 'timeline') {
      const timeline = timelines.find((t) => t.timeline.id === draft.timelineId)
      if (!timeline) return 'Choose a timeline, or enter the first and last column.'
      columns = timeline.columns
    } else {
      const a = draft.fromColumn.trim().toUpperCase()
      const b = draft.toColumn.trim().toUpperCase()
      const from = /^[A-Z]{1,3}$/.test(a) ? columnIndex(a) : -1
      const to = /^[A-Z]{1,3}$/.test(b) ? columnIndex(b) : -1
      if (from < 0 || to < from) return 'Enter the first and last period column, such as C and N.'
      if (to - from >= 1_000) return 'At most 1,000 period columns.'
      for (let c = from; c <= to; c++) columns.push(c)
    }
    const value: InterestPlan = {
      sheetId,
      sheetName,
      columns,
      closeRow: row(draft.closeRow),
      open: draft.openMode === 'previous' ? 'previous' : row(draft.openRow),
      interestRow: row(draft.interestRow),
      rate: draft.rate,
      dayCount: draft.dayCount,
      breaker: draft.breaker ? (breaker?.name ?? 'CircBreaker') : null,
    }
    return planProblem(value) ?? value
  }, [draft, timelines, sheetId, sheetName, breaker])

  const limits = useMemo(() => {
    const maxIterations = Number(draft.maxIterations)
    const maxChange = Number(draft.maxChange)
    if (!Number.isInteger(maxIterations) || maxIterations < 1 || maxIterations > 32_767) return 'Maximum iterations must be a whole number from 1 to 32,767.'
    if (!Number.isFinite(maxChange) || maxChange <= 0) return 'Maximum change must be a number above 0.'
    return { maxIterations, maxChange }
  }, [draft.maxIterations, draft.maxChange])

  const usesTimeline = draft.dayCount !== 'none'
  const noTimeline = usesTimeline && draft.columnsMode === 'range' && !timelines.length
  const problem = typeof plan === 'string' ? plan : draft.iterate && typeof limits === 'string' ? limits : null

  const submit = () => {
    if (typeof plan === 'string') return setError(plan)
    if (draft.iterate && typeof limits === 'string') return setError(limits)
    try {
      controller.applyInterest(plan, { iteration: draft.iterate && typeof limits !== 'string' ? limits : null })
      controller.closeInterest()
    } catch (reason) {
      setError(reason instanceof Error ? reason.message : String(reason))
    }
  }

  const rowHint = (text: string) => {
    if (!/^\d+$/.test(text.trim())) return ''
    const label = labelOf(Number(text) - 1)
    return label ? `“${label.length > 30 ? `${label.slice(0, 29)}…` : label}”` : '(no label)'
  }
  const preview = typeof plan === 'string' ? null : interestFormula(plan, plan.columns[0])
  const cells = typeof plan === 'string' ? 0 : plan.columns.length

  return (
    <div className="circ-overlay" role="presentation" onMouseDown={(event) => event.target === event.currentTarget && controller.closeInterest()}>
      <div className="circ-dialog" role="dialog" aria-modal="true" aria-labelledby="circ-interest-title">
        <div className="circ-dialog__head">
          <h2 id="circ-interest-title">Interest on Average Balance</h2>
          <button type="button" className="circ-close" aria-label="Close" onClick={() => controller.closeInterest()}>×</button>
        </div>
        <form className="circ-dialog__body" aria-label="Interest on Average Balance" onSubmit={(event) => { event.preventDefault(); submit() }}>
          <p className="circ-wide circ-muted">On sheet {sheetName}: interest = rate × (opening + closing) / 2 for each period. The closing balance usually depends on the interest, so this makes a circular reference.</p>
          <label className="circ-field">
            <span>Closing balance row</span>
            <input type="text" inputMode="numeric" value={draft.closeRow} onChange={(event) => set({ closeRow: event.target.value })} aria-describedby="circ-close-hint" data-testid="circ-close-row" />
            <small id="circ-close-hint" className="circ-muted">{rowHint(draft.closeRow)}</small>
          </label>
          <label className="circ-field">
            <span>Interest row (written)</span>
            <input type="text" inputMode="numeric" value={draft.interestRow} onChange={(event) => set({ interestRow: event.target.value })} aria-describedby="circ-interest-hint" data-testid="circ-interest-row" />
            <small id="circ-interest-hint" className="circ-muted">{rowHint(draft.interestRow)}</small>
          </label>
          <label className="circ-field">
            <span>Opening balance</span>
            <select value={draft.openMode} onChange={(event) => set({ openMode: event.target.value as Draft['openMode'] })}>
              <option value="row">A row</option>
              <option value="previous">The previous period’s closing balance</option>
            </select>
          </label>
          {draft.openMode === 'row' ? (
            <label className="circ-field">
              <span>Opening balance row</span>
              <input type="text" inputMode="numeric" value={draft.openRow} onChange={(event) => set({ openRow: event.target.value })} aria-describedby="circ-open-hint" data-testid="circ-open-row" />
              <small id="circ-open-hint" className="circ-muted">{rowHint(draft.openRow)}</small>
            </label>
          ) : <span className="circ-field" aria-hidden="true" />}
          <label className="circ-field">
            <span>Rate (a cell or a name)</span>
            <input type="text" value={draft.rate} onChange={(event) => set({ rate: event.target.value })} placeholder="B2 or Rate" data-testid="circ-rate" />
          </label>
          <label className="circ-field">
            <span>Periods</span>
            <select value={draft.columnsMode === 'timeline' ? `t:${draft.timelineId}` : 'range'} onChange={(event) => {
              const value = event.target.value
              if (value === 'range') set({ columnsMode: 'range' })
              else set({ columnsMode: 'timeline', timelineId: value.slice(2) })
            }}>
              {timelines.map((t) => <option key={t.timeline.id} value={`t:${t.timeline.id}`}>Timeline {t.timeline.name} ({columnName(t.firstColumn)}:{columnName(t.lastColumn)})</option>)}
              <option value="range">Columns…</option>
            </select>
          </label>
          {draft.columnsMode === 'range' && (
            <div className="circ-field circ-columns">
              <label><span>First column</span><input type="text" value={draft.fromColumn} maxLength={3} onChange={(event) => set({ fromColumn: event.target.value })} /></label>
              <label><span>Last column</span><input type="text" value={draft.toColumn} maxLength={3} onChange={(event) => set({ toColumn: event.target.value })} /></label>
            </div>
          )}
          <label className="circ-field circ-wide">
            <span>Period fraction</span>
            <select value={draft.dayCount} onChange={(event) => set({ dayCount: event.target.value as DayCount })}>
              {(Object.keys(DAY_COUNT_LABEL) as DayCount[]).map((d) => <option key={d} value={d}>{DAY_COUNT_LABEL[d]}</option>)}
            </select>
            {noTimeline && <small className="circ-warn">This sheet has no timeline: PERIOD.DAYS() gives #N/A. Insert one (Finance › Insert Timeline…) or choose None.</small>}
          </label>
          <label className="circ-check circ-wide">
            <input type="checkbox" checked={draft.breaker} onChange={(event) => set({ breaker: event.target.checked })} />
            <span>{breaker
              ? `Wrap in the circuit breaker: IF(${breaker.name}=1, …, 0)`
              : 'Wrap in a circuit breaker: adds a 1/0 switch named CircBreaker under the model, and IF(CircBreaker=1, …, 0)'}</span>
          </label>
          {iterating ? (
            <p className="circ-wide circ-muted">Iterative calculation is already on ({controller.status.state.settings.maxIterations} iterations, maximum change {controller.status.state.settings.maxChange}).</p>
          ) : (
            <fieldset className="circ-wide circ-ask">
              <legend>Iterative calculation is off</legend>
              <p className="circ-muted">A loop calculates only with iterative calculation on (Excel: File › Options › Formulas › Enable iterative calculation). Turn it on for this workbook?</p>
              <label className="circ-check">
                <input type="checkbox" checked={draft.iterate} onChange={(event) => set({ iterate: event.target.checked })} data-testid="circ-iterate" />
                <span>Turn on iterative calculation</span>
              </label>
              {draft.iterate && (
                <div className="circ-columns">
                  <label><span>Maximum iterations</span><input type="number" min={1} max={32767} value={draft.maxIterations} onChange={(event) => set({ maxIterations: event.target.value })} /></label>
                  <label><span>Maximum change</span><input type="number" min={0} step="any" value={draft.maxChange} onChange={(event) => set({ maxChange: event.target.value })} /></label>
                </div>
              )}
            </fieldset>
          )}
          <p className="circ-preview circ-wide" aria-live="polite" data-testid="circ-preview">
            {preview ? <>Writes {cells} formula{cells === 1 ? '' : 's'} in row {typeof plan !== 'string' ? plan.interestRow + 1 : ''}, such as <code>{preview}</code> (one undo step).</> : problem}
          </p>
          {error && <p className="circ-error circ-wide" role="alert">{error}</p>}
          <button type="submit" hidden aria-hidden="true" tabIndex={-1} />
        </form>
        <div className="circ-dialog__foot">
          <button type="button" onClick={() => controller.closeInterest()}>Cancel</button>
          <button type="button" className="circ-primary" disabled={!!problem} onClick={submit} data-testid="circ-interest-apply">Write formulas</button>
        </div>
      </div>
    </div>
  )
}
