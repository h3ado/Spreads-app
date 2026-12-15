/**
 * The Circularity side panel: how the last calculation of each loop went (iterations, last
 * change, converged), the loop's cells as links, the circuit breaker with a one-click switch,
 * iterative calculation on/off, and a suggestion to break a diverging loop (never acted on
 * without a click). Everything from the workbook is rendered as text.
 */
import { useSyncExternalStore } from 'react'
import { describeStatus, type GroupStatus, type LoopView, showChange } from '../model'
import type { CircularityController } from '../runtime'

const MAX_CELLS = 40
const STATUS_LABEL: Record<GroupStatus, string> = {
  converged: 'Converged',
  'not-converged': 'Not converged',
  diverging: 'Diverging',
  error: 'Error',
  off: 'Iteration off',
  broken: 'Broken',
  stored: 'As saved',
}

function Sparkline({ changes }: { changes: number[] }) {
  const values = changes.filter((c) => Number.isFinite(c) && c > 0)
  if (values.length < 2) return null
  // Log scale: changes span many orders of magnitude.
  const logs = values.map((v) => Math.log10(v))
  const min = Math.min(...logs)
  const max = Math.max(...logs)
  const span = max - min || 1
  const points = logs.map((l, i) => `${(i / (logs.length - 1)) * 96 + 2},${22 - ((l - min) / span) * 20}`).join(' ')
  return (
    <svg className="circ-spark" viewBox="0 0 100 24" width="100" height="24" role="img" aria-label={`Largest change per iteration, from ${showChange(values[0])} to ${showChange(values[values.length - 1])}`}>
      <polyline points={points} fill="none" stroke="currentColor" strokeWidth="1.4" />
    </svg>
  )
}

function Loop({ loop, index, controller }: { loop: LoopView; index: number; controller: CircularityController }) {
  const settings = controller.status.state.settings
  const cells = loop.groups.flatMap((g) => g.cells)
  const firstColumn = Math.min(...cells.map((c) => c.column))
  const labels = loop.rows.map((row) => controller.rowLabel(loop.sheetId, row, firstColumn)).filter((l): l is string => !!l)
  const sheet = controller.sheetName(loop.sheetId)
  const error = loop.groups.find((g) => g.error)?.error ?? null
  const changes = loop.groups.reduce<number[]>((longest, g) => (g.changes.length > longest.length ? g.changes : longest), [])
  return (
    <li className={`circ-loop circ-loop--${loop.status}`} data-testid="circ-loop">
      <div className="circ-loop__head">
        <span className={`circ-badge circ-badge--${loop.status}`}>{STATUS_LABEL[loop.status]}</span>
        <span className="circ-loop__title">Loop {index + 1}{sheet ? ` on ${sheet}` : ''}</span>
        <span className="circ-loop__size">{loop.cellCount} cell{loop.cellCount === 1 ? '' : 's'}{loop.groups.length > 1 ? `, ${loop.groups.length} periods` : ''}</span>
      </div>
      {labels.length > 0 && <div className="circ-loop__rows">Rows: {labels.join(' · ')}</div>}
      <div className="circ-loop__status" data-testid="circ-loop-status">{describeStatus({ ...loop, error }, settings)}</div>
      {settings.iterativeCalculation && loop.status !== 'off' && loop.status !== 'broken' && (
        <dl className="circ-stats">
          <div><dt>Iterations</dt><dd>{loop.iterations} of {settings.maxIterations}</dd></div>
          <div><dt>Last change</dt><dd>{showChange(loop.lastChange)}</dd></div>
          <div><dt>Converged</dt><dd>{loop.status === 'converged' ? 'Yes' : 'No'}</dd></div>
        </dl>
      )}
      {settings.iterativeCalculation && loop.status !== 'off' && loop.status !== 'broken' && <Sparkline changes={changes} />}
      <div className="circ-cells" role="group" aria-label={`Cells in loop ${index + 1}`}>
        {cells.slice(0, MAX_CELLS).map((cell) => (
          <button key={`${cell.sheetId}|${cell.row}|${cell.column}`} type="button" className="circ-cell" onClick={() => controller.goTo(cell)} title="Select this cell">
            {controller.label(cell)}
          </button>
        ))}
        {cells.length > MAX_CELLS && <span className="circ-muted">and {cells.length - MAX_CELLS} more</span>}
      </div>
    </li>
  )
}

export function CircularityPanel({ controller }: { controller: CircularityController }) {
  useSyncExternalStore(controller.subscribe, controller.getVersion)
  const state = useSyncExternalStore(controller.status.subscribe, controller.status.getSnapshot)
  const { breaker, settings } = state
  const broken = breaker?.value === 0
  // Setting the breaker to 0 helps only the diverging loops that read it.
  const diverging = state.loops.filter((loop) => loop.status === 'diverging' || loop.status === 'error')
  const reading = diverging.filter((loop) => !!breaker && controller.loopReadsBreaker(loop.groups.flatMap((g) => g.cells)))
  const breakable = !!breaker && !broken && reading.length > 0
  const showAlert = state.suggestBreak && (breakable || reading.length < diverging.length)
  return (
    <div className="circ-panel" aria-label="Circularity">
      <section className="circ-section" aria-labelledby="circ-summary">
        <h3 id="circ-summary" className="circ-heading">Status</h3>
        <p className={`circ-summary circ-summary--${state.tone}`} data-testid="circ-summary" role="status">
          {state.none ? 'No circular references in this workbook.' : state.chip}
        </p>
        {showAlert && (
          <div className="circ-alert" role="alert" data-testid="circ-diverging">
            <p>Model is diverging — break the circularity?</p>
            {breakable
              ? <button type="button" className="circ-primary" onClick={() => controller.setBreaker(0)}>Break the loop ({breaker!.name} = 0)</button>
              : (
                <>
                  <p className="circ-muted">{breaker ? `The diverging loop does not read ${breaker.name}.` : 'There is no circuit breaker yet.'} Add one to its interest formulas, or change the formulas that feed the loop.</p>
                  <button type="button" className="circ-primary" disabled={controller.busy} onClick={() => void controller.addBreaker()}>Add circuit breaker</button>
                </>
              )}
          </div>
        )}
      </section>

      <section className="circ-section" aria-labelledby="circ-breaker">
        <h3 id="circ-breaker" className="circ-heading">Circuit breaker</h3>
        {breaker ? (
          <>
            <p className="circ-line">
              <span className="circ-mono">{breaker.name}</span> ({controller.label(breaker)}) = <strong data-testid="circ-breaker-value">{breaker.value ?? '?'}</strong>
              {' — '}{breaker.value === 0 ? 'the loop is broken: interest is 0 and the model calculates without iterating.' : breaker.value === 1 ? 'the loop is live.' : 'set it to 1 or 0.'}
            </p>
            <div className="circ-actions">
              <button
                type="button"
                className="circ-switch"
                role="switch"
                aria-checked={breaker.value !== 0}
                data-testid="circ-breaker-switch"
                onClick={() => controller.setBreaker(breaker.value === 0 ? 1 : 0)}
              >
                <span className="circ-switch__track" aria-hidden="true"><span className="circ-switch__thumb" /></span>
                <span>Loop live ({breaker.name} = 1)</span>
              </button>
              <button type="button" onClick={() => controller.goTo(breaker)}>Go to switch</button>
            </div>
          </>
        ) : (
          <>
            <p className="circ-line circ-muted">No circuit breaker. A 0/1 switch (CircBreaker) read by the interest formulas lets you cut the loop when it blows up.</p>
            <div className="circ-actions">
              <button type="button" disabled={controller.busy || state.none} onClick={() => void controller.addBreaker()} data-testid="circ-add-breaker">Add circuit breaker</button>
            </div>
          </>
        )}
      </section>

      <section className="circ-section" aria-labelledby="circ-iteration">
        <h3 id="circ-iteration" className="circ-heading">Iterative calculation</h3>
        <p className="circ-line">
          {settings.iterativeCalculation
            ? `On: up to ${settings.maxIterations} iterations, stopping when no cell changes by more than ${settings.maxChange}.`
            : 'Off: cells in a loop keep their last values (0 when new), as in Excel.'}
        </p>
        <div className="circ-actions">
          {settings.iterativeCalculation
            ? <button type="button" onClick={() => controller.setIteration(false)}>Turn off</button>
            : <button type="button" onClick={() => controller.setIteration(true)}>Turn on ({settings.maxIterations} iterations, {settings.maxChange})</button>}
          <button type="button" onClick={() => controller.openInterest()}>Interest on Average Balance…</button>
        </div>
      </section>

      {controller.message && (
        <p className={`circ-message circ-message--${controller.message.kind}`} role={controller.message.kind === 'error' ? 'alert' : 'status'}>{controller.message.text}</p>
      )}

      {!state.none && (
        <section className="circ-section" aria-labelledby="circ-loops">
          <h3 id="circ-loops" className="circ-heading">Loops ({state.loops.length})</h3>
          <ol className="circ-loops">
            {state.loops.map((loop, i) => <Loop key={loop.id} loop={loop} index={i} controller={controller} />)}
          </ol>
        </section>
      )}
    </div>
  )
}
