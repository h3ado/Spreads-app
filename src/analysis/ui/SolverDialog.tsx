/**
 * Solver, laid out like Excel's: Solver Parameters (objective, goal, variable
 * cells, constraints, non-negativity, method), with Add/Change Constraint,
 * Options and Load/Save Model as views of the same window, then a progress
 * view with Stop, then Solver Results (keep or restore, reports).
 */
import { useEffect, useMemo, useRef, useState } from 'react'
import { cellName } from '../../whatif/refs'
import type { AnalysisController, DialogContext, SolveHandle } from '../controller'
import { getController } from '../current'
import {
  constraintText, emptyModel, METHOD_LABELS, type Method, type Relation, RELATIONS, type SolverConstraint, type SolverModel, type SolverOptions,
} from '../solver/model'
import { isSuccess, type Progress } from '../solver/problem'
import type { ReportKind, SolveOutcome } from '../solver/service'
import {
  Button, Buttons, Check, DialogForm, ErrorText, Field, formatNumber, NumberInput, parseNumber, Radio, RefField, RefInput,
} from './common'

type View = 'main' | 'constraint' | 'options' | 'loadsave' | 'running' | 'results'

const METHOD_HELP = 'Select the GRG Nonlinear engine for Solver Problems that are smooth nonlinear. Select the LP Simplex engine for linear Solver Problems, and select the Evolutionary engine for Solver problems that are non-smooth.'
const RELATION_LABELS: Record<Relation, string> = { '<=': '<=', '=': '=', '>=': '>=', int: 'int', bin: 'bin', dif: 'dif' }
const REPORT_LABELS: Record<ReportKind, string> = { answer: 'Answer', sensitivity: 'Sensitivity', limits: 'Limits' }

export function SolverDialog() {
  const controller = getController()
  const context = useMemo(() => controller?.context() ?? null, [controller])
  if (!controller || !context) return null
  return <Solver controller={controller} context={context} />
}

function Solver({ controller, context }: { controller: AnalysisController; context: DialogContext }) {
  const initial = useMemo(() => {
    const stored = controller.solver.model(context.sheetId, context.unitId)
    if (stored.objective || stored.variables) return stored
    // Like Excel, a sheet without a model offers the active cell as the objective.
    const active = context.selection
    return { ...emptyModel(), objective: active ? cellName({ row: active.startRow, column: active.startColumn }, true) : '' }
  }, [controller, context])
  const [model, setModel] = useState<SolverModel>(initial)
  const [valueText, setValueText] = useState(String(initial.value))
  const [selected, setSelected] = useState<number>(-1)
  const [view, setView] = useState<View>('main')
  const [error, setError] = useState<string | null>(null)
  const [editing, setEditing] = useState<{ index: number | null; constraint: SolverConstraint }>({ index: null, constraint: { left: '', relation: '<=', right: '' } })
  const [progress, setProgress] = useState<Progress | null>(null)
  const [outcome, setOutcome] = useState<SolveOutcome | null>(null)
  const handle = useRef<SolveHandle | null>(null)
  const closed = useRef(false)

  useEffect(() => {
    closed.current = false
    return () => {
      closed.current = true
      handle.current?.stop()
    }
  }, [])

  const update = (change: Partial<SolverModel>) => setModel((current) => ({ ...current, ...change }))
  const close = (save = true) => {
    // Excel keeps the model when the dialog is closed.
    if (save) controller.solver.saveModel(withValue(), context.sheetId, context.unitId)
    controller.close('solver')
    controller.focusGrid()
  }
  const withValue = (): SolverModel => ({ ...model, value: parseNumber(valueText) ?? model.value })

  const solve = async () => {
    setError(null)
    if (model.goal === 'value' && parseNumber(valueText) === null) return setError('Value Of: enter a number.')
    const full = withValue()
    setModel(full)
    setProgress(null)
    setView('running')
    let shown = 0
    const run = controller.startSolve(full, (p) => {
      if (performance.now() - shown < 100) return
      shown = performance.now()
      setProgress(p)
    })
    handle.current = run
    try {
      const result = await run.done
      if (closed.current) return
      setOutcome(result)
      setView('results')
    } catch (problem) {
      if (closed.current) return
      setView('main')
      setError(controller.describe(problem))
    } finally {
      handle.current = null
    }
  }

  if (view === 'constraint') {
    return (
      <ConstraintView
        controller={controller}
        context={context}
        initial={editing.constraint}
        adding={editing.index === null}
        onCancel={() => setView('main')}
        onDone={(constraint, again) => {
          const list = [...model.constraints]
          if (editing.index === null) list.push(constraint)
          else list[editing.index] = constraint
          update({ constraints: list })
          if (again) setEditing({ index: null, constraint: { left: '', relation: '<=', right: '' } })
          else setView('main')
        }}
      />
    )
  }
  if (view === 'options') {
    return <OptionsView model={model} onCancel={() => setView('main')} onDone={(options) => { update({ options }); setView('main') }} />
  }
  if (view === 'loadsave') {
    return (
      <LoadSaveView
        controller={controller}
        context={context}
        model={withValue()}
        onCancel={() => setView('main')}
        onLoaded={(loaded) => {
          setModel(loaded)
          setValueText(String(loaded.value))
          setView('main')
        }}
      />
    )
  }
  if (view === 'running') {
    return (
      <DialogForm label="Solver" onSubmit={() => handle.current?.stop()} onCancel={() => handle.current?.stop()}>
        <div className="an-message" aria-live="polite">Solving with {METHOD_LABELS[model.method]}…</div>
        <dl className="an-progress">
          <dt>Iteration:</dt>
          <dd>{progress?.iteration ?? 0}</dd>
          <dt>Objective:</dt>
          <dd>{progress?.objective === null || progress?.objective === undefined ? '—' : formatNumber(progress.objective)}</dd>
          {progress && progress.subproblems > 0 && (
            <>
              <dt>{model.method === 'evolutionary' ? 'Generation:' : 'Subproblems:'}</dt>
              <dd>{progress.subproblems}</dd>
            </>
          )}
        </dl>
        <Buttons>
          <Button primary submit>Stop</Button>
        </Buttons>
      </DialogForm>
    )
  }
  if (view === 'results' && outcome) {
    return (
      <ResultsView
        outcome={outcome}
        onDone={async (keep, reports, back) => {
          try {
            await controller.finishSolve(outcome, keep, reports)
          } catch (problem) {
            setError(controller.describe(problem))
          }
          if (back) {
            setOutcome(null)
            setView('main')
          } else close(false)
        }}
      />
    )
  }

  const constraints = model.constraints
  return (
    <DialogForm label="Solver Parameters" onSubmit={() => void solve()} onCancel={() => close()}>
      <RefField label="Set Objective:" value={model.objective} onChange={(objective) => update({ objective })} controller={controller} context={context} autoFocus />
      <Field label="To:">
        {() => (
          <div className="an-row" role="radiogroup" aria-label="To">
            <Radio name="goal" label="Max" checked={model.goal === 'max'} onChange={() => update({ goal: 'max' })} />
            <Radio name="goal" label="Min" checked={model.goal === 'min'} onChange={() => update({ goal: 'min' })} />
            <Radio name="goal" label="Value Of:" checked={model.goal === 'value'} onChange={() => update({ goal: 'value' })} />
            <NumberInput value={valueText} onChange={setValueText} width={90} disabled={model.goal !== 'value'} label="Value Of" />
          </div>
        )}
      </Field>
      <RefField label="By Changing Variable Cells:" value={model.variables} onChange={(variables) => update({ variables })} controller={controller} context={context} />
      <div className="wi-label">Subject to the Constraints:</div>
      <div className="an-constraints">
        <select
          className="wi-list"
          size={6}
          aria-label="Constraints"
          value={selected >= 0 ? String(selected) : ''}
          onChange={(event) => setSelected(Number(event.target.value))}
          onDoubleClick={() => {
            if (selected < 0) return
            setEditing({ index: selected, constraint: constraints[selected] })
            setView('constraint')
          }}
        >
          {constraints.map((constraint, i) => <option key={i} value={i} onClick={() => setSelected(i)}>{constraintText(constraint)}</option>)}
        </select>
        <div className="wi-side">
          <Button onClick={() => { setEditing({ index: null, constraint: { left: '', relation: '<=', right: '' } }); setView('constraint') }}>Add</Button>
          <Button disabled={selected < 0 || selected >= constraints.length} onClick={() => { setEditing({ index: selected, constraint: constraints[selected] }); setView('constraint') }}>Change</Button>
          <Button disabled={selected < 0 || selected >= constraints.length} onClick={() => { update({ constraints: constraints.filter((_, i) => i !== selected) }); setSelected(-1) }}>Delete</Button>
          <Button onClick={() => { if (window.confirm('Reset all Solver options and cell selections?')) { setModel(emptyModel()); setValueText('0'); setSelected(-1) } }}>Reset All</Button>
          <Button onClick={() => setView('loadsave')}>Load/Save</Button>
        </div>
      </div>
      <Check label="Make Unconstrained Variables Non-Negative" checked={model.nonNegative} onChange={(nonNegative) => update({ nonNegative })} />
      <Field label="Select a Solving Method:">
        {(id) => (
          <div className="an-row">
            <select id={id} className="wi-select" style={{ width: 200 }} value={model.method} onChange={(event) => update({ method: event.target.value as Method })}>
              {(['grg', 'simplex', 'evolutionary'] as Method[]).map((method) => <option key={method} value={method}>{METHOD_LABELS[method]}</option>)}
            </select>
            <Button onClick={() => setView('options')}>Options</Button>
          </div>
        )}
      </Field>
      <div className="an-note">{METHOD_HELP}</div>
      <ErrorText>{error}</ErrorText>
      <Buttons>
        <Button primary submit>Solve</Button>
        <Button onClick={() => close()}>Close</Button>
      </Buttons>
    </DialogForm>
  )
}

function ConstraintView(props: {
  controller: AnalysisController
  context: DialogContext
  initial: SolverConstraint
  adding: boolean
  onCancel: () => void
  onDone: (constraint: SolverConstraint, again: boolean) => void
}) {
  const [left, setLeft] = useState(props.initial.left)
  const [relation, setRelation] = useState<Relation>(props.initial.relation)
  const [right, setRight] = useState(props.initial.right)
  const [error, setError] = useState<string | null>(null)
  const special = relation === 'int' || relation === 'bin' || relation === 'dif'
  const finish = (again: boolean) => {
    if (!left.trim()) return setError('Cell Reference: enter the cells to constrain.')
    if (!special && !right.trim()) return setError('Constraint: enter a number, a cell or a range.')
    props.onDone({ left: left.trim(), relation, right: special ? '' : right.trim() }, again)
    if (again) {
      setLeft('')
      setRight('')
      setRelation('<=')
      setError(null)
    }
  }
  return (
    <DialogForm label={props.adding ? 'Add Constraint' : 'Change Constraint'} onSubmit={() => finish(false)} onCancel={props.onCancel}>
      <div className="an-section">{props.adding ? 'Add Constraint' : 'Change Constraint'}</div>
      <RefField label="Cell Reference:" value={left} onChange={setLeft} controller={props.controller} context={props.context} autoFocus />
      <Field label="Relation:">
        {(id) => (
          <select id={id} className="wi-select" style={{ width: 90 }} value={relation} onChange={(event) => setRelation(event.target.value as Relation)}>
            {RELATIONS.map((r) => <option key={r} value={r}>{RELATION_LABELS[r]}</option>)}
          </select>
        )}
      </Field>
      <Field label="Constraint:">
        {(id) => special
          ? <input id={id} className="wi-input" value={relation === 'int' ? 'integer' : relation === 'bin' ? 'binary' : 'AllDifferent'} disabled readOnly />
          : <RefInput id={id} value={right} onChange={setRight} controller={props.controller} context={props.context} placeholder="A number, a cell or a range" />}
      </Field>
      <ErrorText>{error}</ErrorText>
      <Buttons>
        <Button primary submit>OK</Button>
        <Button onClick={() => finish(true)}>Add</Button>
        <Button onClick={props.onCancel}>Cancel</Button>
      </Buttons>
    </DialogForm>
  )
}

type OptionText = Record<keyof SolverOptions, string>

function OptionsView(props: { model: SolverModel; onCancel: () => void; onDone: (options: SolverOptions) => void }) {
  const o = props.model.options
  const [tab, setTab] = useState<'all' | 'grg' | 'evolutionary'>(props.model.method === 'evolutionary' ? 'evolutionary' : props.model.method === 'grg' ? 'grg' : 'all')
  const [text, setText] = useState<OptionText>(() => {
    const out = {} as OptionText
    for (const [key, value] of Object.entries(o)) out[key as keyof SolverOptions] = value === null ? '' : String(value)
    return out
  })
  const [flags, setFlags] = useState({ scaling: o.scaling, showIterations: o.showIterations, ignoreIntegers: o.ignoreIntegers, multistart: o.multistart, requireBounds: o.requireBounds, central: o.derivatives === 'central' })
  const [error, setError] = useState<string | null>(null)
  const set = (key: keyof SolverOptions) => (value: string) => setText((current) => ({ ...current, [key]: value }))
  const number = (key: keyof SolverOptions, label: string) => (
    <Field label={label}>{(id) => <NumberInput id={id} value={text[key]} onChange={set(key)} width={120} />}</Field>
  )
  const done = () => {
    const read = (key: keyof SolverOptions, label: string, check: (v: number) => boolean, optional = false): number | null => {
      if (optional && !text[key].trim()) return null
      const value = parseNumber(text[key])
      if (value === null || !check(value)) throw new Error(`${label}: enter a valid number.`)
      return value
    }
    try {
      props.onDone({
        precision: read('precision', 'Constraint Precision', (v) => v > 0 && v < 1)!,
        scaling: flags.scaling,
        showIterations: flags.showIterations,
        ignoreIntegers: flags.ignoreIntegers,
        integerOptimality: read('integerOptimality', 'Integer Optimality', (v) => v >= 0 && v <= 100)!,
        maxTime: read('maxTime', 'Max Time', (v) => v > 0, true),
        iterations: read('iterations', 'Iterations', (v) => v >= 1, true),
        maxSubproblems: read('maxSubproblems', 'Max Subproblems', (v) => v >= 1, true),
        maxFeasible: read('maxFeasible', 'Max Feasible Solutions', (v) => v >= 1, true),
        convergence: read('convergence', 'Convergence', (v) => v > 0 && v < 1)!,
        derivatives: flags.central ? 'central' : 'forward',
        multistart: flags.multistart,
        population: read('population', 'Population Size', (v) => Number.isInteger(v) && v >= 2)!,
        seed: read('seed', 'Random Seed', (v) => Number.isInteger(v) && v >= 0)!,
        requireBounds: flags.requireBounds,
        mutationRate: read('mutationRate', 'Mutation Rate', (v) => v >= 0 && v <= 1)!,
        maxTimeWithoutImprovement: read('maxTimeWithoutImprovement', 'Maximum Time without improvement', (v) => v > 0)!,
      })
    } catch (problem) {
      setError(problem instanceof Error ? problem.message : String(problem))
    }
  }
  const tabButton = (id: typeof tab, label: string) => (
    <button type="button" role="tab" className="an-tab" aria-selected={tab === id} onClick={() => setTab(id)}>{label}</button>
  )
  return (
    <DialogForm label="Options" onSubmit={done} onCancel={props.onCancel}>
      <div className="an-tabs" role="tablist">
        {tabButton('all', 'All Methods')}
        {tabButton('grg', 'GRG Nonlinear')}
        {tabButton('evolutionary', 'Evolutionary')}
      </div>
      {tab === 'all' && (
        <>
          {number('precision', 'Constraint Precision:')}
          <Check label="Use Automatic Scaling" checked={flags.scaling} onChange={(scaling) => setFlags({ ...flags, scaling })} />
          <Check label="Show Iteration Results" checked={flags.showIterations} onChange={(showIterations) => setFlags({ ...flags, showIterations })} />
          <div className="an-section">Solving with Integer Constraints</div>
          <Check label="Ignore Integer Constraints" checked={flags.ignoreIntegers} onChange={(ignoreIntegers) => setFlags({ ...flags, ignoreIntegers })} />
          {number('integerOptimality', 'Integer Optimality (%):')}
          <div className="an-section">Solving Limits (blank: unlimited)</div>
          {number('maxTime', 'Max Time (Seconds):')}
          {number('iterations', 'Iterations:')}
          {number('maxSubproblems', 'Max Subproblems:')}
          {number('maxFeasible', 'Max Feasible Solutions:')}
        </>
      )}
      {tab === 'grg' && (
        <>
          {number('convergence', 'Convergence:')}
          <Field label="Derivatives:">
            {() => (
              <div className="an-row">
                <Radio name="derivatives" label="Forward" checked={!flags.central} onChange={() => setFlags({ ...flags, central: false })} />
                <Radio name="derivatives" label="Central" checked={flags.central} onChange={() => setFlags({ ...flags, central: true })} />
              </div>
            )}
          </Field>
          <div className="an-section">Multistart</div>
          <Check label="Use Multistart" checked={flags.multistart} onChange={(multistart) => setFlags({ ...flags, multistart })} />
          {number('population', 'Population Size:')}
          {number('seed', 'Random Seed:')}
          <Check label="Require Bounds on Variables" checked={flags.requireBounds} onChange={(requireBounds) => setFlags({ ...flags, requireBounds })} />
        </>
      )}
      {tab === 'evolutionary' && (
        <>
          {number('convergence', 'Convergence:')}
          {number('mutationRate', 'Mutation Rate:')}
          {number('population', 'Population Size:')}
          {number('seed', 'Random Seed:')}
          {number('maxTimeWithoutImprovement', 'Maximum Time without improvement (seconds):')}
          <Check label="Require Bounds on Variables" checked={flags.requireBounds} onChange={(requireBounds) => setFlags({ ...flags, requireBounds })} />
        </>
      )}
      <ErrorText>{error}</ErrorText>
      <Buttons>
        <Button primary submit>OK</Button>
        <Button onClick={props.onCancel}>Cancel</Button>
      </Buttons>
    </DialogForm>
  )
}

function LoadSaveView(props: { controller: AnalysisController; context: DialogContext; model: SolverModel; onCancel: () => void; onLoaded: (model: SolverModel) => void }) {
  const [area, setArea] = useState('')
  const [error, setError] = useState<string | null>(null)
  const [note, setNote] = useState<string | null>(null)
  const act = (load: boolean) => {
    setError(null)
    setNote(null)
    try {
      if (load) props.onLoaded(props.controller.solver.loadModelFromRange(area, props.context.sheetId, props.context.unitId))
      else setNote(`Model saved in ${props.controller.solver.saveModelToRange(props.model, area, props.context.sheetId, props.context.unitId)}.`)
    } catch (problem) {
      setError(props.controller.describe(problem))
    }
  }
  return (
    <DialogForm label="Load/Save Model" onSubmit={() => act(true)} onCancel={props.onCancel}>
      <div className="an-section">Load/Save Model</div>
      <RefField label="Select Model Area:" value={area} onChange={setArea} controller={props.controller} context={props.context} autoFocus hint="Save writes the model into a column of cells from here; Load reads one written by Save." />
      <ErrorText>{error}</ErrorText>
      {note && <div className="wi-note">{note}</div>}
      <Buttons>
        <Button primary submit>Load</Button>
        <Button onClick={() => act(false)}>Save</Button>
        <Button onClick={props.onCancel}>{note ? 'Close' : 'Cancel'}</Button>
      </Buttons>
    </DialogForm>
  )
}

function ResultsView(props: { outcome: SolveOutcome; onDone: (keep: boolean, reports: ReportKind[], back: boolean) => void }) {
  const { outcome } = props
  const success = isSuccess(outcome.result.status)
  const [keep, setKeep] = useState(success)
  const [reports, setReports] = useState<ReportKind[]>([])
  const [back, setBack] = useState(false)
  const toggle = (kind: ReportKind, on: boolean) => setReports((current) => (on ? [...current, kind] : current.filter((k) => k !== kind)))
  const canKeep = outcome.result.x.every(Number.isFinite) && outcome.result.status !== 9 && outcome.result.status !== 7
  return (
    <DialogForm label="Solver Results" onSubmit={() => props.onDone(keep && canKeep, reports, back)} onCancel={() => props.onDone(false, [], false)}>
      <div className="an-section">Solver Results</div>
      <div className={`an-message${success ? '' : ' an-message--bad'}`} aria-live="polite">{outcome.message}</div>
      <div className="an-grid2">
        <div className="wi-fieldset" role="radiogroup" aria-label="Solution">
          <Radio name="keep" label="Keep Solver Solution" checked={keep && canKeep} disabled={!canKeep} onChange={() => setKeep(true)} />
          <Radio name="keep" label="Restore Original Values" checked={!keep || !canKeep} onChange={() => setKeep(false)} />
        </div>
        <fieldset className="wi-fieldset">
          <legend>Reports</legend>
          {outcome.reports.length
            ? outcome.reports.map((kind) => <Check key={kind} label={REPORT_LABELS[kind]} checked={reports.includes(kind)} onChange={(on) => toggle(kind, on)} />)
            : <div className="wi-hint">No reports for this result.</div>}
        </fieldset>
      </div>
      <Check label="Return to Solver Parameters Dialog" checked={back} onChange={setBack} />
      {outcome.detail && <div className="an-note">{outcome.detail}</div>}
      <div className="wi-hint">{`${outcome.result.iterations} iterations, ${outcome.time.toFixed(2)} s.`}</div>
      <Buttons>
        <Button primary submit>OK</Button>
        <Button onClick={() => props.onDone(false, [], false)}>Cancel</Button>
      </Buttons>
    </DialogForm>
  )
}
