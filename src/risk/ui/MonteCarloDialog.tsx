/**
 * Data › What-If Analysis › Monte Carlo…: uncertain inputs with their
 * distributions (and optional truncation), correlations, outputs with an
 * optional threshold, trials and seed. "Save" stores the set-up in the
 * workbook; "Run" saves and simulates, with progress and Cancel.
 */
import { useMemo, useRef, useState } from 'react'
import type { DialogContext, WhatIfController } from '../../whatif/controller'
import { getController } from '../../whatif/current'
import { hasRefError } from '../../util/ref-shift'
import { cellName, type CellRef, parseCellList, parseCellRef, type RangeRef } from '../../whatif/refs'
import { Button, Buttons, DialogForm, ErrorText, Field, RefField } from '../../whatif/ui/common'
import { DISTRIBUTION_LABELS, type Distribution, type DistributionKind } from '../distributions'
import { DEFAULT_TRIALS, modelProblems, type RiskModel } from '../model'
import './risk.css'

export function MonteCarloDialog() {
  const controller = getController()
  const context = useMemo(() => controller?.context() ?? null, [controller])
  if (!controller || !context) return null
  return <MonteCarlo controller={controller} context={context} />
}

interface DraftInput {
  id: string
  ref: string
  kind: DistributionKind
  /** Parameter text by name (mean, sd, min, mode, max), or values/probabilities lists for discrete. */
  params: Record<string, string>
  lower: string
  upper: string
}

interface DraftOutput {
  id: string
  ref: string
  threshold: string
}

interface DraftCorrelation {
  a: string
  b: string
  r: string
}

const PARAMS: Record<DistributionKind, Array<[key: string, label: string]>> = {
  normal: [['mean', 'Mean'], ['sd', 'Std dev']],
  lognormal: [['mean', 'Mean'], ['sd', 'Std dev']],
  triangular: [['min', 'Min'], ['mode', 'Likely'], ['max', 'Max']],
  uniform: [['min', 'Min'], ['max', 'Max']],
  pert: [['min', 'Min'], ['mode', 'Likely'], ['max', 'Max']],
  discrete: [['values', 'Values'], ['probabilities', 'Probabilities']],
}

const newId = (prefix: string) => `${prefix}-${Date.now().toString(36)}${Math.random().toString(36).slice(2, 6)}`
const num = (value: number) => String(Number(value.toPrecision(10)))

function paramsOf(d: Distribution): Record<string, string> {
  switch (d.kind) {
    case 'normal':
    case 'lognormal':
      return { mean: num(d.mean), sd: num(d.sd) }
    case 'triangular':
    case 'pert':
      return { min: num(d.min), mode: num(d.mode), max: num(d.max) }
    case 'uniform':
      return { min: num(d.min), max: num(d.max) }
    case 'discrete':
      return { values: d.values.map(num).join(', '), probabilities: d.probabilities.map(num).join(', ') }
  }
}

/** Starting parameters for a kind, around a cell's present value. */
function defaultsFor(kind: DistributionKind, value: number): Record<string, string> {
  const spread = Math.abs(value) * 0.1 || 1
  switch (kind) {
    case 'normal':
      return { mean: num(value), sd: num(spread) }
    case 'lognormal':
      return { mean: num(value > 0 ? value : 1), sd: num(spread) }
    case 'triangular':
    case 'pert':
      return { min: num(value - spread), mode: num(value), max: num(value + spread) }
    case 'uniform':
      return { min: num(value - spread), max: num(value + spread) }
    case 'discrete':
      return { values: `${num(value - spread)}, ${num(value)}, ${num(value + spread)}`, probabilities: '0.25, 0.5, 0.25' }
  }
}

const list = (text: string) => text.split(/[,;\s]+/).filter(Boolean).map(Number)

function toDistribution(kind: DistributionKind, p: Record<string, string>): Distribution {
  const n = (key: string) => (p[key]?.trim() ? Number(p[key]) : Number.NaN)
  switch (kind) {
    case 'normal':
    case 'lognormal':
      return { kind, mean: n('mean'), sd: n('sd') }
    case 'triangular':
    case 'pert':
      return { kind, min: n('min'), mode: n('mode'), max: n('max') }
    case 'uniform':
      return { kind, min: n('min'), max: n('max') }
    case 'discrete':
      return { kind, values: list(p.values ?? ''), probabilities: list(p.probabilities ?? '') }
  }
}

function MonteCarlo({ controller, context }: { controller: WhatIfController; context: DialogContext }) {
  const { risk } = controller
  const { unitId, sheetId, sheets } = context
  const saved = useMemo(() => risk.model(unitId), [risk, unitId])
  const refOf = (cell: CellRef) => controller.refText({ sheetId: cell.sheetId, startRow: cell.row, endRow: cell.row, startColumn: cell.column, endColumn: cell.column } as RangeRef, context)
  const [inputs, setInputs] = useState<DraftInput[]>(() => saved.inputs.map((input) => ({
    id: input.id, ref: input.broken ? '#REF!' : refOf(input.cell), kind: input.distribution.kind, params: paramsOf(input.distribution),
    lower: input.truncation?.lower != null ? String(input.truncation.lower) : '', upper: input.truncation?.upper != null ? String(input.truncation.upper) : '',
  })))
  const [outputs, setOutputs] = useState<DraftOutput[]>(() => saved.outputs.map((output) => ({ id: output.id, ref: output.broken ? '#REF!' : refOf(output.cell), threshold: output.threshold != null ? String(output.threshold) : '' })))
  const [correlations, setCorrelations] = useState<DraftCorrelation[]>(() => saved.correlations.map((c) => ({ ...c, r: String(c.r) })))
  const [trials, setTrials] = useState(String(saved.trials ?? DEFAULT_TRIALS))
  const [seed, setSeed] = useState(saved.seed === null ? '' : String(saved.seed))
  const [raw, setRaw] = useState(saved.rawTrials)
  const [addInputs, setAddInputs] = useState(() => (context.selection ? controller.refText(context.selection, context) : ''))
  const [addOutputs, setAddOutputs] = useState('')
  const [error, setError] = useState<string | null>(() => (
    saved.inputs.some((input) => input.broken) || saved.outputs.some((output) => output.broken)
      ? 'Some cells of this set-up were deleted (#REF!). Pick their cells again or remove them before running.'
      : null
  ))
  const [progress, setProgress] = useState<{ done: number; total: number } | null>(null)
  const cancelled = useRef(false)
  const riskCells = useMemo(() => risk.riskCells(unitId), [risk, unitId])

  const close = () => {
    cancelled.current = true
    controller.close('monte-carlo')
    controller.focusGrid()
  }
  const numberAt = (cell: CellRef) => {
    const value = risk.access.value(unitId, cell)
    return typeof value === 'number' ? value : 0
  }

  const add = () => {
    const cells = parseCellList(addInputs, sheets, sheetId, 200)
    if (!cells || !cells.length) return setError('Add inputs: enter cells such as C6 or C6:C9.')
    const taken = new Set(inputs.map((input) => input.ref.toUpperCase()))
    const fresh = cells.map((cell) => ({ cell, ref: refOf(cell) })).filter(({ ref }) => !taken.has(ref.toUpperCase()))
    setInputs((previous) => [...previous, ...fresh.map(({ cell, ref }) => ({ id: newId('in'), ref, kind: 'normal' as const, params: defaultsFor('normal', numberAt(cell)), lower: '', upper: '' }))])
    setAddInputs('')
    setError(null)
  }
  const addOutput = () => {
    const cells = parseCellList(addOutputs, sheets, sheetId, 50)
    if (!cells || !cells.length) return setError('Add outputs: enter cells such as C56.')
    const taken = new Set(outputs.map((output) => output.ref.toUpperCase()))
    setOutputs((previous) => [...previous, ...cells.map(refOf).filter((ref) => !taken.has(ref.toUpperCase())).map((ref) => ({ id: newId('out'), ref, threshold: '' }))])
    setAddOutputs('')
    setError(null)
  }
  const patchInput = (id: string, change: Partial<DraftInput>) => setInputs((previous) => previous.map((input) => (input.id === id ? { ...input, ...change } : input)))

  /** The draft as a model, or a message saying what to fix. */
  const build = (): RiskModel | string => {
    const model: RiskModel = { version: 1, inputs: [], outputs: [], correlations: [], trials: Number(trials), seed: seed.trim() === '' ? null : Number(seed), rawTrials: raw }
    for (const input of inputs) {
      if (hasRefError(input.ref)) return 'An input refers to a deleted cell (#REF!). Pick its cell again or remove it.'
      const cell = parseCellRef(input.ref, sheets, sheetId)
      if (!cell) return `"${input.ref}" is not a cell.`
      const lower = input.lower.trim() === '' ? null : Number(input.lower)
      const upper = input.upper.trim() === '' ? null : Number(input.upper)
      model.inputs.push({ id: input.id, cell, distribution: toDistribution(input.kind, input.params), ...(lower !== null || upper !== null ? { truncation: { lower, upper } } : {}) })
    }
    for (const output of outputs) {
      if (hasRefError(output.ref)) return 'An output refers to a deleted cell (#REF!). Pick its cell again or remove it.'
      const cell = parseCellRef(output.ref, sheets, sheetId)
      if (!cell) return `"${output.ref}" is not a cell.`
      const threshold = output.threshold.trim() === '' ? null : Number(output.threshold)
      if (threshold !== null && !Number.isFinite(threshold)) return `${output.ref}: the threshold must be a number.`
      model.outputs.push({ id: output.id, cell, ...(threshold !== null ? { threshold } : {}) })
    }
    for (const c of correlations) {
      const r = Number(c.r)
      if (!c.a || !c.b || c.a === c.b) return 'Each correlation needs two different inputs.'
      if (!Number.isFinite(r) || r < -1 || r > 1) return 'Correlations must be between −1 and 1.'
      model.correlations.push({ a: c.a, b: c.b, r })
    }
    const problems = modelProblems(model, { riskCells: riskCells.length })
    return problems.length ? problems.join(' ') : model
  }

  const save = (): RiskModel | null => {
    const model = build()
    if (typeof model === 'string') {
      setError(model)
      return null
    }
    try {
      return risk.setModel(model, unitId)
    } catch (problem) {
      setError(controller.describe(problem))
      return null
    }
  }

  const run = async () => {
    const model = save()
    if (!model) return
    cancelled.current = false
    setError(null)
    setProgress({ done: 0, total: model.trials })
    try {
      await controller.runMonteCarlo({
        onProgress: (done, total) => setProgress({ done, total }),
        isCancelled: () => cancelled.current,
      }, unitId)
      controller.close('monte-carlo')
    } catch (problem) {
      setError(controller.describe(problem))
      setProgress(null)
    }
  }

  const labelOf = (ref: string) => {
    const cell = parseCellRef(ref, sheets, sheetId)
    return cell ? risk.describeCell(unitId, cell, sheetId) : ref
  }

  if (progress) {
    const share = progress.total ? progress.done / progress.total : 0
    return (
      <div className="wi-dialog" role="status">
        <div>Running {progress.total.toLocaleString('en-US')} trials…</div>
        <div className="rk-progress"><div className="rk-progress__bar" style={{ width: `${Math.round(share * 100)}%` }} /></div>
        <div className="rk-muted">{progress.done.toLocaleString('en-US')} of {progress.total.toLocaleString('en-US')} done</div>
        <Buttons>
          <Button onClick={() => { cancelled.current = true }}>Stop and report</Button>
        </Buttons>
      </div>
    )
  }

  return (
    <DialogForm label="Monte Carlo simulation" onSubmit={() => void run()} onCancel={close}>
      <div className="rk-scroll">
        <fieldset className="wi-fieldset">
          <legend>Uncertain inputs</legend>
          {inputs.length === 0 && <div className="wi-note">No inputs yet. Pick cells below and choose Add.</div>}
          {inputs.map((input) => (
            <div className="rk-input" key={input.id}>
              <div className="rk-input__head">
                <span className="rk-label" title={labelOf(input.ref)}>{labelOf(input.ref)}</span>
                <select
                  className="wi-select rk-kind"
                  aria-label={`${input.ref}: distribution`}
                  value={input.kind}
                  onChange={(event) => {
                    const kind = event.target.value as DistributionKind
                    const cell = parseCellRef(input.ref, sheets, sheetId)
                    patchInput(input.id, { kind, params: defaultsFor(kind, cell ? numberAt(cell) : 0) })
                  }}
                >
                  {(Object.keys(DISTRIBUTION_LABELS) as DistributionKind[]).map((kind) => <option key={kind} value={kind}>{DISTRIBUTION_LABELS[kind]}</option>)}
                </select>
                <button type="button" className="rk-remove" aria-label={`Remove ${input.ref}`} title="Remove" onClick={() => {
                  setInputs((previous) => previous.filter((item) => item.id !== input.id))
                  setCorrelations((previous) => previous.filter((c) => c.a !== input.id && c.b !== input.id))
                }}>×</button>
              </div>
              <div className="rk-params">
                {PARAMS[input.kind].map(([key, label]) => (
                  <label key={key} className={input.kind === 'discrete' ? 'rk-param rk-param--wide' : 'rk-param'}>
                    <span>{label}</span>
                    <input className="wi-input" type="text" inputMode="decimal" value={input.params[key] ?? ''} onChange={(event) => patchInput(input.id, { params: { ...input.params, [key]: event.target.value } })} />
                  </label>
                ))}
                <label className="rk-param">
                  <span>Truncate ≥</span>
                  <input className="wi-input" type="text" inputMode="decimal" placeholder="none" value={input.lower} onChange={(event) => patchInput(input.id, { lower: event.target.value })} />
                </label>
                <label className="rk-param">
                  <span>≤</span>
                  <input className="wi-input" type="text" inputMode="decimal" placeholder="none" value={input.upper} onChange={(event) => patchInput(input.id, { upper: event.target.value })} />
                </label>
              </div>
            </div>
          ))}
          <div className="rk-add">
            <RefField label="Add input cells:" value={addInputs} onChange={setAddInputs} controller={controller} context={context} hint="Starts as Normal(value now, 10%)" />
            <Button onClick={add}>Add</Button>
          </div>
          {riskCells.length > 0 && (
            <div className="wi-note">
              Also uncertain: {riskCells.length} cell{riskCells.length === 1 ? '' : 's'} with RISK.* functions ({riskCells.slice(0, 6).map((cell) => cellName(cell)).join(', ')}{riskCells.length > 6 ? ', …' : ''}).
            </div>
          )}
        </fieldset>

        {inputs.length > 1 && (
          <fieldset className="wi-fieldset">
            <legend>Correlations (optional)</legend>
            {correlations.map((c, i) => (
              <div className="rk-row" key={i}>
                {(['a', 'b'] as const).map((side) => (
                  <select key={side} className="wi-select" aria-label={`Correlation ${i + 1}, input ${side === 'a' ? 1 : 2}`} value={c[side]} onChange={(event) => setCorrelations((previous) => previous.map((item, k) => (k === i ? { ...item, [side]: event.target.value } : item)))}>
                    <option value="">Choose…</option>
                    {inputs.map((input) => <option key={input.id} value={input.id}>{labelOf(input.ref)}</option>)}
                  </select>
                ))}
                <input className="wi-input rk-narrow" type="text" inputMode="decimal" aria-label={`Correlation ${i + 1}, coefficient`} value={c.r} onChange={(event) => setCorrelations((previous) => previous.map((item, k) => (k === i ? { ...item, r: event.target.value } : item)))} />
                <button type="button" className="rk-remove" aria-label="Remove correlation" onClick={() => setCorrelations((previous) => previous.filter((_, k) => k !== i))}>×</button>
              </div>
            ))}
            <Button onClick={() => setCorrelations((previous) => [...previous, { a: inputs[0].id, b: inputs[1].id, r: '0.5' }])}>Add correlation</Button>
          </fieldset>
        )}

        <fieldset className="wi-fieldset">
          <legend>Outputs</legend>
          {outputs.map((output) => (
            <div className="rk-row" key={output.id}>
              <span className="rk-label" title={labelOf(output.ref)}>{labelOf(output.ref)}</span>
              <label className="rk-param">
                <span>Threshold</span>
                <input className="wi-input" type="text" inputMode="decimal" placeholder="none" value={output.threshold} onChange={(event) => setOutputs((previous) => previous.map((item) => (item.id === output.id ? { ...item, threshold: event.target.value } : item)))} />
              </label>
              <button type="button" className="rk-remove" aria-label={`Remove ${output.ref}`} onClick={() => setOutputs((previous) => previous.filter((item) => item.id !== output.id))}>×</button>
            </div>
          ))}
          <div className="rk-add">
            <RefField label="Add output cells:" value={addOutputs} onChange={setAddOutputs} controller={controller} context={context} />
            <Button onClick={addOutput}>Add</Button>
          </div>
        </fieldset>

        <div className="rk-row">
          <Field label="Trials:">
            {(id) => <input id={id} className="wi-input rk-narrow" type="number" min="1" step="1" value={trials} onChange={(event) => setTrials(event.target.value)} />}
          </Field>
          <Field label="Seed:" hint="Blank: a new seed each run">
            {(id) => <input id={id} className="wi-input rk-narrow" type="number" min="0" step="1" value={seed} onChange={(event) => setSeed(event.target.value)} />}
          </Field>
        </div>
        <label className="wi-check">
          <input type="checkbox" checked={raw} onChange={(event) => setRaw(event.target.checked)} />
          Also write every trial to a sheet (at most 100,000 rows)
        </label>
      </div>
      <ErrorText>{error}</ErrorText>
      <Buttons>
        <Button primary submit>Run</Button>
        <Button onClick={() => { if (save()) setError(null) }}>Save</Button>
        <Button onClick={close}>Close</Button>
      </Buttons>
    </DialogForm>
  )
}
