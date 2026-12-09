/**
 * Data Analysis: Excel's list of analysis tools, then the chosen tool's own
 * form (input ranges, options, output options) in the same window. Each form
 * is described by a short field list; Random Number Generation and Sampling,
 * whose fields depend on a choice, have their own parts.
 */
import { useMemo, useState } from 'react'
import type { AnalysisController, DialogContext } from '../controller'
import { getController } from '../current'
import type { Distribution } from '../stats/random'
import { OverwriteError, type ToolRequest } from '../toolpak/service'
import { TOOL_LIST, type ToolId } from '../toolpak/tools'
import {
  Button, Buttons, Check, DialogForm, ErrorText, Field, NumberInput, parseNumber, Radio, RefField, RefInput,
} from './common'

type FieldSpec =
  | { key: string; kind: 'ref'; label: string; optional?: boolean }
  | { key: string; kind: 'grouped' }
  | { key: string; kind: 'check'; label: string; initial?: boolean }
  | { key: string; kind: 'number'; label: string; initial: string; integer?: boolean }
  /** A checkbox that switches a number on; the option is null when off. */
  | { key: string; kind: 'optional'; label: string; initial: string; on?: boolean }

const INPUT: FieldSpec = { key: 'input', kind: 'ref', label: 'Input Range:' }
const GROUPED: FieldSpec = { key: 'groupedBy', kind: 'grouped' }
const LABELS_ROW: FieldSpec = { key: 'labels', kind: 'check', label: 'Labels in First Row' }
const LABELS: FieldSpec = { key: 'labels', kind: 'check', label: 'Labels' }
const ALPHA: FieldSpec = { key: 'alpha', kind: 'number', label: 'Alpha:', initial: '0.05' }
const TWO_SAMPLES: FieldSpec[] = [
  { key: 'input1', kind: 'ref', label: 'Variable 1 Range:' },
  { key: 'input2', kind: 'ref', label: 'Variable 2 Range:' },
]
const HYPOTHESIS: FieldSpec = { key: 'hypothesized', kind: 'number', label: 'Hypothesized Mean Difference:', initial: '0' }

const FORMS: Record<Exclude<ToolId, 'random' | 'sampling'>, FieldSpec[]> = {
  'anova-single': [INPUT, GROUPED, LABELS_ROW, ALPHA],
  'anova-two-replication': [INPUT, { key: 'rowsPerSample', kind: 'number', label: 'Rows per sample:', initial: '', integer: true }, ALPHA],
  'anova-two': [INPUT, LABELS, ALPHA],
  correlation: [INPUT, GROUPED, LABELS_ROW],
  covariance: [INPUT, GROUPED, LABELS_ROW],
  descriptive: [
    INPUT, GROUPED, LABELS_ROW,
    { key: 'summary', kind: 'check', label: 'Summary statistics', initial: true },
    { key: 'confidence', kind: 'optional', label: 'Confidence Level for Mean (%):', initial: '95' },
    { key: 'kthLargest', kind: 'optional', label: 'Kth Largest:', initial: '1' },
    { key: 'kthSmallest', kind: 'optional', label: 'Kth Smallest:', initial: '1' },
  ],
  'exponential-smoothing': [
    INPUT, { key: 'damping', kind: 'number', label: 'Damping factor:', initial: '0.3' }, LABELS,
    { key: 'chart', kind: 'check', label: 'Chart Output' }, { key: 'standardErrors', kind: 'check', label: 'Standard Errors' },
  ],
  'f-test': [...TWO_SAMPLES, LABELS, ALPHA],
  fourier: [INPUT, LABELS_ROW, { key: 'inverse', kind: 'check', label: 'Inverse' }],
  histogram: [
    INPUT, { key: 'bins', kind: 'ref', label: 'Bin Range:', optional: true }, LABELS,
    { key: 'pareto', kind: 'check', label: 'Pareto (sorted histogram)' }, { key: 'cumulative', kind: 'check', label: 'Cumulative Percentage' },
    { key: 'chart', kind: 'check', label: 'Chart Output' },
  ],
  'moving-average': [
    INPUT, LABELS_ROW, { key: 'interval', kind: 'number', label: 'Interval:', initial: '3', integer: true },
    { key: 'chart', kind: 'check', label: 'Chart Output' }, { key: 'standardErrors', kind: 'check', label: 'Standard Errors' },
  ],
  'rank-percentile': [INPUT, GROUPED, LABELS_ROW],
  regression: [
    { key: 'inputY', kind: 'ref', label: 'Input Y Range:' }, { key: 'inputX', kind: 'ref', label: 'Input X Range:' }, LABELS,
    { key: 'constantZero', kind: 'check', label: 'Constant is Zero' },
    { key: 'confidence', kind: 'optional', label: 'Confidence Level (%):', initial: '95' },
    { key: 'residuals', kind: 'check', label: 'Residuals' }, { key: 'standardizedResiduals', kind: 'check', label: 'Standardized Residuals' },
    { key: 'residualPlots', kind: 'check', label: 'Residual Plots' }, { key: 'lineFitPlots', kind: 'check', label: 'Line Fit Plots' },
    { key: 'normalProbabilityPlots', kind: 'check', label: 'Normal Probability Plots' },
  ],
  't-test-paired': [...TWO_SAMPLES, HYPOTHESIS, LABELS, ALPHA],
  't-test-equal': [...TWO_SAMPLES, HYPOTHESIS, LABELS, ALPHA],
  't-test-unequal': [...TWO_SAMPLES, HYPOTHESIS, LABELS, ALPHA],
  'z-test': [
    ...TWO_SAMPLES, HYPOTHESIS,
    { key: 'variance1', kind: 'number', label: 'Variable 1 Variance (known):', initial: '' },
    { key: 'variance2', kind: 'number', label: 'Variable 2 Variance (known):', initial: '' },
    LABELS, ALPHA,
  ],
}

export function DataAnalysisDialog() {
  const controller = getController()
  const context = useMemo(() => controller?.context() ?? null, [controller])
  const [tool, setTool] = useState<ToolId | null>(null)
  const [picked, setPicked] = useState<ToolId>('descriptive')
  if (!controller || !context) return null
  const close = () => {
    controller.close('data-analysis')
    controller.focusGrid()
  }
  if (!tool) {
    return (
      <DialogForm label="Data Analysis" onSubmit={() => setTool(picked)} onCancel={close} className="an-tools">
        <label className="wi-label" htmlFor="an-tool-list">Analysis Tools</label>
        <select id="an-tool-list" className="wi-list" size={12} value={picked} autoFocus onChange={(event) => setPicked(event.target.value as ToolId)} onDoubleClick={() => setTool(picked)}>
          {TOOL_LIST.map((item) => <option key={item.id} value={item.id}>{item.label}</option>)}
        </select>
        <Buttons>
          <Button primary submit>OK</Button>
          <Button onClick={close}>Cancel</Button>
        </Buttons>
      </DialogForm>
    )
  }
  return <ToolForm key={tool} tool={tool} controller={controller} context={context} onBack={() => setTool(null)} onClose={close} />
}

function ToolForm(props: { tool: ToolId; controller: AnalysisController; context: DialogContext; onBack: () => void; onClose: () => void }) {
  const { tool, controller, context } = props
  const label = TOOL_LIST.find((item) => item.id === tool)!.label
  const fields = tool === 'random' || tool === 'sampling' ? [] : FORMS[tool]
  const selection = context.selection ? controller.refText(context.selection, context) : ''
  const [values, setValues] = useState<Record<string, string | boolean>>(() => {
    const out: Record<string, string | boolean> = {}
    for (const field of fields) {
      if (field.kind === 'ref') out[field.key] = field.key === 'input' || field.key === 'input1' || field.key === 'inputY' ? selection : ''
      else if (field.kind === 'grouped') out[field.key] = 'columns'
      else if (field.kind === 'check') out[field.key] = field.initial ?? false
      else if (field.kind === 'number') out[field.key] = field.initial
      else {
        out[field.key] = field.initial
        out[`${field.key}?`] = field.on ?? false
      }
    }
    return out
  })
  const [output, setOutput] = useState<'range' | 'sheet'>('sheet')
  const [outputRange, setOutputRange] = useState('')
  const [sheetName, setSheetName] = useState('')
  const [extra, setExtra] = useState<Record<string, string>>({
    variables: '1', count: '', distribution: 'uniform', from: '0', to: '1', mean: '0', sd: '1', p: '0.5', trials: '10', lambda: '1',
    step: '1', repeatNumber: '1', repeatSequence: '1', valuesRange: '', seed: '', method: 'periodic', period: '', samples: '', input: selection, labels: '',
  })
  const [error, setError] = useState<string | null>(null)
  const [confirm, setConfirm] = useState(false)
  const [busy, setBusy] = useState(false)
  const set = (key: string) => (value: string | boolean) => setValues((current) => ({ ...current, [key]: value }))
  const setX = (key: string) => (value: string) => setExtra((current) => ({ ...current, [key]: value }))

  const options = (): Record<string, unknown> => {
    const out: Record<string, unknown> = {}
    for (const field of fields) {
      const value = values[field.key]
      if (field.kind === 'ref') {
        if (!field.optional && !String(value).trim()) throw new Error(`${field.label.replace(/:$/, '')}: enter a reference.`)
        out[field.key] = String(value).trim() || null
      } else if (field.kind === 'grouped' || field.kind === 'check') out[field.key] = value
      else if (field.kind === 'number') {
        const number = parseNumber(String(value))
        if (number === null || (field.integer && !Number.isInteger(number))) throw new Error(`${field.label.replace(/:$/, '')}: enter a ${field.integer ? 'whole ' : ''}number.`)
        out[field.key] = number
      } else if (values[`${field.key}?`]) {
        const number = parseNumber(String(value))
        if (number === null) throw new Error(`${field.label.replace(/:$/, '')}: enter a number.`)
        out[field.key] = number
      } else out[field.key] = null
    }
    if (tool === 'sampling') {
      if (!extra.input.trim()) throw new Error('Input Range: enter a reference.')
      out.input = extra.input.trim()
      out.labels = extra.labels === 'true'
      out.method = extra.method
      const number = parseNumber(extra.method === 'periodic' ? extra.period : extra.samples)
      if (number === null) throw new Error(extra.method === 'periodic' ? 'Period: enter a number.' : 'Number of Samples: enter a number.')
      if (extra.method === 'periodic') out.period = number
      else out.count = number
    }
    if (tool === 'random') {
      const num = (key: string, what: string) => {
        const value = parseNumber(extra[key])
        if (value === null) throw new Error(`${what}: enter a number.`)
        return value
      }
      const count = parseNumber(extra.count)
      if (count === null) throw new Error('Number of Random Numbers: enter a number.')
      out.variables = num('variables', 'Number of Variables')
      out.count = count
      out.seed = extra.seed.trim() ? num('seed', 'Random Seed') : null
      const kind = extra.distribution
      let distribution: Distribution
      if (kind === 'uniform') distribution = { kind, from: num('from', 'Between'), to: num('to', 'and') }
      else if (kind === 'normal') distribution = { kind, mean: num('mean', 'Mean'), sd: num('sd', 'Standard deviation') }
      else if (kind === 'bernoulli') distribution = { kind, p: num('p', 'p Value') }
      else if (kind === 'binomial') distribution = { kind, p: num('p', 'p Value'), trials: num('trials', 'Number of trials') }
      else if (kind === 'poisson') distribution = { kind, lambda: num('lambda', 'Lambda') }
      else if (kind === 'patterned') {
        distribution = { kind, from: num('from', 'From'), to: num('to', 'to'), step: num('step', 'in steps of'), repeatNumber: num('repeatNumber', 'repeating each number'), repeatSequence: num('repeatSequence', 'repeating each sequence') }
      } else {
        if (!extra.valuesRange.trim()) throw new Error('Value and Probability Input Range: enter a reference.')
        const raw = controller.toolpak.access.read(context.unitId, controller.toolpak.access.range(extra.valuesRange, context.unitId, context.sheetId, 'Value and Probability Input Range'))
        if (raw.some((row) => row.length !== 2 || typeof row[0] !== 'number' || typeof row[1] !== 'number')) {
          throw new Error('Value and Probability Input Range must be two columns of numbers.')
        }
        distribution = { kind: 'discrete', values: raw.map((row) => row[0] as number), probabilities: raw.map((row) => row[1] as number) }
      }
      out.distribution = distribution
    }
    return out
  }

  const run = async (overwrite = false) => {
    setError(null)
    let request: ToolRequest
    try {
      if (output === 'range' && !outputRange.trim()) throw new Error('Output Range: enter a reference.')
      request = { tool, options: options() as ToolRequest['options'], output: output === 'range' ? { kind: 'range', ref: outputRange } : { kind: 'sheet', name: sheetName }, overwrite }
    } catch (problem) {
      return setError(problem instanceof Error ? problem.message : String(problem))
    }
    setBusy(true)
    try {
      await controller.runTool(request)
      props.onClose()
    } catch (problem) {
      if (problem instanceof OverwriteError) {
        setConfirm(true)
        setError(problem.message)
      } else setError(controller.describe(problem))
    } finally {
      setBusy(false)
    }
  }

  const renderField = (field: FieldSpec) => {
    switch (field.kind) {
      case 'ref':
        return <RefField key={field.key} label={field.label} value={String(values[field.key])} onChange={set(field.key)} controller={controller} context={context} autoFocus={field.key === fields[0]?.key} />
      case 'grouped':
        return (
          <Field key={field.key} label="Grouped By:">
            {() => (
              <div className="an-row" role="radiogroup" aria-label="Grouped By">
                <Radio name="grouped" label="Columns" checked={values.groupedBy === 'columns'} onChange={() => set('groupedBy')('columns')} />
                <Radio name="grouped" label="Rows" checked={values.groupedBy === 'rows'} onChange={() => set('groupedBy')('rows')} />
              </div>
            )}
          </Field>
        )
      case 'check':
        return <Check key={field.key} label={field.label} checked={!!values[field.key]} onChange={set(field.key)} />
      case 'number':
        return <Field key={field.key} label={field.label}>{(id) => <NumberInput id={id} value={String(values[field.key])} onChange={set(field.key)} width={110} />}</Field>
      case 'optional':
        return (
          <div key={field.key} className="an-row">
            <Check label={field.label} checked={!!values[`${field.key}?`]} onChange={set(`${field.key}?`)} />
            <NumberInput value={String(values[field.key])} onChange={set(field.key)} width={80} disabled={!values[`${field.key}?`]} label={field.label} />
          </div>
        )
    }
  }

  return (
    <DialogForm label={label} onSubmit={() => void run(confirm)} onCancel={props.onClose}>
      <div className="an-section">{label}</div>
      <div className="an-scroll">
        {fields.map(renderField)}
        {tool === 'sampling' && (
          <>
            <RefField label="Input Range:" value={extra.input} onChange={setX('input')} controller={controller} context={context} autoFocus />
            <Check label="Labels" checked={extra.labels === 'true'} onChange={(on) => setX('labels')(on ? 'true' : '')} />
            <div className="an-row" role="radiogroup" aria-label="Sampling Method">
              <Radio name="sampling" label="Periodic" checked={extra.method === 'periodic'} onChange={() => setX('method')('periodic')} />
              <NumberInput value={extra.period} onChange={setX('period')} width={70} disabled={extra.method !== 'periodic'} label="Period" />
              <Radio name="sampling" label="Random" checked={extra.method === 'random'} onChange={() => setX('method')('random')} />
              <NumberInput value={extra.samples} onChange={setX('samples')} width={70} disabled={extra.method !== 'random'} label="Number of Samples" />
            </div>
          </>
        )}
        {tool === 'random' && <RandomFields extra={extra} setX={setX} controller={controller} context={context} />}
        <fieldset className="wi-fieldset">
          <legend>Output options</legend>
          <div className="an-row">
            <Radio name="output" label="Output Range:" checked={output === 'range'} onChange={() => setOutput('range')} />
            <div style={{ flex: 1, minWidth: 140 }}>
              <RefInput value={outputRange} onChange={(value) => { setOutputRange(value); setOutput('range'); setConfirm(false) }} controller={controller} context={context} label="Output Range" placeholder="Top-left cell" />
            </div>
          </div>
          <div className="an-row">
            <Radio name="output" label="New Worksheet Ply:" checked={output === 'sheet'} onChange={() => setOutput('sheet')} />
            <input className="wi-input" style={{ flex: 1, minWidth: 140 }} value={sheetName} aria-label="New worksheet name" placeholder="Sheet name (optional)" onChange={(event) => { setSheetName(event.target.value); setOutput('sheet') }} />
          </div>
          <Radio name="output" label="New Workbook" checked={false} disabled onChange={() => {}} title="This app holds one workbook at a time: use New Worksheet Ply." />
        </fieldset>
      </div>
      <ErrorText>{error}</ErrorText>
      <Buttons>
        <Button onClick={props.onBack} disabled={busy}>Back</Button>
        <Button primary submit disabled={busy}>{confirm ? 'Overwrite' : 'OK'}</Button>
        <Button onClick={props.onClose}>Cancel</Button>
      </Buttons>
    </DialogForm>
  )
}

function RandomFields(props: { extra: Record<string, string>; setX: (key: string) => (value: string) => void; controller: AnalysisController; context: DialogContext }) {
  const { extra, setX } = props
  const number = (key: string, label: string) => <Field key={key} label={label}>{(id) => <NumberInput id={id} value={extra[key]} onChange={setX(key)} width={110} />}</Field>
  return (
    <>
      {number('variables', 'Number of Variables:')}
      {number('count', 'Number of Random Numbers:')}
      <Field label="Distribution:">
        {(id) => (
          <select id={id} className="wi-select" value={extra.distribution} onChange={(event) => setX('distribution')(event.target.value)}>
            <option value="uniform">Uniform</option>
            <option value="normal">Normal</option>
            <option value="bernoulli">Bernoulli</option>
            <option value="binomial">Binomial</option>
            <option value="poisson">Poisson</option>
            <option value="patterned">Patterned</option>
            <option value="discrete">Discrete</option>
          </select>
        )}
      </Field>
      <div className="an-section">Parameters</div>
      {extra.distribution === 'uniform' && <>{number('from', 'Between:')}{number('to', 'and:')}</>}
      {extra.distribution === 'normal' && <>{number('mean', 'Mean =')}{number('sd', 'Standard deviation =')}</>}
      {extra.distribution === 'bernoulli' && number('p', 'p Value =')}
      {extra.distribution === 'binomial' && <>{number('p', 'p Value =')}{number('trials', 'Number of trials =')}</>}
      {extra.distribution === 'poisson' && number('lambda', 'Lambda =')}
      {extra.distribution === 'patterned' && <>{number('from', 'From:')}{number('to', 'to:')}{number('step', 'in steps of:')}{number('repeatNumber', 'repeating each number:')}{number('repeatSequence', 'repeating the sequence:')}</>}
      {extra.distribution === 'discrete' && (
        <RefField label="Value and Probability Input Range:" value={extra.valuesRange} onChange={setX('valuesRange')} controller={props.controller} context={props.context} />
      )}
      {number('seed', 'Random Seed:')}
    </>
  )
}
