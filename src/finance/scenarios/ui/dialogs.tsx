/**
 * The scenario dialogs (Finance › Scenarios): the manager, Compare, Tornado and the
 * Sensitivity Grid. Modal frames from src/workbook/ui/common (Escape closes, focus starts
 * inside and returns afterwards; full screen in the phone layout). Everything from the
 * workbook is rendered as text.
 */
import { useEffect, useId, useState, useSyncExternalStore } from 'react'
import { Dialog } from '../../../workbook/ui/common'
import '../../../workbook/ui/workbook.css'
import type { ScenarioController } from '../runtime'
import type { Generator, ScenarioSet, ScenarioValue } from '../model'
import { MAX_GRID } from '../model'
import './scenarios.css'

type Props = { controller: ScenarioController }

function useVersion(controller: ScenarioController): number {
  return useSyncExternalStore(controller.subscribe, controller.getVersion)
}

export function DialogHost({ controller }: Props) {
  useVersion(controller)
  switch (controller.dialog) {
    case 'manager': return <ManagerDialog controller={controller} />
    case 'compare': return <CompareDialog controller={controller} />
    case 'tornado': return <TornadoDialog controller={controller} />
    case 'grid': return <GridDialog controller={controller} />
    default: return null
  }
}

const list = (text: string) => text.split(/[,;\n]/).map((part) => part.trim()).filter(Boolean)
const valueText = (value: ScenarioValue) => (value === null ? '' : String(value))
function parseValue(text: string): ScenarioValue {
  const trimmed = text.trim()
  if (!trimmed) return null
  const percent = /^(-?[\d.]+)\s*%$/.exec(trimmed)
  if (percent && Number.isFinite(Number(percent[1]))) return Number(percent[1]) / 100
  const number = Number(trimmed.replace(/,(?=\d{3}\b)/g, ''))
  return Number.isFinite(number) ? number : trimmed
}

function Field({ label, children, hint }: { label: string; hint?: string; children: (id: string) => React.ReactNode }) {
  const id = useId()
  const hintId = `${id}-hint`
  return (
    <div className="scn-field">
      <label htmlFor={id}>{label}</label>
      {children(id)}
      {hint && <span id={hintId} className="wb-muted scn-hint">{hint}</span>}
    </div>
  )
}

function Problem({ text }: { text: string | null }) {
  return <div className="wb-error scn-error" role="alert">{text ?? ''}</div>
}

/** Runs an action, showing its error in the dialog. */
function useAction(): [string | null, boolean, (action: () => Promise<unknown>) => Promise<boolean>, (text: string | null) => void] {
  const [error, setError] = useState<string | null>(null)
  const [busy, setBusy] = useState(false)
  const run = async (action: () => Promise<unknown>) => {
    setBusy(true)
    setError(null)
    try {
      await action()
      return true
    } catch (problem) {
      setError(problem instanceof Error ? problem.message : String(problem))
      return false
    } finally {
      setBusy(false)
    }
  }
  return [error, busy, run, setError]
}

// ------------------------------------------------------------------ manager

function ManagerDialog({ controller }: Props) {
  const svc = controller.svc!
  const unitId = controller.unitId()
  const set = svc.current(unitId)
  return (
    <Dialog title="Scenarios" onClose={() => controller.close()} className="scn-dialog" footer={<button type="button" onClick={() => controller.close()}>Close</button>}>
      {set ? <SetEditor controller={controller} set={set} /> : <CreateSet controller={controller} />}
    </Dialog>
  )
}

function CreateSet({ controller }: Props) {
  const [inputs, setInputs] = useState(controller.selection)
  const [names, setNames] = useState('Base, Bull, Bear')
  const [error, busy, run] = useAction()
  const create = () => run(() => controller.svc!.createSet(list(inputs), { scenarios: list(names) }, controller.unitId()))
  return (
    <div className="scn-stack">
      <p className="wb-muted">A scenario set gives each input a value per scenario. Switching scenario is live: a selector cell drives the model through formulas, so nothing is overwritten.</p>
      <Field label="Input cells or names" hint="Typed-in values, e.g. C6, C7 or Growth, Margin. Cells get a defined name.">
        {(id) => <input id={id} type="text" data-autofocus value={inputs} onChange={(e) => setInputs(e.target.value)} spellCheck={false} autoComplete="off" />}
      </Field>
      <Field label="Scenarios" hint="Comma-separated; the first is the base case.">
        {(id) => <input id={id} type="text" value={names} onChange={(e) => setNames(e.target.value)} autoComplete="off" />}
      </Field>
      <Problem text={error} />
      <div className="scn-actions"><button type="button" className="scn-primary" disabled={busy} onClick={() => void create()}>Create scenario set</button></div>
    </div>
  )
}

function SetEditor({ controller, set }: Props & { set: ScenarioSet }) {
  const svc = controller.svc!
  const unitId = controller.unitId()
  const [draft, setDraft] = useState<Record<string, Record<string, string>>>({})
  const [newScenario, setNewScenario] = useState('')
  const [newInputs, setNewInputs] = useState('')
  const [renameFrom, setRenameFrom] = useState(set.scenarios[0]?.name ?? '')
  const [renameTo, setRenameTo] = useState('')
  const [blockAt, setBlockAt] = useState('')
  const [error, busy, run] = useAction()
  const active = svc.activeScenario(unitId)
  const block = svc.readBlock(unitId, set)
  const edited = Object.keys(draft).length > 0
  const cell = (input: string, scenarioId: string) => draft[input]?.[scenarioId] ?? valueText(set.values[input]?.[scenarioId] ?? null)
  const edit = (input: string, scenarioId: string, text: string) => setDraft((d) => ({ ...d, [input]: { ...d[input], [scenarioId]: text } }))
  const saveValues = () => run(async () => {
    const values: Record<string, Record<string, ScenarioValue>> = {}
    for (const [input, row] of Object.entries(draft)) {
      values[input] = {}
      for (const [scenarioId, text] of Object.entries(row)) values[input][set.scenarios.find((s) => s.id === scenarioId)!.name] = parseValue(text)
    }
    await svc.setValues(values, unitId)
    setDraft({})
  })

  return (
    <div className="scn-stack">
      <div className="scn-row">
        <Field label="Active scenario">
          {(id) => (
            <select id={id} value={active ?? ''} disabled={!block || busy} onChange={(e) => void run(() => svc.switchTo(e.target.value, unitId))}>
              {set.scenarios.map((s) => <option key={s.id} value={s.name}>{s.name}</option>)}
            </select>
          )}
        </Field>
        <p className="wb-muted scn-status" aria-live="polite">
          {block
            ? `Inputs block on ${svc.access.sheetName(unitId, block.sheetId)}. ${Object.keys(set.linked).length} of ${set.inputs.length} inputs linked.`
            : 'No inputs block yet: insert one to switch scenarios live.'}
        </p>
      </div>
      <div className="scn-table-wrap">
        <table className="wb-table scn-table">
          <caption className="scn-visually-hidden">Scenario values by input</caption>
          <thead>
            <tr>
              <th scope="col">Input</th>
              {set.scenarios.map((s) => <th key={s.id} scope="col">{s.name}</th>)}
              <th scope="col">Linked</th>
              <th scope="col"><span className="scn-visually-hidden">Actions</span></th>
            </tr>
          </thead>
          <tbody>
            {set.inputs.map((input) => (
              <tr key={input.name}>
                <th scope="row">{input.name}</th>
                {set.scenarios.map((s) => (
                  <td key={s.id}>
                    <input type="text" className="scn-cell" aria-label={`${input.name}, ${s.name}`} value={cell(input.name, s.id)} onChange={(e) => edit(input.name, s.id, e.target.value)} />
                  </td>
                ))}
                <td>{set.linked[input.name] ? 'Yes' : 'No'}</td>
                <td>
                  {set.linked[input.name]
                    ? <button type="button" className="scn-link" disabled={busy} onClick={() => void run(() => svc.unlinkInputs([input.name], unitId))} aria-label={`Unlink ${input.name}`}>Unlink</button>
                    : <button type="button" className="scn-link" disabled={busy} onClick={() => void run(() => svc.linkInputs([input.name], unitId))} aria-label={`Link ${input.name}`}>Link</button>}
                  <button type="button" className="scn-link" disabled={busy || set.inputs.length < 2} onClick={() => void run(() => svc.removeInput(input.name, unitId))} aria-label={`Remove ${input.name}`}>Remove</button>
                </td>
              </tr>
            ))}
          </tbody>
        </table>
      </div>
      <div className="scn-actions">
        <button type="button" className="scn-primary" disabled={busy || !edited} onClick={() => void saveValues()}>Save values</button>
        <button type="button" disabled={busy || !edited} onClick={() => setDraft({})}>Discard edits</button>
      </div>

      <fieldset className="scn-fieldset">
        <legend>Inputs block and links</legend>
        {!block && (
          <Field label="Place block at (cell)" hint="Leave empty for a new sheet called Scenario Inputs.">
            {(id) => <input id={id} type="text" value={blockAt} onChange={(e) => setBlockAt(e.target.value)} placeholder="e.g. Inputs!A1" autoComplete="off" />}
          </Field>
        )}
        <div className="scn-actions">
          {!block && <button type="button" disabled={busy} onClick={() => void run(() => svc.insertBlock(blockAt, unitId))}>Insert inputs block</button>}
          <button type="button" disabled={busy || set.inputs.every((i) => set.linked[i.name])} onClick={() => void run(() => svc.linkInputs(undefined, unitId))}>Link inputs</button>
        </div>
        <p className="wb-muted">Link inputs replaces each input cell with a reference to its Live cell and keeps its value as the Base value. Unlink puts the Base value back.</p>
      </fieldset>

      <fieldset className="scn-fieldset">
        <legend>Scenarios and inputs</legend>
        <div className="scn-row">
          <Field label="New scenario">
            {(id) => <input id={id} type="text" value={newScenario} onChange={(e) => setNewScenario(e.target.value)} autoComplete="off" />}
          </Field>
          <button type="button" disabled={busy || !newScenario.trim()} onClick={() => void run(async () => { await svc.addScenario(newScenario, active ?? undefined, unitId); setNewScenario('') })}>Add scenario</button>
        </div>
        <div className="scn-row">
          <Field label="Scenario to rename or delete">
            {(id) => (
              <select id={id} value={renameFrom} onChange={(e) => setRenameFrom(e.target.value)}>
                {set.scenarios.map((s) => <option key={s.id} value={s.name}>{s.name}</option>)}
              </select>
            )}
          </Field>
          <Field label="New name">
            {(id) => <input id={id} type="text" value={renameTo} onChange={(e) => setRenameTo(e.target.value)} autoComplete="off" />}
          </Field>
          <button type="button" disabled={busy || !renameTo.trim()} onClick={() => void run(async () => { await svc.renameScenario(renameFrom, renameTo, unitId); setRenameFrom(renameTo.trim()); setRenameTo('') })}>Rename</button>
          <button type="button" disabled={busy || set.scenarios.length < 2} onClick={() => void run(() => svc.deleteScenario(renameFrom, unitId))}>Delete scenario</button>
        </div>
        <div className="scn-row">
          <Field label="Add input cells or names">
            {(id) => <input id={id} type="text" value={newInputs} onChange={(e) => setNewInputs(e.target.value)} placeholder={controller.selection || 'e.g. C8'} autoComplete="off" spellCheck={false} />}
          </Field>
          <button type="button" disabled={busy || !newInputs.trim()} onClick={() => void run(async () => { await svc.addInputs(list(newInputs), unitId); setNewInputs('') })}>Add inputs</button>
        </div>
      </fieldset>
      <Problem text={error} />
      <div className="scn-actions scn-actions--end">
        <button type="button" disabled={busy} onClick={() => void run(() => svc.deleteSet(unitId))}>Delete scenario set</button>
      </div>
    </div>
  )
}

// ------------------------------------------------------------------ compare

function CompareDialog({ controller }: Props) {
  const svc = controller.svc!
  const unitId = controller.unitId()
  const set = svc.current(unitId)
  const [outputs, setOutputs] = useState(() => set?.outputs.join(', ') || controller.selection)
  const [chosen, setChosen] = useState<string[]>(() => set?.scenarios.map((s) => s.name) ?? [])
  const [notebook, setNotebook] = useState(false)
  const [error, busy, run] = useAction()
  const create = async () => {
    const ok = await run(() => svc.compareReport(list(outputs), unitId, chosen, { notebook }))
    if (ok) controller.close()
  }
  return (
    <Dialog
      title="Compare Scenarios"
      onClose={() => controller.close()}
      className="scn-dialog"
      footer={<><button type="button" onClick={() => controller.close()}>Cancel</button><button type="button" className="scn-primary" disabled={busy || !set || !chosen.length} onClick={() => void create()}>{busy ? 'Calculating…' : 'Create report'}</button></>}
    >
      {!set ? <p className="wb-muted">This workbook has no scenario set yet. Create one in Scenarios….</p> : (
        <div className="scn-stack">
          <p className="wb-muted">Each output under each scenario, calculated without switching the workbook, on a new sheet with the differences from {set.scenarios[0].name}.</p>
          <Field label="Output cells or names" hint="e.g. NPV, Model!C20">
            {(id) => <input id={id} type="text" data-autofocus value={outputs} onChange={(e) => setOutputs(e.target.value)} spellCheck={false} autoComplete="off" />}
          </Field>
          <fieldset className="scn-fieldset">
            <legend>Scenarios</legend>
            <div className="scn-checks">
              {set.scenarios.map((s) => (
                <label key={s.id} className="wb-row">
                  <input type="checkbox" checked={chosen.includes(s.name)} onChange={(e) => setChosen((c) => (e.target.checked ? set.scenarios.map((x) => x.name).filter((n) => n === s.name || c.includes(n)) : c.filter((n) => n !== s.name)))} />
                  {s.name}
                </label>
              ))}
            </div>
          </fieldset>
          <label className="wb-row">
            <input type="checkbox" checked={notebook} onChange={(e) => setNotebook(e.target.checked)} />
            Also add a notebook page with the table (View › Notebook)
          </label>
          <Problem text={error} />
        </div>
      )}
    </Dialog>
  )
}

// ------------------------------------------------------------------ tornado

function TornadoDialog({ controller }: Props) {
  const svc = controller.svc!
  const unitId = controller.unitId()
  const set = svc.current(unitId)
  const [output, setOutput] = useState(() => set?.outputs[0] ?? '')
  const [inputs, setInputs] = useState(() => set?.inputs.map((i) => i.name).join(', ') || controller.selection)
  const [mode, setMode] = useState<'percent' | 'scenarios'>('percent')
  const [percent, setPercent] = useState('10')
  const [at, setAt] = useState('')
  const [explicit, setExplicit] = useState('')
  const [error, busy, run] = useAction()
  const saved = svc.tornados(unitId)
  const create = async () => {
    const pct = Number(percent) / 100
    const ok = await run(async () => {
      if (mode === 'percent' && !(pct > 0)) throw new Error('Enter a percentage greater than 0.')
      const own = explicitRanges(explicit)
      await svc.tornado({
        output,
        inputs: list(inputs).map((ref) => {
          const range = own.get(ref.toLowerCase())
          return range ? { ref, mode: 'values' as const, ...range } : { ref, mode }
        }),
        percent: pct,
        at,
      }, unitId)
    })
    if (ok) controller.close()
  }
  return (
    <Dialog
      title="Tornado Chart"
      onClose={() => controller.close()}
      className="scn-dialog"
      footer={<><button type="button" onClick={() => controller.close()}>Cancel</button><button type="button" className="scn-primary" disabled={busy} onClick={() => void create()}>{busy ? 'Calculating…' : 'Create'}</button></>}
    >
      <div className="scn-stack">
        <p className="wb-muted">Each input is moved to a low and a high value with the others where they are; the output's swings are sorted into a tornado chart with its table. Nothing is switched while it calculates.</p>
        <Field label="Output cell or name">
          {(id) => <input id={id} type="text" data-autofocus value={output} onChange={(e) => setOutput(e.target.value)} spellCheck={false} autoComplete="off" />}
        </Field>
        <Field label="Input cells or names" hint={set ? 'Defaults to the scenario set\'s inputs.' : undefined}>
          {(id) => <input id={id} type="text" value={inputs} onChange={(e) => setInputs(e.target.value)} spellCheck={false} autoComplete="off" />}
        </Field>
        <fieldset className="scn-fieldset">
          <legend>Low and high</legend>
          <label className="wb-row"><input type="radio" name="scn-tornado-mode" checked={mode === 'percent'} onChange={() => setMode('percent')} /> ± a percentage of each input's value</label>
          {mode === 'percent' && (
            <Field label="Change (±%)">
              {(id) => <input id={id} type="number" min="0" step="any" className="scn-narrow" value={percent} onChange={(e) => setPercent(e.target.value)} />}
            </Field>
          )}
          <label className="wb-row"><input type="radio" name="scn-tornado-mode" checked={mode === 'scenarios'} disabled={!set} onChange={() => setMode('scenarios')} /> Lowest and highest value across the scenarios</label>
        </fieldset>
        <Field label="Own low and high for some inputs (optional)" hint="One per line: name or cell, then low and high, e.g. Growth: 0.02, 0.08">
          {(id) => <textarea id={id} rows={2} value={explicit} onChange={(e) => setExplicit(e.target.value)} spellCheck={false} />}
        </Field>
        <Field label="Place at (cell)" hint="Leave empty for a new sheet called Tornado.">
          {(id) => <input id={id} type="text" value={at} onChange={(e) => setAt(e.target.value)} autoComplete="off" />}
        </Field>
        {saved.length > 0 && (
          <fieldset className="scn-fieldset">
            <legend>Tornados in this workbook</legend>
            <ul className="scn-list">
              {saved.map((t) => (
                <li key={t.id}>
                  <span>{t.outputLabel} on {t.sheetName}</span>
                  <span className={t.status === 'up to date' ? 'scn-ok' : 'scn-stale'}>{t.status === 'up to date' ? 'Up to date' : 'Out of date'}</span>
                  <button type="button" disabled={busy} onClick={() => void run(() => svc.recomputeTornado(t.id, unitId))} aria-label={`Recompute tornado of ${t.outputLabel} on ${t.sheetName}`}>Recompute</button>
                </li>
              ))}
            </ul>
          </fieldset>
        )}
        <Problem text={error} />
      </div>
    </Dialog>
  )
}

/** `Growth: 0.02, 0.08` lines, by lower-case input. Throws a readable message for a line it cannot read. */
function explicitRanges(text: string): Map<string, { low: number; high: number }> {
  const out = new Map<string, { low: number; high: number }>()
  for (const line of text.split('\n').map((l) => l.trim()).filter(Boolean)) {
    const match = /^(.+?)\s*[:=]\s*(-?[\d.eE+-]+%?)\s*[,;]\s*(-?[\d.eE+-]+%?)$/.exec(line)
    const low = match ? parseValue(match[2]) : null
    const high = match ? parseValue(match[3]) : null
    if (!match || typeof low !== 'number' || typeof high !== 'number') throw new Error(`"${line}": write the input, a colon, then low and high, e.g. Growth: 0.02, 0.08.`)
    out.set(match[1].trim().toLowerCase(), { low, high })
  }
  return out
}

// ------------------------------------------------------------------ two-way grid

type GenMode = 'steps' | 'around' | 'list'

function AxisFields({ legend, value, onChange }: { legend: string; value: AxisDraft; onChange: (next: AxisDraft) => void }) {
  const set = (change: Partial<AxisDraft>) => onChange({ ...value, ...change })
  return (
    <fieldset className="scn-fieldset">
      <legend>{legend}</legend>
      <Field label={`${legend}: input cell or name`}>
        {(id) => <input id={id} type="text" value={value.input} onChange={(e) => set({ input: e.target.value })} spellCheck={false} autoComplete="off" />}
      </Field>
      <Field label={`${legend}: values`}>
        {(id) => (
          <select id={id} value={value.mode} onChange={(e) => set({ mode: e.target.value as GenMode })}>
            <option value="around">± % around the value now</option>
            <option value="steps">Start, step and count</option>
            <option value="list">A list of values</option>
          </select>
        )}
      </Field>
      {value.mode === 'around' && (
        <div className="scn-row">
          <Field label={`${legend}: ±%`}>{(id) => <input id={id} type="number" step="any" min="0" className="scn-narrow" value={value.percent} onChange={(e) => set({ percent: e.target.value })} />}</Field>
          <Field label={`${legend}: count`}>{(id) => <input id={id} type="number" min="2" max={MAX_GRID} className="scn-narrow" value={value.count} onChange={(e) => set({ count: e.target.value })} />}</Field>
        </div>
      )}
      {value.mode === 'steps' && (
        <div className="scn-row">
          <Field label={`${legend}: start`}>{(id) => <input id={id} type="number" step="any" className="scn-narrow" value={value.start} onChange={(e) => set({ start: e.target.value })} />}</Field>
          <Field label={`${legend}: step`}>{(id) => <input id={id} type="number" step="any" className="scn-narrow" value={value.step} onChange={(e) => set({ step: e.target.value })} />}</Field>
          <Field label={`${legend}: count`}>{(id) => <input id={id} type="number" min="1" max={MAX_GRID} className="scn-narrow" value={value.count} onChange={(e) => set({ count: e.target.value })} />}</Field>
        </div>
      )}
      {value.mode === 'list' && (
        <Field label={`${legend}: list`} hint="Numbers separated by commas.">
          {(id) => <input id={id} type="text" value={value.list} onChange={(e) => set({ list: e.target.value })} autoComplete="off" />}
        </Field>
      )}
    </fieldset>
  )
}

interface AxisDraft {
  input: string
  mode: GenMode
  percent: string
  count: string
  start: string
  step: string
  list: string
}

const newAxis = (input: string): AxisDraft => ({ input, mode: 'around', percent: '20', count: '5', start: '', step: '', list: '' })

function generatorOf(axis: AxisDraft): Generator {
  switch (axis.mode) {
    case 'around': return { kind: 'around', percent: Number(axis.percent) / 100, count: Number(axis.count) }
    case 'steps': return { kind: 'steps', start: Number(axis.start), step: Number(axis.step), count: Number(axis.count) }
    case 'list': return { kind: 'list', values: list(axis.list).map(Number) }
  }
}

function GridDialog({ controller }: Props) {
  const svc = controller.svc!
  const unitId = controller.unitId()
  const set = svc.current(unitId)
  const [output, setOutput] = useState(() => set?.outputs[0] ?? controller.selection)
  const [rows, setRows] = useState(() => newAxis(set?.inputs[0]?.name ?? ''))
  const [columns, setColumns] = useState(() => newAxis(set?.inputs[1]?.name ?? ''))
  const [mode, setMode] = useState<'values' | 'table'>('values')
  const [at, setAt] = useState('')
  const [error, busy, run] = useAction()
  const [done, setDone] = useState<string | null>(null)
  const grid = controller.grid
  const running = !!grid?.running
  useEffect(() => () => controller.cancel(), [controller])
  const compute = async () => {
    setDone(null)
    const ok = await run(async () => {
      const result = await controller.runGrid({ output, rows: { input: rows.input, generator: generatorOf(rows) }, columns: { input: columns.input, generator: generatorOf(columns) } }, mode, at)
      setDone(result ? `Done: ${result.rowValues.length} × ${result.columnValues.length} values written.` : 'Cancelled: nothing was written.')
    })
    void ok
  }
  const percent = grid && grid.total ? Math.round((100 * grid.done) / grid.total) : 0
  return (
    <Dialog
      title="Sensitivity Grid"
      onClose={() => controller.close()}
      className="scn-dialog"
      footer={running
        ? <button type="button" onClick={() => controller.cancel()}>Cancel calculation</button>
        : <><button type="button" onClick={() => controller.close()}>Close</button><button type="button" className="scn-primary" disabled={busy} onClick={() => void compute()}>Calculate</button></>}
    >
      <div className="scn-stack">
        <p className="wb-muted">The output for every pair of values of two inputs (up to {MAX_GRID} × {MAX_GRID}), calculated in the background without changing the workbook, then written with a colour scale.</p>
        <Field label="Output cell or name">
          {(id) => <input id={id} type="text" data-autofocus value={output} onChange={(e) => setOutput(e.target.value)} spellCheck={false} autoComplete="off" />}
        </Field>
        <AxisFields legend="Rows" value={rows} onChange={setRows} />
        <AxisFields legend="Columns" value={columns} onChange={setColumns} />
        <fieldset className="scn-fieldset">
          <legend>Write as</legend>
          <label className="wb-row"><input type="radio" name="scn-grid-mode" checked={mode === 'values'} onChange={() => setMode('values')} /> Values, with a "computed at" note</label>
          <label className="wb-row"><input type="radio" name="scn-grid-mode" checked={mode === 'table'} onChange={() => setMode('table')} /> A live data table ({'{=TABLE()}'})</label>
        </fieldset>
        <Field label="Place at (cell)" hint="Leave empty for a new sheet called Sensitivity Grid.">
          {(id) => <input id={id} type="text" value={at} onChange={(e) => setAt(e.target.value)} autoComplete="off" />}
        </Field>
        {grid && (
          <div className="scn-progress">
            <div className="scn-progress__bar" role="progressbar" aria-label="Grid calculation" aria-valuemin={0} aria-valuemax={100} aria-valuenow={percent}>
              <div className="scn-progress__fill" style={{ width: `${percent}%` }} />
            </div>
            <span aria-live="polite">{running ? `Calculating… ${grid.done} of ${grid.total || '…'}` : done ?? (grid.cancelled ? 'Cancelled: nothing was written.' : '')}</span>
          </div>
        )}
        <Problem text={error} />
      </div>
    </Dialog>
  )
}
