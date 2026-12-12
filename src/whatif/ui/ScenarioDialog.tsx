/**
 * Scenario Manager: the list of the sheet's scenarios, and the smaller forms
 * Excel opens from it (add or edit, merge, summary) shown in the same dialog.
 */
import { useEffect, useMemo, useState } from 'react'
import type { DialogContext, WhatIfController } from '../controller'
import { getController } from '../current'
import { cellName, type CellRef, type CellValue, parseCellList, parseConstant } from '../refs'
import { MAX_CHANGING_CELLS } from '../scenarios'
import type { Scenario } from '../state'
import { Button, Buttons, DialogForm, ErrorText, Field, RefField } from './common'

type View = { kind: 'list' } | { kind: 'edit'; scenario: Scenario | null } | { kind: 'merge' } | { kind: 'summary' } | { kind: 'compare' }

export function ScenarioDialog() {
  const controller = getController()
  const context = useMemo(() => controller?.context() ?? null, [controller])
  if (!controller || !context) return null
  return <ScenarioManager controller={controller} context={context} />
}

const cellsText = (cells: Array<{ row: number; column: number; broken?: true }>) => cells.map((cell) => (cell.broken ? '#REF!' : cellName(cell, true))).join(',')
const valueText = (value: CellValue) => (value === null ? '' : typeof value === 'boolean' ? (value ? 'TRUE' : 'FALSE') : String(value))
const stamp = (time: number) => (time ? new Date(time).toLocaleString(undefined, { dateStyle: 'medium', timeStyle: 'short' }) : '')

function ScenarioManager({ controller, context }: { controller: WhatIfController; context: DialogContext }) {
  const { service } = controller
  const { unitId, sheetId } = context
  const [view, setView] = useState<View>({ kind: 'list' })
  const [version, setVersion] = useState(0)
  const [selectedId, setSelectedId] = useState<string | null>(null)
  const [error, setError] = useState<string | null>(null)

  // Undo and redo change the list behind the dialog's back.
  useEffect(() => service.store.subscribe((event) => {
    if (event.type === 'scenarios' && event.unitId === unitId) setVersion((n) => n + 1)
  }), [service, unitId])

  const scenarios = useMemo(() => service.scenarios(sheetId, unitId), [service, sheetId, unitId, version])
  const selected = scenarios.find((scenario) => scenario.id === selectedId) ?? scenarios[0] ?? null

  const close = () => {
    controller.close('scenario-manager')
    controller.focusGrid()
  }
  const back = () => {
    setError(null)
    setView({ kind: 'list' })
  }
  const attempt = (action: () => void) => {
    try {
      action()
      setError(null)
      return true
    } catch (problem) {
      setError(controller.describe(problem))
      return false
    }
  }

  if (view.kind === 'edit') {
    return (
      <ScenarioEditor
        controller={controller}
        context={context}
        scenario={view.scenario}
        onCancel={back}
        onSaved={(saved) => {
          setSelectedId(saved.id)
          back()
        }}
      />
    )
  }
  if (view.kind === 'merge') return <MergeForm controller={controller} context={context} onDone={back} />
  if (view.kind === 'summary' || view.kind === 'compare') {
    return <SummaryForm controller={controller} context={context} scenarios={scenarios} compare={view.kind === 'compare'} onCancel={back} onDone={close} />
  }

  return (
    <DialogForm label="Scenario Manager" onSubmit={() => selected && attempt(() => service.showScenario(sheetId, selected.id, unitId))} onCancel={close}>
      <div className="wi-scenarios">
        <div>
          <label className="wi-label" htmlFor="wi-scenario-list">Scenarios:</label>
          <select
            id="wi-scenario-list"
            className="wi-list"
            size={7}
            value={selected?.id ?? ''}
            autoFocus
            onChange={(event) => setSelectedId(event.target.value)}
            onDoubleClick={() => selected && attempt(() => service.showScenario(sheetId, selected.id, unitId))}
          >
            {scenarios.map((scenario) => <option key={scenario.id} value={scenario.id}>{scenario.name}</option>)}
          </select>
        </div>
        <div className="wi-side">
          <Button onClick={() => setView({ kind: 'edit', scenario: null })}>Add…</Button>
          <Button disabled={!selected} onClick={() => selected && attempt(() => service.deleteScenario(sheetId, selected.id, unitId))}>Delete</Button>
          <Button disabled={!selected} onClick={() => selected && setView({ kind: 'edit', scenario: selected })}>Edit…</Button>
          <Button disabled={context.sheets.length < 2} onClick={() => setView({ kind: 'merge' })}>Merge…</Button>
          <Button disabled={!scenarios.length} onClick={() => setView({ kind: 'summary' })}>Summary…</Button>
          <Button disabled={!scenarios.length} onClick={() => setView({ kind: 'compare' })} title="Pick scenarios and result cells; adds a chart">Compare…</Button>
        </div>
      </div>
      {selected ? (
        <dl className="wi-details">
          <dt>Changing cells:</dt>
          <dd>{cellsText(selected.cells) || '(none left)'}</dd>
          <dt>Comment:</dt>
          <dd>{selected.comment || '—'}</dd>
          <dt>Modified:</dt>
          <dd>{stamp(selected.modifiedAt)}</dd>
        </dl>
      ) : (
        <div className="wi-note">No scenarios defined. Choose Add to add scenarios.</div>
      )}
      <ErrorText>{error}</ErrorText>
      <Buttons>
        <Button primary submit disabled={!selected}>Show</Button>
        <Button onClick={close}>Close</Button>
      </Buttons>
    </DialogForm>
  )
}

function ScenarioEditor(props: { controller: WhatIfController; context: DialogContext; scenario: Scenario | null; onCancel: () => void; onSaved: (scenario: Scenario) => void }) {
  const { controller, context, scenario } = props
  const { service } = controller
  const { unitId, sheetId, selection } = context
  const [name, setName] = useState(scenario?.name ?? '')
  const [comment, setComment] = useState(scenario?.comment ?? '')
  // A new scenario starts from the selected cells, as in Excel.
  const [refs, setRefs] = useState(() => {
    if (scenario) return cellsText(scenario.cells)
    return selection ? controller.refText(selection, context) : ''
  })
  const [values, setValues] = useState<Record<string, string>>(() => Object.fromEntries((scenario?.cells ?? []).map((cell) => [cellName(cell), valueText(cell.value)])))
  const [error, setError] = useState<string | null>(null)

  const cells: CellRef[] | null = useMemo(() => {
    const parsed = parseCellList(refs, context.sheets, sheetId, MAX_CHANGING_CELLS)
    return parsed && parsed.every((cell) => cell.sheetId === sheetId) ? parsed : null
  }, [refs, context.sheets, sheetId])
  const shown = (cells ?? []).slice(0, MAX_CHANGING_CELLS)
  // A cell without a typed value starts from what the sheet holds now.
  const textOf = (cell: CellRef) => values[cellName(cell)] ?? valueText(service.valueOf(unitId, cell))

  const save = () => {
    if (!cells) return setError('Changing cells: enter cells of this sheet, such as B1:B3 or B1,D4.')
    const typed = shown.map((cell) => ({ cell, text: textOf(cell) }))
    const formula = typed.find(({ text }) => text.trim().startsWith('='))
    if (formula) return setError(`${cellName(formula.cell)}: a scenario stores values, not formulas. Enter the value itself.`)
    try {
      const saved = service.saveScenario(sheetId, {
        name,
        comment,
        cells: (cells.length > MAX_CHANGING_CELLS ? cells : shown).map((cell) => ({ row: cell.row, column: cell.column, value: parseConstant(textOf(cell)) })),
      }, scenario?.id, unitId)
      props.onSaved(saved)
    } catch (problem) {
      setError(controller.describe(problem))
    }
  }

  return (
    <DialogForm label={scenario ? 'Edit Scenario' : 'Add Scenario'} onSubmit={save} onCancel={props.onCancel}>
      <Field label="Scenario name:">
        {(id) => <input id={id} className="wi-input" type="text" value={name} autoFocus autoComplete="off" onChange={(event) => setName(event.target.value)} />}
      </Field>
      <RefField label="Changing cells:" value={refs} onChange={setRefs} controller={controller} context={context} hint={`Up to ${MAX_CHANGING_CELLS} cells`} />
      <Field label="Comment:">
        {(id) => <textarea id={id} className="wi-textarea" value={comment} onChange={(event) => setComment(event.target.value)} />}
      </Field>
      {shown.length > 0 && (
        <fieldset className="wi-fieldset">
          <legend>Values for the changing cells:</legend>
          <div className="wi-values">
            {shown.map((cell) => (
              <Field key={cellName(cell)} label={`${service.labelOf(unitId, cell)}:`}>
                {(id) => (
                  <input
                    id={id}
                    className="wi-input"
                    type="text"
                    autoComplete="off"
                    value={textOf(cell)}
                    onChange={(event) => setValues((previous) => ({ ...previous, [cellName(cell)]: event.target.value }))}
                  />
                )}
              </Field>
            ))}
          </div>
        </fieldset>
      )}
      <ErrorText>{error}</ErrorText>
      <Buttons>
        <Button primary submit>OK</Button>
        <Button onClick={props.onCancel}>Cancel</Button>
      </Buttons>
    </DialogForm>
  )
}

function MergeForm({ controller, context, onDone }: { controller: WhatIfController; context: DialogContext; onDone: () => void }) {
  const { service } = controller
  const others = context.sheets.filter((sheet) => sheet.id !== context.sheetId)
  const [from, setFrom] = useState(others[0]?.id ?? '')
  const [error, setError] = useState<string | null>(null)
  const count = service.scenarios(from, context.unitId).length
  const merge = () => {
    try {
      service.mergeScenarios(context.sheetId, from, context.unitId)
      onDone()
    } catch (problem) {
      setError(controller.describe(problem))
    }
  }
  return (
    <DialogForm label="Merge Scenarios" onSubmit={merge} onCancel={onDone}>
      <Field label="Merge from sheet:" hint={`There ${count === 1 ? 'is 1 scenario' : `are ${count} scenarios`} on that sheet.`}>
        {(id) => (
          <select id={id} className="wi-select" value={from} autoFocus onChange={(event) => setFrom(event.target.value)}>
            {others.map((sheet) => <option key={sheet.id} value={sheet.id}>{sheet.name}</option>)}
          </select>
        )}
      </Field>
      <ErrorText>{error}</ErrorText>
      <Buttons>
        <Button primary submit disabled={!count}>OK</Button>
        <Button onClick={onDone}>Cancel</Button>
      </Buttons>
    </DialogForm>
  )
}

function SummaryForm(props: { controller: WhatIfController; context: DialogContext; scenarios: Scenario[]; compare: boolean; onCancel: () => void; onDone: () => void }) {
  const { controller, context, scenarios } = props
  const [kind, setKind] = useState<'summary' | 'flat'>('summary')
  const [results, setResults] = useState('')
  const [picked, setPicked] = useState<Set<string>>(() => new Set(scenarios.map((scenario) => scenario.id)))
  const [chart, setChart] = useState(props.compare)
  const [error, setError] = useState<string | null>(null)
  const [busy, setBusy] = useState(false)
  const create = async () => {
    const cells = parseCellList(results, context.sheets, context.sheetId, 500)
    if (!cells) return setError('Result cells: enter cells such as B10 or B10:B12.')
    if ((kind === 'flat' || chart) && !cells.length) return setError(`Result cells: the ${chart ? 'chart' : 'PivotTable report'} needs at least one result cell.`)
    if (!picked.size) return setError('Pick at least one scenario.')
    setBusy(true)
    try {
      // Values come from the scratch evaluator: the sheet is never switched between scenarios.
      await controller.compareScenarios(context.sheetId, cells, { kind, chart, scenarioIds: scenarios.filter((s) => picked.has(s.id)).map((s) => s.id) }, context.unitId)
      props.onDone()
    } catch (problem) {
      setError(controller.describe(problem))
      setBusy(false)
    }
  }
  const toggle = (id: string, on: boolean) => setPicked((previous) => {
    const next = new Set(previous)
    if (on) next.add(id)
    else next.delete(id)
    return next
  })
  return (
    <DialogForm label={props.compare ? 'Compare Scenarios' : 'Scenario Summary'} onSubmit={() => void create()} onCancel={props.onCancel}>
      <fieldset className="wi-fieldset">
        <legend>Report type</legend>
        <label className="wi-check">
          <input type="radio" name="wi-report" checked={kind === 'summary'} onChange={() => setKind('summary')} />
          Scenario summary
        </label>
        <label className="wi-check">
          <input type="radio" name="wi-report" checked={kind === 'flat'} onChange={() => setKind('flat')} />
          Scenario PivotTable report (flat table)
        </label>
      </fieldset>
      {props.compare && (
        <fieldset className="wi-fieldset">
          <legend>Scenarios to compare</legend>
          <div className="wi-scenario-picks">
            {scenarios.map((scenario) => (
              <label key={scenario.id} className="wi-check">
                <input type="checkbox" checked={picked.has(scenario.id)} onChange={(event) => toggle(scenario.id, event.target.checked)} />
                {scenario.name}
              </label>
            ))}
          </div>
        </fieldset>
      )}
      <RefField label="Result cells:" value={results} onChange={setResults} controller={controller} context={context} autoFocus hint="Formulas to report under each scenario" />
      <label className="wi-check">
        <input type="checkbox" checked={chart} onChange={(event) => setChart(event.target.checked)} />
        Add a bar chart of the result cells by scenario
      </label>
      <ErrorText>{error}</ErrorText>
      <Buttons>
        <Button primary submit disabled={busy}>OK</Button>
        <Button onClick={props.onCancel}>Cancel</Button>
      </Buttons>
    </DialogForm>
  )
}
