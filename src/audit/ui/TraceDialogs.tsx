/**
 * Small dialogs around tracing and calculation: the Go To list behind an
 * off-sheet arrow, the list of circular references, and the calculation options.
 */
import { useState } from 'react'
import { getController } from '../current'
import { Button, Buttons, Check, DialogForm, ErrorText, Field, Radio, useUpdates } from './common'

/** References on other sheets that an arrow stands for; choosing one jumps there. */
export function GoToDialog() {
  const controller = getController()
  const items = controller?.goToItems() ?? []
  const [selected, setSelected] = useState(0)
  if (!controller) return null
  const close = () => controller.dialogs.close('go-to')
  const go = () => {
    const item = items[selected]
    if (item) controller.jump(item.range)
    close()
  }
  return (
    <DialogForm label="Go To" onSubmit={go} onCancel={close}>
      <label className="au-note" htmlFor="au-go-to-list">Go to:</label>
      <select id="au-go-to-list" className="au-list" size={8} value={selected} autoFocus onChange={(event) => setSelected(Number(event.target.value))} onDoubleClick={go}>
        {items.map((item, index) => <option key={item.label} value={index}>{item.label}</option>)}
      </select>
      <Buttons>
        <Button primary submit disabled={!items.length}>OK</Button>
        <Button onClick={close}>Cancel</Button>
      </Buttons>
    </DialogForm>
  )
}

/** Excel's Formulas > Error Checking > Circular References: the cells in each loop, jump on selection. */
export function CircularDialog() {
  const controller = getController()
  useUpdates(controller?.calc.subscribe ?? noSubscription)
  const [selected, setSelected] = useState(0)
  if (!controller) return null
  const { calc } = controller
  const cells = calc.circular()
  const close = () => controller.dialogs.close('circular')
  const go = (index: number) => {
    setSelected(index)
    const cell = cells[index]
    if (cell) calc.goTo(cell)
  }
  const groups = [...new Set(cells.map((cell) => cell.groupId))]
  return (
    <DialogForm label="Circular References" onSubmit={close} onCancel={close}>
      {cells.length ? (
        <>
          <div className="au-note">
            {groups.length === 1 ? 'These cells refer to each other in a loop.' : `${groups.length} loops were found.`} Select a cell to go to it.
            {calc.iteration().iterativeCalculation ? ' Iterative calculation is on, so they are calculated by repetition.' : ''}
          </div>
          <select className="au-list" size={8} value={selected} autoFocus aria-label="Cells in circular references" onChange={(event) => go(Number(event.target.value))}>
            {cells.map((cell, index) => (
              <option key={`${cell.sheetId}!${cell.row},${cell.column}`} value={index}>
                {calc.label(cell)}{groups.length > 1 ? `  (loop ${groups.indexOf(cell.groupId) + 1})` : ''}
              </option>
            ))}
          </select>
        </>
      ) : <div className="au-note">There are no circular references any more.</div>}
      <Buttons start={<Button onClick={() => controller.calc.openOptions()}>Calculation Options…</Button>}>
        <Button primary submit>Close</Button>
      </Buttons>
    </DialogForm>
  )
}

const noSubscription = () => () => {}

/** Automatic or manual calculation, and iteration for circular references. */
export function CalcOptionsDialog() {
  const controller = getController()
  const initial = controller?.calc.iteration()
  const [mode, setMode] = useState(controller?.calc.mode() ?? 'auto')
  const [iterate, setIterate] = useState(initial?.iterativeCalculation ?? false)
  const [iterations, setIterations] = useState(String(initial?.maxIterations ?? 100))
  const [change, setChange] = useState(String(initial?.maxChange ?? 0.001))
  const [error, setError] = useState<string | null>(null)
  if (!controller) return null
  const close = () => controller.dialogs.close('calc-options')
  const apply = () => {
    const maxIterations = Number(iterations)
    const maxChange = Number(change)
    if (!Number.isInteger(maxIterations) || maxIterations < 1 || maxIterations > 32767) return setError('Maximum iterations must be a whole number from 1 to 32767.')
    if (!Number.isFinite(maxChange) || maxChange <= 0) return setError('Maximum change must be a number greater than zero.')
    const before = controller.calc.iteration()
    if (before.iterativeCalculation !== iterate || before.maxIterations !== maxIterations || before.maxChange !== maxChange) {
      controller.calc.setIteration({ iterativeCalculation: iterate, maxIterations, maxChange })
    }
    controller.calc.setMode(mode)
    close()
  }
  return (
    <DialogForm label="Calculation Options" onSubmit={apply} onCancel={close}>
      <fieldset className="au-group">
        <legend>Workbook calculation</legend>
        <Radio name="au-calc-mode" label="Automatic" checked={mode === 'auto'} onChange={() => setMode('auto')} />
        <Radio name="au-calc-mode" label="Manual (press F9 to calculate)" checked={mode === 'manual'} onChange={() => setMode('manual')} />
      </fieldset>
      <fieldset className="au-group">
        <legend>Circular references</legend>
        <Check label="Enable iterative calculation" checked={iterate} onChange={setIterate} />
        <Field label="Maximum iterations">
          {(id) => <input id={id} className="au-input" type="number" min={1} max={32767} step={1} value={iterations} disabled={!iterate} onChange={(event) => setIterations(event.target.value)} />}
        </Field>
        <Field label="Maximum change">
          {(id) => <input id={id} className="au-input" type="number" min={0} step="any" value={change} disabled={!iterate} onChange={(event) => setChange(event.target.value)} />}
        </Field>
      </fieldset>
      <ErrorText>{error}</ErrorText>
      <Buttons>
        <Button primary submit>OK</Button>
        <Button onClick={close}>Cancel</Button>
      </Buttons>
    </DialogForm>
  )
}
