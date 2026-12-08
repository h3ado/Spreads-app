/**
 * Goal Seek: the input dialog, then Excel's status dialog in the same window.
 * The search runs on trial values in the formula worker, so the sheet shows
 * nothing until OK writes the answer; Cancel therefore has nothing to restore.
 */
import { useEffect, useMemo, useRef, useState } from 'react'
import type { DialogContext, WhatIfController } from '../controller'
import { getController } from '../current'
import { type GoalSeekResult, type GoalSeekStep, goalSeekStatus } from '../goalseek'
import { cellName, type CellRef, parseCellRef, parseConstant } from '../refs'
import { Button, Buttons, DialogForm, ErrorText, Field, formatNumber, RefField } from './common'

class Cancelled extends Error {}

interface Run {
  setCell: CellRef
  changingCell: CellRef
  target: number
}

export function GoalSeekDialog() {
  const controller = getController()
  const context = useMemo(() => controller?.context() ?? null, [controller])
  if (!controller || !context) return null
  return <GoalSeek controller={controller} context={context} />
}

function GoalSeek({ controller, context }: { controller: WhatIfController; context: DialogContext }) {
  const { service } = controller
  const active = context.selection && { sheetId: context.sheetId, row: context.selection.startRow, column: context.selection.startColumn }
  // Like Excel, the active cell is offered as the set cell (it is usually the formula the user is looking at).
  const [setCell, setSetCell] = useState(active ? cellName(active) : '')
  const [toValue, setToValue] = useState('')
  const [changing, setChanging] = useState('')
  const [error, setError] = useState<string | null>(null)
  const [run, setRun] = useState<Run | null>(null)
  const [step, setStep] = useState<GoalSeekStep | null>(null)
  const [result, setResult] = useState<GoalSeekResult | null>(null)
  const [paused, setPaused] = useState(false)
  // The solver waits on this between trials while paused; `once` lets a single trial through.
  const gate = useRef<{ paused: boolean; once: boolean; cancelled: boolean; release: (() => void) | null }>({ paused: false, once: false, cancelled: false, release: null })

  useEffect(() => {
    // Set on mount, not just initially: React's strict mode runs the cleanup once before the dialog is used.
    gate.current.cancelled = false
    return () => {
      // Closing the dialog by any route stops a search in flight.
      gate.current.cancelled = true
      gate.current.release?.()
    }
  }, [])

  // The status view replaces the fields that had focus. Keep the keyboard in the dialog: on Cancel
  // while searching, on OK once there is an answer, so Enter and Escape keep working.
  const started = run !== null
  const finished = result !== null
  useEffect(() => {
    if (!started) return
    const button = document.querySelector<HTMLElement>(finished ? '.wi-dialog .wi-button--primary' : '.wi-dialog .wi-buttons .wi-button:last-child')
    button?.focus()
  }, [started, finished])

  const close = () => {
    controller.close('goal-seek')
    controller.focusGrid()
  }

  const start = async () => {
    const set = parseCellRef(setCell, context.sheets, context.sheetId)
    const change = parseCellRef(changing, context.sheets, context.sheetId)
    const target = parseConstant(toValue)
    if (!set) return setError('Set cell: enter a single cell, such as B5.')
    if (typeof target !== 'number') return setError('To value: enter a number.')
    if (!change) return setError('By changing cell: enter a single cell, such as B3.')
    setError(null)
    const setup = { setCell: set, toValue: target, changingCell: change }
    try {
      await service.checkGoalSeek(setup, context.unitId)
    } catch (problem) {
      return setError(controller.describe(problem))
    }
    setRun({ setCell: set, changingCell: change, target })
    let shown = 0
    try {
      const found = await service.goalSeek(setup, {
        onStep: async (trial) => {
          const state = gate.current
          if (state.cancelled) throw new Cancelled()
          // Repainting for every trial would only slow a search that takes milliseconds.
          if (state.paused || performance.now() - shown > 80) {
            shown = performance.now()
            setStep(trial)
          }
          if (state.paused && !state.once) await new Promise<void>((resolve) => { state.release = resolve })
          state.once = false
          state.release = null
          if (state.cancelled) throw new Cancelled()
        },
      }, context.unitId)
      setResult(found)
    } catch (problem) {
      if (problem instanceof Cancelled) return
      setRun(null)
      setError(controller.describe(problem))
    }
  }

  if (!run) {
    return (
      <DialogForm label="Goal Seek" onSubmit={() => void start()} onCancel={close}>
        <RefField label="Set cell:" value={setCell} onChange={setSetCell} controller={controller} context={context} />
        <Field label="To value:">
          {(id) => <input id={id} className="wi-input" type="text" inputMode="decimal" autoComplete="off" value={toValue} autoFocus onChange={(event) => setToValue(event.target.value)} />}
        </Field>
        <RefField label="By changing cell:" value={changing} onChange={setChanging} controller={controller} context={context} />
        <ErrorText>{error}</ErrorText>
        <Buttons>
          <Button primary submit>OK</Button>
          <Button onClick={close}>Cancel</Button>
        </Buttons>
      </DialogForm>
    )
  }

  const name = cellName(run.setCell)
  const keep = () => {
    if (result) service.applyGoalSeek(run.changingCell, result.value, context.unitId)
    close()
  }
  const cancel = () => {
    gate.current.cancelled = true
    gate.current.release?.()
    close()
  }
  const togglePause = () => {
    const next = !paused
    gate.current.paused = next
    if (!next) gate.current.release?.()
    setPaused(next)
  }
  const single = () => {
    gate.current.once = true
    gate.current.release?.()
  }
  const current = result ? result.result : step?.bestResult ?? step?.result ?? null
  const value = result ? result.value : step?.bestValue ?? null

  return (
    <DialogForm label="Goal Seek Status" onSubmit={keep} onCancel={cancel}>
      <div aria-live="polite">
        {result ? goalSeekStatus(name, result) : `Goal Seeking with Cell ${name}${step ? ` on iteration ${step.iteration}.` : '…'}`}
      </div>
      <dl className="wi-status">
        <dt>Target value:</dt>
        <dd>{formatNumber(run.target)}</dd>
        <dt>Current value:</dt>
        <dd>{formatNumber(current)}</dd>
        <dt>{`${cellName(run.changingCell)}:`}</dt>
        <dd>{formatNumber(value)}</dd>
      </dl>
      {result && !result.found && <div className="wi-note">OK keeps the closest value found; Cancel leaves the sheet as it is.</div>}
      <Buttons>
        <Button onClick={single} disabled={!!result || !paused}>Step</Button>
        <Button onClick={togglePause} disabled={!!result}>{paused ? 'Continue' : 'Pause'}</Button>
        <Button primary submit disabled={!result}>OK</Button>
        <Button onClick={cancel}>Cancel</Button>
      </Buttons>
    </DialogForm>
  )
}
