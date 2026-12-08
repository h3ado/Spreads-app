/**
 * Evaluate Formula: the formula with the part evaluated next underlined, values
 * in italics, and a second box for each formula entered with Step In.
 * Modeless: the user can keep clicking cells while it is open.
 */
import { useEffect, useRef } from 'react'
import { getController } from '../current'
import { Button, Buttons, DialogForm, useUpdates } from './common'

export function EvaluateDialog() {
  const controller = getController()
  useUpdates(controller?.evaluate.changed.subscribe ?? (() => () => {}))
  const primary = useRef<HTMLDivElement>(null)
  const stack = controller?.evaluate.stack() ?? []
  const depth = stack.length
  useEffect(() => {
    // Keep the keyboard on Evaluate, so Enter steps through the formula.
    primary.current?.querySelector<HTMLButtonElement>('.au-button--primary')?.focus()
  }, [depth])
  if (!controller) return null
  const evaluate = controller.evaluate
  const close = () => evaluate.close()
  const finished = evaluate.finished()
  return (
    <DialogForm label="Evaluate Formula" onSubmit={() => void evaluate.evaluate()} onCancel={close} className="au-evaluate">
      <div className="au-evaluate__row">
        <div className="au-note">Reference:</div>
        <div className="au-note">Evaluation:</div>
      </div>
      {stack.map((frame, index) => (
        <div key={index} className={`au-evaluate__row${index > 0 ? ' au-evaluate__row--nested' : ''}`}>
          <div className="au-evaluate__ref" title={frame.label}>{frame.label}</div>
          <div className="au-evaluate__box" aria-live={index === stack.length - 1 ? 'polite' : undefined}>
            {frame.segments.map((segment, i) => {
              const text = segment.italic ? <i>{segment.text}</i> : segment.text
              return segment.underline ? <u key={i}>{text}</u> : <span key={i}>{text}</span>
            })}
          </div>
        </div>
      ))}
      <div className="au-note">
        {finished
          ? 'The result of the formula is shown. Choose Restart to see the steps again.'
          : 'To show the result of the underlined expression, choose Evaluate. The most recent result appears in italics.'}
      </div>
      <div ref={primary}>
        <Buttons>
          {/* Never disabled: a disabled button drops the keyboard focus, and Enter must keep stepping. A press during a step is ignored. */}
          <Button primary submit>{finished ? 'Restart' : 'Evaluate'}</Button>
          <Button onClick={() => void evaluate.stepIn()} disabled={!evaluate.canStepIn()} title="Open the formula of the underlined cell">Step In</Button>
          <Button onClick={() => void evaluate.stepOut()} disabled={!evaluate.canStepOut()} title="Return to the previous formula">Step Out</Button>
          <Button onClick={close}>Close</Button>
        </Buttons>
      </div>
    </DialogForm>
  )
}
