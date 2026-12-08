/**
 * Building blocks shared by the what-if dialogs: the form shell (Enter
 * confirms, Escape cancels), labelled fields, and the reference field that
 * can be typed into or filled by clicking cells while the dialog is open.
 */
import { type FormEvent, type KeyboardEvent, type ReactNode, useEffect, useId, useRef } from 'react'
import type { DialogContext, WhatIfController } from '../controller'
import './whatif.css'

export function DialogForm(props: { onSubmit: () => void; onCancel: () => void; children: ReactNode; label: string }) {
  const submit = (event: FormEvent) => {
    event.preventDefault()
    props.onSubmit()
  }
  const keyDown = (event: KeyboardEvent) => {
    if (event.key === 'Escape') {
      event.preventDefault()
      event.stopPropagation()
      props.onCancel()
    }
    // Keys typed in a dialog are never meant for the grid behind it.
    if (event.key !== 'Tab') event.stopPropagation()
  }
  return (
    <form className="wi-dialog" aria-label={props.label} onSubmit={submit} onKeyDown={keyDown} noValidate>
      {props.children}
    </form>
  )
}

export function Field(props: { label: string; hint?: string; children: (id: string) => ReactNode }) {
  const id = useId()
  return (
    <div className="wi-field">
      <label className="wi-label" htmlFor={id}>{props.label}</label>
      <div className="wi-control">
        {props.children(id)}
        {props.hint && <div className="wi-hint">{props.hint}</div>}
      </div>
    </div>
  )
}

export function ErrorText({ children }: { children: string | null }) {
  // Always present so screen readers announce a message when it appears.
  return <div className="wi-error" role="alert">{children}</div>
}

export function Buttons(props: { children: ReactNode }) {
  return <div className="wi-buttons">{props.children}</div>
}

export function Button(props: { children: ReactNode; onClick?: () => void; primary?: boolean; submit?: boolean; disabled?: boolean; title?: string }) {
  return (
    <button
      type={props.submit ? 'submit' : 'button'}
      className={`wi-button${props.primary ? ' wi-button--primary' : ''}`}
      onClick={props.onClick}
      disabled={props.disabled}
      title={props.title}
    >
      {props.children}
    </button>
  )
}

/**
 * A cell or range reference. While the field has (or last had) focus, selecting cells on the
 * grid writes their reference into it; focus then returns to the field so typing continues here.
 */
export function RefField(props: {
  label: string
  value: string
  onChange: (value: string) => void
  controller: WhatIfController
  context: DialogContext
  autoFocus?: boolean
  placeholder?: string
  hint?: string
}) {
  const { controller, context, onChange } = props
  const input = useRef<HTMLInputElement>(null)
  const change = useRef(onChange)
  change.current = onChange

  useEffect(() => {
    let picking = false
    const element = input.current
    if (!element) return
    // Fields of one dialog share the grid: the one focused last is the one that receives clicks.
    const claim = () => {
      for (const other of document.querySelectorAll('.wi-ref[data-picking]')) other.removeAttribute('data-picking')
      element.setAttribute('data-picking', '')
      picking = true
    }
    element.addEventListener('focus', claim)
    const stop = controller.onSelection((ranges) => {
      if (!picking || !element.hasAttribute('data-picking')) return
      change.current(ranges.map((range) => controller.refText(range, context)).join(','))
      // Selecting cells moves keyboard focus to the grid; bring it back once the click is over.
      setTimeout(() => {
        if (element.isConnected) element.focus()
      }, 0)
    })
    if (props.autoFocus) element.focus()
    return () => {
      element.removeEventListener('focus', claim)
      stop()
    }
    // The listener reads the latest props through refs; it is set up once per dialog.
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [controller, context])

  return (
    <Field label={props.label} hint={props.hint}>
      {(id) => (
        <input
          id={id}
          ref={input}
          className="wi-input wi-ref"
          type="text"
          value={props.value}
          placeholder={props.placeholder ?? 'Type a reference or click a cell'}
          spellCheck={false}
          autoComplete="off"
          onChange={(event) => onChange(event.target.value)}
        />
      )}
    </Field>
  )
}

/** Up to 15 significant digits, without the noise of binary fractions. */
export function formatNumber(value: number | null | undefined): string {
  if (value === null || value === undefined) return '(no value)'
  if (!Number.isFinite(value)) return String(value)
  const text = Number(value.toPrecision(12))
  return Math.abs(text) >= 1e15 || (Math.abs(text) < 1e-7 && text !== 0) ? text.toExponential(6) : String(text)
}
