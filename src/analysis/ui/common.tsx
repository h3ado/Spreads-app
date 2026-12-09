/**
 * Building blocks of the Solver and Data Analysis dialogs, in the same look as
 * the what-if dialogs (their stylesheet is reused): the form shell, labelled
 * fields, and the reference field that takes grid clicks.
 */
import { type FormEvent, type KeyboardEvent, type ReactNode, useEffect, useId, useRef } from 'react'
import type { AnalysisController, DialogContext } from '../controller'
import '../../whatif/ui/whatif.css'
import './analysis.css'

export function DialogForm(props: { onSubmit: () => void; onCancel: () => void; children: ReactNode; label: string; className?: string }) {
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
    <form className={`wi-dialog an-dialog ${props.className ?? ''}`} aria-label={props.label} onSubmit={submit} onKeyDown={keyDown} noValidate>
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

export function Check(props: { label: string; checked: boolean; onChange: (checked: boolean) => void; disabled?: boolean }) {
  return (
    <label className="wi-check">
      <input type="checkbox" checked={props.checked} disabled={props.disabled} onChange={(event) => props.onChange(event.target.checked)} />
      {props.label}
    </label>
  )
}

export function Radio(props: { name: string; label: string; checked: boolean; onChange: () => void; disabled?: boolean; title?: string }) {
  return (
    <label className="wi-check" title={props.title}>
      <input type="radio" name={props.name} checked={props.checked} disabled={props.disabled} onChange={props.onChange} />
      {props.label}
    </label>
  )
}

/** A text input for numbers (typed as text so "1E-6" and partial entries are kept as typed). */
export function NumberInput(props: { value: string; onChange: (value: string) => void; id?: string; disabled?: boolean; width?: number; label?: string }) {
  return (
    <input
      id={props.id}
      className="wi-input"
      type="text"
      inputMode="decimal"
      autoComplete="off"
      aria-label={props.label}
      style={props.width ? { width: props.width } : undefined}
      value={props.value}
      disabled={props.disabled}
      onChange={(event) => props.onChange(event.target.value)}
    />
  )
}

/** A reference input: typed, or filled by selecting cells while it has (or last had) focus. */
export function RefInput(props: {
  value: string
  onChange: (value: string) => void
  controller: AnalysisController
  context: DialogContext
  id?: string
  autoFocus?: boolean
  disabled?: boolean
  label?: string
  placeholder?: string
}) {
  const { controller, context, onChange } = props
  const input = useRef<HTMLInputElement>(null)
  const change = useRef(onChange)
  change.current = onChange

  useEffect(() => {
    let picking = false
    const element = input.current
    if (!element) return
    const claim = () => {
      for (const other of document.querySelectorAll('.wi-ref[data-picking]')) other.removeAttribute('data-picking')
      element.setAttribute('data-picking', '')
      picking = true
    }
    element.addEventListener('focus', claim)
    const stop = controller.onSelection((ranges) => {
      if (!picking || !element.hasAttribute('data-picking') || element.disabled) return
      change.current(ranges.map((range) => controller.refText(range, context)).join(','))
      setTimeout(() => {
        if (element.isConnected) element.focus()
      }, 0)
    })
    if (props.autoFocus) element.focus()
    return () => {
      element.removeEventListener('focus', claim)
      stop()
    }
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [controller, context])

  return (
    <input
      id={props.id}
      ref={input}
      className="wi-input wi-ref"
      type="text"
      value={props.value}
      disabled={props.disabled}
      aria-label={props.label}
      placeholder={props.placeholder ?? 'Type a reference or click cells'}
      spellCheck={false}
      autoComplete="off"
      onChange={(event) => onChange(event.target.value)}
    />
  )
}

export function RefField(props: Omit<Parameters<typeof RefInput>[0], 'id'> & { label: string; hint?: string }) {
  return <Field label={props.label} hint={props.hint}>{(id) => <RefInput {...props} id={id} />}</Field>
}

/** Parses a typed number; null when it is not one. */
export function parseNumber(text: string): number | null {
  const trimmed = text.trim().replace(/%$/, '')
  if (!/^[-+]?(\d+\.?\d*|\.\d+)([eE][-+]?\d+)?$/.test(trimmed)) return null
  return Number(trimmed)
}

/** Up to 12 significant digits. */
export function formatNumber(value: number | null | undefined): string {
  if (value === null || value === undefined) return ''
  if (!Number.isFinite(value)) return String(value)
  const text = Number(value.toPrecision(12))
  return Math.abs(text) >= 1e15 || (Math.abs(text) < 1e-7 && text !== 0) ? text.toExponential(6) : String(text)
}
