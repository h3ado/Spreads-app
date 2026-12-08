/**
 * Building blocks shared by the audit dialogs: the form shell (Enter confirms,
 * Escape closes, keys never reach the grid), labelled fields and buttons, and
 * the hook that re-renders a dialog when the controller's state changes.
 */
import { type FormEvent, type KeyboardEvent, type ReactNode, useEffect, useId, useReducer } from 'react'
import './audit.css'

export function DialogForm(props: { onSubmit?: () => void; onCancel: () => void; children: ReactNode; label: string; className?: string }) {
  const submit = (event: FormEvent) => {
    event.preventDefault()
    props.onSubmit?.()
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
    <form className={`au-dialog${props.className ? ` ${props.className}` : ''}`} aria-label={props.label} onSubmit={submit} onKeyDown={keyDown} noValidate>
      {props.children}
    </form>
  )
}

export function Field(props: { label: string; hint?: string; children: (id: string) => ReactNode }) {
  const id = useId()
  return (
    <div className="au-field">
      <label className="au-label" htmlFor={id}>{props.label}</label>
      <div className="au-control">
        {props.children(id)}
        {props.hint && <div className="au-hint">{props.hint}</div>}
      </div>
    </div>
  )
}

export function Check(props: { label: string; checked: boolean; onChange: (checked: boolean) => void; disabled?: boolean; hint?: string }) {
  const id = useId()
  return (
    <div className="au-check">
      <input id={id} type="checkbox" checked={props.checked} disabled={props.disabled} onChange={(event) => props.onChange(event.target.checked)} />
      <label htmlFor={id}>{props.label}{props.hint && <span className="au-hint"> {props.hint}</span>}</label>
    </div>
  )
}

export function Radio(props: { name: string; label: string; checked: boolean; onChange: () => void; disabled?: boolean }) {
  const id = useId()
  return (
    <div className="au-check">
      <input id={id} type="radio" name={props.name} checked={props.checked} disabled={props.disabled} onChange={props.onChange} />
      <label htmlFor={id}>{props.label}</label>
    </div>
  )
}

export function ErrorText({ children }: { children: string | null }) {
  // Always present so screen readers announce a message when it appears.
  return <div className="au-error" role="alert">{children}</div>
}

export function Buttons(props: { children: ReactNode; start?: ReactNode }) {
  return (
    <div className="au-buttons">
      {props.start && <div className="au-buttons__start">{props.start}</div>}
      {props.children}
    </div>
  )
}

export function Button(props: { children: ReactNode; onClick?: () => void; primary?: boolean; submit?: boolean; disabled?: boolean; title?: string; autoFocus?: boolean }) {
  return (
    <button
      type={props.submit ? 'submit' : 'button'}
      className={`au-button${props.primary ? ' au-button--primary' : ''}`}
      onClick={props.onClick}
      disabled={props.disabled}
      title={props.title}
      autoFocus={props.autoFocus}
    >
      {props.children}
    </button>
  )
}

/** Re-renders the component whenever `subscribe`'s listener is called. */
export function useUpdates(subscribe: (listener: () => void) => () => void): void {
  const [, bump] = useReducer((count: number) => count + 1, 0)
  useEffect(() => subscribe(bump), [subscribe])
}

/** A tiny publisher for controllers whose dialogs need to follow them. */
export class Signal {
  private readonly listeners = new Set<() => void>()

  readonly subscribe = (listener: () => void): (() => void) => {
    this.listeners.add(listener)
    return () => this.listeners.delete(listener)
  }

  emit(): void {
    for (const listener of [...this.listeners]) listener()
  }
}
