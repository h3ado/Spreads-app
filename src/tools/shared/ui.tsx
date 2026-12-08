/** Building blocks shared by the tool dialogs: the form shell, labelled fields and the range input. */
import { type FormEvent, type KeyboardEvent, type ReactNode, useEffect, useId, useRef, useState } from 'react'
import { columnName, parseRect, type Raw, type Rect, rectName, textOf } from './cells'
import type { ToolContext } from './context'
import { activeTarget, selectionOf, ToolError } from './sheet'
import './tools.css'

export interface DialogProps {
  context: ToolContext
  close: () => void
}

interface FormProps {
  children: ReactNode
  submitLabel: string
  /** Runs the tool. Throwing a `ToolError` shows its message in the dialog; returning `false` keeps the dialog open. */
  onSubmit: () => Promise<boolean | void> | boolean | void
  onCancel: () => void
  /** A validation message that blocks submitting. */
  problem?: string | null
  /** Extra buttons on the left of the footer. */
  extra?: ReactNode
}

/**
 * The frame of every dialog: Enter confirms, Escape cancels, the first field is
 * focused on open, and problems are announced in a live region under the fields.
 */
export function DialogForm({ children, submitLabel, onSubmit, onCancel, problem, extra }: FormProps) {
  const [error, setError] = useState<string | null>(null)
  const [busy, setBusy] = useState(false)
  const formRef = useRef<HTMLFormElement>(null)

  useEffect(() => {
    const first = formRef.current?.querySelector<HTMLElement>('input:not([type=hidden]), select, textarea, button')
    first?.focus()
    if (first instanceof HTMLInputElement && first.type === 'text') first.select()
  }, [])

  const submit = async (event: FormEvent) => {
    event.preventDefault()
    if (busy || problem) return
    setBusy(true)
    setError(null)
    try {
      if ((await onSubmit()) !== false) onCancel()
    } catch (caught) {
      // Only messages written for the user are shown as they are.
      setError(caught instanceof ToolError ? caught.message : `Something went wrong: ${caught instanceof Error ? caught.message : String(caught)}`)
    } finally {
      setBusy(false)
    }
  }

  const onKeyDown = (event: KeyboardEvent) => {
    // Keys typed in the dialog must not reach the grid's own shortcuts.
    event.stopPropagation()
    if (event.key === 'Escape') {
      event.preventDefault()
      onCancel()
    }
  }

  const message = error ?? problem ?? null
  return (
    <form ref={formRef} className="st-dialog" onSubmit={(event) => void submit(event)} onKeyDown={onKeyDown} noValidate>
      <div className="st-dialog__body">{children}</div>
      <div className="st-dialog__message" role="alert" aria-live="assertive">{message}</div>
      <div className="st-dialog__footer">
        <div className="st-dialog__extra">{extra}</div>
        <button type="button" className="st-button" onClick={onCancel}>Cancel</button>
        <button type="submit" className="st-button st-button--primary" disabled={busy || !!problem}>{submitLabel}</button>
      </div>
    </form>
  )
}

export function Field({ label, children, hint }: { label: string; children: (id: string) => ReactNode; hint?: string }) {
  const id = useId()
  return (
    <div className="st-field">
      <label className="st-field__label" htmlFor={id}>{label}</label>
      {children(id)}
      {hint && <div className="st-field__hint">{hint}</div>}
    </div>
  )
}

export function Check({ label, checked, onChange, disabled }: { label: string; checked: boolean; onChange: (checked: boolean) => void; disabled?: boolean }) {
  return (
    <label className="st-check">
      <input type="checkbox" checked={checked} disabled={disabled} onChange={(event) => onChange(event.target.checked)} />
      <span>{label}</span>
    </label>
  )
}

export function Select<T extends string | number>({ id, value, options, onChange }: {
  id?: string
  value: T
  options: Array<{ value: T; label: string }>
  onChange: (value: T) => void
}) {
  return (
    <select
      id={id}
      className="st-input"
      value={String(value)}
      onChange={(event) => onChange(options.find((option) => String(option.value) === event.target.value)!.value)}
    >
      {options.map((option) => <option key={String(option.value)} value={String(option.value)}>{option.label}</option>)}
    </select>
  )
}

/**
 * A range typed in A1 notation. The dialogs do not block the grid, so the
 * button beside the box takes whatever is selected there now.
 */
export function RangeField({ label, value, onChange, context, sheetPrefix, hint }: {
  label: string
  value: string
  onChange: (value: string) => void
  context: ToolContext
  /** Write the sheet name in front (for tools that read ranges from several sheets). */
  sheetPrefix?: boolean
  hint?: string
}) {
  const takeSelection = () => {
    const selection = selectionOf(context.engine)
    const target = activeTarget(context.engine)
    if (!selection || !target) return
    const name = target.sheet.getName()
    const quoted = /^[A-Za-z_][A-Za-z0-9_.]*$/.test(name) ? name : `'${name.replace(/'/g, "''")}'`
    onChange(sheetPrefix ? `${quoted}!${rectName(selection)}` : rectName(selection))
  }
  return (
    <Field label={label} hint={hint}>
      {(id) => (
        <div className="st-range">
          <input id={id} className="st-input" type="text" spellCheck={false} autoComplete="off" value={value} onChange={(event) => onChange(event.target.value)} />
          <button type="button" className="st-button st-button--small" onClick={takeSelection} title="Use the cells selected on the sheet">Use selection</button>
        </div>
      )}
    </Field>
  )
}

/** A message for a range box, or `null` when the text is a usable range. */
export function rangeProblem(text: string, what: string, options: { optional?: boolean; allowSheet?: boolean } = {}): string | null {
  if (!text.trim()) return options.optional ? null : `Enter ${what}.`
  const parsed = parseRect(text)
  if (!parsed) return `"${text}" is not a valid range for ${what}. Use a reference such as A1:D20.`
  if (parsed.sheet !== undefined && options.allowSheet === false) return `${what[0].toUpperCase()}${what.slice(1)} must be on the sheet in view.`
  return null
}

export function parsedRect(text: string): Rect | null {
  const parsed = parseRect(text)
  return parsed && parsed.sheet === undefined ? parsed : null
}

/** Names for the columns of a block: its headings when it has them, otherwise "Column B". */
export function columnLabels(headers: Raw[] | undefined, rect: Rect, hasHeaders: boolean): string[] {
  const labels: string[] = []
  for (let c = rect.startColumn; c <= rect.endColumn; c++) {
    const heading = hasHeaders ? textOf(headers?.[c - rect.startColumn]).trim() : ''
    labels.push(heading || `Column ${columnName(c)}`)
  }
  return labels
}

/** A scrolling list of checkboxes with "select all / none". */
export function CheckList({ legend, labels, selected, onChange }: { legend: string; labels: string[]; selected: number[]; onChange: (selected: number[]) => void }) {
  const toggle = (index: number, on: boolean) => onChange(on ? [...selected, index].sort((a, b) => a - b) : selected.filter((i) => i !== index))
  return (
    <fieldset className="st-fieldset">
      <legend>{legend}</legend>
      <div className="st-checklist__actions">
        <button type="button" className="st-link" onClick={() => onChange(labels.map((_, i) => i))}>Select all</button>
        <button type="button" className="st-link" onClick={() => onChange([])}>Unselect all</button>
      </div>
      <div className="st-checklist">
        {labels.map((label, i) => <Check key={i} label={label} checked={selected.includes(i)} onChange={(on) => toggle(i, on)} />)}
      </div>
    </fieldset>
  )
}
