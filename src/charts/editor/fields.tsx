/**
 * Form controls for the chart editor. Every control has a visible label tied to
 * it, is reachable by keyboard and shows a focus ring. Text and number fields
 * keep a local draft and commit shortly after typing stops (and at once on
 * Enter or blur), so the chart updates live without one undo step per key.
 */
import { type ReactNode, useEffect, useId, useRef, useState } from 'react'

const COMMIT_DELAY = 350

export function Section({ title, children }: { title: string; children: ReactNode }) {
  return (
    <section className="sc-editor__section">
      <h3 className="sc-editor__heading">{title}</h3>
      {children}
    </section>
  )
}

interface TextFieldProps {
  label: string
  value: string
  placeholder?: string
  /** Shown under the field in red; the field is marked invalid. */
  error?: string | null
  hint?: string
  /** Suggestions offered by the browser as the user types. */
  options?: readonly string[]
  /** Return `false` to keep the draft and mark it invalid. */
  onCommit(value: string): boolean | void
  /** Commit only on Enter or blur (for values that are invalid while half typed). */
  lazy?: boolean
}

export function TextField({ label, value, placeholder, error, hint, options, onCommit, lazy }: TextFieldProps) {
  const id = useId()
  const [draft, setDraft] = useState(value)
  const [rejected, setRejected] = useState(false)
  const timer = useRef<ReturnType<typeof setTimeout> | undefined>(undefined)
  const committed = useRef(value)

  // Follow changes made elsewhere (undo, another control) unless the user is mid-edit.
  useEffect(() => {
    if (value !== committed.current) {
      committed.current = value
      setDraft(value)
      setRejected(false)
    }
  }, [value])
  useEffect(() => () => clearTimeout(timer.current), [])

  const commit = (text: string) => {
    clearTimeout(timer.current)
    if (text === committed.current) return
    const accepted = onCommit(text) !== false
    setRejected(!accepted)
    if (accepted) committed.current = text
  }

  return (
    <div className="sc-field">
      <label className="sc-field__label" htmlFor={id}>{label}</label>
      <input
        id={id}
        className="sc-input"
        type="text"
        value={draft}
        placeholder={placeholder}
        list={options ? `${id}-options` : undefined}
        aria-invalid={rejected || !!error || undefined}
        aria-describedby={error || hint ? `${id}-note` : undefined}
        spellCheck={false}
        autoComplete="off"
        onChange={(event) => {
          const text = event.target.value
          setDraft(text)
          clearTimeout(timer.current)
          if (!lazy) timer.current = setTimeout(() => commit(text), COMMIT_DELAY)
        }}
        onBlur={() => commit(draft)}
        onKeyDown={(event) => {
          if (event.key === 'Enter') commit(draft)
          // Typing in the panel must never reach the grid's shortcuts.
          event.stopPropagation()
        }}
      />
      {options && <datalist id={`${id}-options`}>{options.map((option) => <option key={option} value={option} />)}</datalist>}
      {(error || hint) && <div id={`${id}-note`} className={error ? 'sc-field__error' : 'sc-field__hint'}>{error || hint}</div>}
    </div>
  )
}

interface NumberFieldProps {
  label: string
  /** `null` is "automatic". */
  value: number | null
  placeholder?: string
  min?: number
  max?: number
  onCommit(value: number | null): void
}

export function NumberField({ label, value, placeholder = 'Auto', min, max, onCommit }: NumberFieldProps) {
  return (
    <TextField
      label={label}
      value={value === null ? '' : String(value)}
      placeholder={placeholder}
      onCommit={(text) => {
        const trimmed = text.trim()
        if (trimmed === '') {
          onCommit(null)
          return true
        }
        const parsed = Number(trimmed.replace(/,/g, ''))
        if (!Number.isFinite(parsed) || (min !== undefined && parsed < min) || (max !== undefined && parsed > max)) return false
        onCommit(parsed)
        return true
      }}
    />
  )
}

interface CheckboxProps {
  label: string
  checked: boolean
  disabled?: boolean
  onChange(checked: boolean): void
}

export function Checkbox({ label, checked, disabled, onChange }: CheckboxProps) {
  const id = useId()
  return (
    <div className="sc-check">
      <input id={id} type="checkbox" checked={checked} disabled={disabled} onChange={(event) => onChange(event.target.checked)} />
      <label htmlFor={id}>{label}</label>
    </div>
  )
}

interface SelectProps<T extends string> {
  label: string
  value: T
  options: ReadonlyArray<{ value: T; label: string }>
  onChange(value: T): void
  /** Hide the label visually (it stays available to assistive technology). */
  compact?: boolean
}

export function Select<T extends string>({ label, value, options, onChange, compact }: SelectProps<T>) {
  const id = useId()
  return (
    <div className={`sc-field${compact ? ' sc-field--compact' : ''}`}>
      <label className={compact ? 'sc-visually-hidden' : 'sc-field__label'} htmlFor={id}>{label}</label>
      <select id={id} className="sc-input" value={value} onChange={(event) => onChange(event.target.value as T)}>
        {options.map((option) => <option key={option.value} value={option.value}>{option.label}</option>)}
      </select>
    </div>
  )
}

interface SliderProps {
  label: string
  value: number
  min: number
  max: number
  step?: number
  suffix?: string
  onChange(value: number): void
}

export function Slider({ label, value, min, max, step = 1, suffix = '', onChange }: SliderProps) {
  const id = useId()
  const [draft, setDraft] = useState(value)
  useEffect(() => setDraft(value), [value])
  return (
    <div className="sc-field">
      <label className="sc-field__label" htmlFor={id}>{label}<span className="sc-field__value">{draft}{suffix}</span></label>
      <input
        id={id}
        type="range"
        min={min}
        max={max}
        step={step}
        value={draft}
        onChange={(event) => setDraft(Number(event.target.value))}
        // One undo step per drag, not one per pixel.
        onPointerUp={() => draft !== value && onChange(draft)}
        onKeyUp={() => draft !== value && onChange(draft)}
        onBlur={() => draft !== value && onChange(draft)}
      />
    </div>
  )
}

/** A colour swatch that opens the system colour picker. Dragging in the picker commits once, when it settles. */
export function ColorField({ label, value, onCommit }: { label: string; value: string; onCommit(color: string): void }) {
  const [draft, setDraft] = useState(value)
  const timer = useRef<ReturnType<typeof setTimeout> | undefined>(undefined)
  useEffect(() => setDraft(value), [value])
  useEffect(() => () => clearTimeout(timer.current), [])
  return (
    <input
      type="color"
      className="sc-swatch"
      aria-label={label}
      title={label}
      value={draft}
      onChange={(event) => {
        const color = event.target.value
        setDraft(color)
        clearTimeout(timer.current)
        timer.current = setTimeout(() => onCommit(color), COMMIT_DELAY)
      }}
    />
  )
}

/** Excel number formats people commonly put on a chart. */
export const NUMBER_FORMATS = ['General', '0', '0.00', '#,##0', '#,##0.00', '0%', '0.0%', '$#,##0', '$#,##0.00', '0.00E+00', 'yyyy-mm-dd', 'mmm yyyy', 'd mmm'] as const
