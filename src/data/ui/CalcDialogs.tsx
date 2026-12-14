/**
 * Excel's "Insert Calculated Field" and "Insert Calculated Item" dialogs (PivotTable
 * Analyze › Fields, Items & Sets). Modal, keyboard-only friendly: focus starts in the
 * name box, Tab stays inside, Enter in a text box saves, Esc closes, focus returns to
 * where it was. Nothing typed here becomes HTML or SQL text (see pivot/calc.ts).
 */
import { type KeyboardEvent, type ReactNode, useEffect, useId, useMemo, useRef, useState } from 'react'
import { createPortal } from 'react-dom'
import { useEscapeToClose } from '../../app/use-escape'
import type { DataController } from '../controller'
import { calculatedFieldProblem, calculatedItemProblem, formulaName } from '../pivot/calc'
import {
  CALCULATED_ITEM_AGGREGATE_MESSAGE, CALCULATED_ITEM_AGGREGATES, CALCULATED_ITEM_TOTALS_WARNING, type CalculatedItem, type PivotDef,
} from '../pivot/model'
import type { PivotDialog } from '../pivots'
import './calc.css'

const FOCUSABLE = 'button:not(:disabled), input:not(:disabled), select:not(:disabled), textarea:not(:disabled), [tabindex]:not([tabindex="-1"])'

function Modal({ title, onClose, children, footer }: { title: string; onClose(): void; children: ReactNode; footer: ReactNode }) {
  const titleId = useId()
  const box = useRef<HTMLDivElement>(null)
  useEscapeToClose(onClose)
  useEffect(() => {
    const previous = document.activeElement instanceof HTMLElement ? document.activeElement : null
    box.current?.querySelector<HTMLElement>('input, select, textarea')?.focus()
    return () => previous?.focus?.()
  }, [])
  // Keys stay in the dialog (the grid behind it must not see them); Tab cycles inside it.
  const onKeyDown = (event: KeyboardEvent) => {
    event.stopPropagation()
    if (event.key === 'Escape' && !event.nativeEvent.isComposing) {
      event.preventDefault()
      onClose()
      return
    }
    if (event.key !== 'Tab' || !box.current) return
    const items = [...box.current.querySelectorAll<HTMLElement>(FOCUSABLE)]
    if (!items.length) return
    const first = items[0]
    const last = items[items.length - 1]
    if (event.shiftKey && document.activeElement === first) {
      event.preventDefault()
      last.focus()
    } else if (!event.shiftKey && document.activeElement === last) {
      event.preventDefault()
      first.focus()
    }
  }
  return createPortal(
    <div className="sd-calc-overlay" onMouseDown={(event) => event.target === event.currentTarget && onClose()}>
      <div ref={box} className="sd-calc" role="dialog" aria-modal="true" aria-labelledby={titleId} onKeyDown={onKeyDown}>
        <h2 id={titleId} className="sd-calc__title">{title}</h2>
        <div className="sd-calc__body">{children}</div>
        <div className="sd-calc__footer">{footer}</div>
      </div>
    </div>,
    document.body,
  )
}

/** Inserts `text` into an input at its caret (or replaces the selection) and puts the caret after it. */
function insertAtCaret(input: HTMLInputElement | null, value: string, set: (next: string) => void, text: string): void {
  const start = input?.selectionStart ?? value.length
  const end = input?.selectionEnd ?? value.length
  const before = value.slice(0, start)
  const spaced = (/[\s=(+\-*/^,<>]$/.test(before) || !before ? '' : ' ') + text
  set(before + spaced + value.slice(end))
  requestAnimationFrame(() => {
    if (!input) return
    input.focus()
    const caret = before.length + spaced.length
    input.setSelectionRange(caret, caret)
  })
}

export function CalcDialog({ controller, def, dialog }: { controller: DataController; def: PivotDef; dialog: PivotDialog }) {
  return dialog.kind === 'field'
    ? <CalculatedFieldDialog controller={controller} def={def} edit={dialog.edit} />
    : <CalculatedItemDialog controller={controller} def={def} edit={dialog.edit} field={dialog.field} />
}

function CalculatedFieldDialog({ controller, def, edit }: { controller: DataController; def: PivotDef; edit?: string }) {
  const { pivots } = controller
  const existing = def.calculatedFields ?? []
  const columns = pivots.fields(def)
  const [editing, setEditing] = useState<string | undefined>(edit)
  const current = existing.find((field) => field.name === editing)
  const [name, setName] = useState(current?.name ?? nextName(existing.map((field) => field.name), 'Field'))
  const [formula, setFormula] = useState(current?.formula ?? '= ')
  const [pick, setPick] = useState(columns[0]?.name ?? '')
  const [shown, setShown] = useState(false)
  const formulaRef = useRef<HTMLInputElement>(null)
  const ids = { name: useId(), formula: useId(), fields: useId(), message: useId() }
  const close = () => pivots.closeDialog()

  const others = existing.filter((field) => field.name !== editing)
  const problem = calculatedFieldProblem({ name: name.trim(), formula }, columns, others)
  const choose = (value: string) => {
    const field = existing.find((candidate) => candidate.name === value)
    setEditing(field?.name)
    setName(field?.name ?? nextName(existing.map((candidate) => candidate.name), 'Field'))
    setFormula(field?.formula ?? '= ')
    setShown(false)
  }
  const save = async () => {
    setShown(true)
    if (problem) return
    const ok = await pivots.setCalculatedField(def.id, { name: name.trim(), formula }, editing)
    if (ok || !pivots.problem(def.id)) close()
  }
  const remove = async () => {
    if (!editing) return
    await pivots.removeCalculatedField(def.id, editing)
    close()
  }
  const enter = (event: KeyboardEvent) => {
    if (event.key === 'Enter') {
      event.preventDefault()
      void save()
    }
  }
  return (
    <Modal
      title="Insert Calculated Field"
      onClose={close}
      footer={(
        <>
          {editing && <button type="button" className="sd-button sd-button--danger" onClick={() => void remove()}>Delete</button>}
          <span className="sd-calc__spacer" />
          <button type="button" className="sd-button" onClick={close}>Cancel</button>
          <button type="button" className="sd-button sd-button--primary" onClick={() => void save()}>{editing ? 'Modify' : 'Add'}</button>
        </>
      )}
    >
      {existing.length > 0 && (
        <label className="sd-calc__row">Calculated field
          <select className="sd-input" value={editing ?? ''} onChange={(event) => choose(event.target.value)}>
            <option value="">(new field)</option>
            {existing.map((field) => <option key={field.name} value={field.name}>{field.name}</option>)}
          </select>
        </label>
      )}
      <label className="sd-calc__row" htmlFor={ids.name}>Name</label>
      <input id={ids.name} className="sd-input" value={name} onChange={(event) => setName(event.target.value)} onKeyDown={enter} autoComplete="off" />
      <label className="sd-calc__row" htmlFor={ids.formula}>Formula</label>
      <input
        id={ids.formula}
        ref={formulaRef}
        className="sd-input sd-calc__formula"
        value={formula}
        onChange={(event) => setFormula(event.target.value)}
        onKeyDown={enter}
        spellCheck={false}
        autoComplete="off"
        aria-describedby={ids.message}
        aria-invalid={shown && !!problem}
      />
      <label className="sd-calc__row" htmlFor={ids.fields}>Fields</label>
      <div className="sd-calc__pick">
        <select id={ids.fields} className="sd-input" size={Math.min(8, Math.max(3, columns.length))} value={pick} onChange={(event) => setPick(event.target.value)} onDoubleClick={() => pick && insertAtCaret(formulaRef.current, formula, setFormula, formulaName(pick))}>
          {columns.map((column) => <option key={column.name} value={column.name}>{column.name}</option>)}
          {others.map((field) => <option key={`fx:${field.name}`} value={field.name}>{field.name} (calculated)</option>)}
        </select>
        <button type="button" className="sd-button" disabled={!pick} onClick={() => insertAtCaret(formulaRef.current, formula, setFormula, formulaName(pick))}>Insert Field</button>
      </div>
      <p id={ids.message} className={`sd-note${shown && problem ? ' sd-note--error' : ''}`} aria-live="polite">
        {shown && problem ? problem : 'Use + - * / ^, comparisons, IF, AND, OR, NOT, ROUND, ABS, MIN and MAX. Each field means its sum in the cell, as in Excel.'}
      </p>
    </Modal>
  )
}

function CalculatedItemDialog({ controller, def, edit, field: initialField }: { controller: DataController; def: PivotDef; edit?: string; field?: string }) {
  const { pivots } = controller
  const axisFields = [...def.rows, ...def.columns].filter((field) => !field.group).map((field) => field.column)
  const [field, setField] = useState(initialField && axisFields.includes(initialField) ? initialField : axisFields[0] ?? '')
  const existing = (def.calculatedItems ?? []).filter((item) => item.field === field)
  const [editing, setEditing] = useState<string | undefined>(edit)
  const current = existing.find((item) => item.name === editing)
  const [name, setName] = useState(current?.name ?? nextName(existing.map((item) => item.name), 'Formula'))
  const [formula, setFormula] = useState(current?.formula ?? '= ')
  const [items, setItems] = useState<string[] | null>(null)
  const [pick, setPick] = useState('')
  const [shown, setShown] = useState(false)
  const formulaRef = useRef<HTMLInputElement>(null)
  const ids = { field: useId(), name: useId(), formula: useId(), items: useId(), message: useId() }
  const close = () => pivots.closeDialog()

  useEffect(() => {
    let live = true
    setItems(null)
    if (!field) return
    pivots.fieldItems(def.id, field).then((result) => {
      if (!live) return
      const labels = result.values.filter((entry) => entry.value !== null).map((entry) => String(entry.value))
      setItems(labels)
      setPick(labels[0] ?? '')
    }).catch(() => live && setItems([]))
    return () => {
      live = false
    }
  }, [pivots, def.id, field])

  const blocked = useMemo(() => def.values.some((value) => !value.calculated && (value.measure || !CALCULATED_ITEM_AGGREGATES.has(value.aggregate))), [def.values])
  const others = (def.calculatedItems ?? []).filter((item) => !(item.field === field && item.name === editing))
  const draft: CalculatedItem = { field, name: name.trim(), formula }
  const problem = !field
    ? 'Put a field on Rows or Columns first: a calculated item belongs to one of them (grouped fields cannot have calculated items).'
    : blocked ? CALCULATED_ITEM_AGGREGATE_MESSAGE : calculatedItemProblem(draft, others, items ?? undefined)
  const choose = (value: string) => {
    const item = existing.find((candidate) => candidate.name === value)
    setEditing(item?.name)
    setName(item?.name ?? nextName(existing.map((candidate) => candidate.name), 'Formula'))
    setFormula(item?.formula ?? '= ')
    setShown(false)
  }
  const save = async () => {
    setShown(true)
    if (problem) return
    const ok = await pivots.setCalculatedItem(def.id, draft, editing)
    if (ok || !pivots.problem(def.id)) close()
  }
  const remove = async () => {
    if (!editing) return
    await pivots.removeCalculatedItem(def.id, field, editing)
    close()
  }
  const enter = (event: KeyboardEvent) => {
    if (event.key === 'Enter') {
      event.preventDefault()
      void save()
    }
  }
  const choices = [...(items ?? []), ...others.filter((item) => item.field === field).map((item) => item.name)]
  return (
    <Modal
      title={`Insert Calculated Item in "${field || '…'}"`}
      onClose={close}
      footer={(
        <>
          {editing && <button type="button" className="sd-button sd-button--danger" onClick={() => void remove()}>Delete</button>}
          <span className="sd-calc__spacer" />
          <button type="button" className="sd-button" onClick={close}>Cancel</button>
          <button type="button" className="sd-button sd-button--primary" onClick={() => void save()}>{editing ? 'Modify' : 'Add'}</button>
        </>
      )}
    >
      <label className="sd-calc__row" htmlFor={ids.field}>Field</label>
      <select id={ids.field} className="sd-input" value={field} onChange={(event) => {
        setField(event.target.value)
        setEditing(undefined)
        setShown(false)
      }}>
        {axisFields.length === 0 && <option value="">(no field on Rows or Columns)</option>}
        {axisFields.map((name) => <option key={name} value={name}>{name}</option>)}
      </select>
      {existing.length > 0 && (
        <label className="sd-calc__row">Calculated item
          <select className="sd-input" value={editing ?? ''} onChange={(event) => choose(event.target.value)}>
            <option value="">(new item)</option>
            {existing.map((item) => <option key={item.name} value={item.name}>{item.name}</option>)}
          </select>
        </label>
      )}
      <label className="sd-calc__row" htmlFor={ids.name}>Name</label>
      <input id={ids.name} className="sd-input" value={name} onChange={(event) => setName(event.target.value)} onKeyDown={enter} autoComplete="off" />
      <label className="sd-calc__row" htmlFor={ids.formula}>Formula</label>
      <input
        id={ids.formula}
        ref={formulaRef}
        className="sd-input sd-calc__formula"
        value={formula}
        onChange={(event) => setFormula(event.target.value)}
        onKeyDown={enter}
        spellCheck={false}
        autoComplete="off"
        aria-describedby={ids.message}
        aria-invalid={shown && !!problem}
      />
      <label className="sd-calc__row" htmlFor={ids.items}>Items</label>
      <div className="sd-calc__pick">
        <select id={ids.items} className="sd-input" size={Math.min(8, Math.max(3, choices.length))} value={pick} onChange={(event) => setPick(event.target.value)} onDoubleClick={() => pick && insertAtCaret(formulaRef.current, formula, setFormula, formulaName(pick))}>
          {items === null && <option value="" disabled>Loading…</option>}
          {choices.map((item) => <option key={item} value={item}>{item}</option>)}
        </select>
        <button type="button" className="sd-button" disabled={!pick} onClick={() => insertAtCaret(formulaRef.current, formula, setFormula, formulaName(pick))}>Insert Item</button>
      </div>
      <p id={ids.message} className={`sd-note${(shown || blocked) && problem ? ' sd-note--error' : ''}`} aria-live="polite">
        {(shown || blocked || !field) && problem ? problem : 'Each item name means that item\'s value in the same row and column, e.g. = North + South.'}
      </p>
      <p className="sd-note sd-note--warn">{CALCULATED_ITEM_TOTALS_WARNING}</p>
    </Modal>
  )
}

/** "Field1", "Field2", … the first name not taken. */
function nextName(taken: readonly string[], stem: string): string {
  const lower = new Set(taken.map((name) => name.toLowerCase()))
  for (let n = 1; ; n++) if (!lower.has(`${stem}${n}`.toLowerCase())) return `${stem}${n}`
}
