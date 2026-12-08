/**
 * Name Manager, the New/Edit Name box, Create from Selection and Apply Names.
 */
import { type KeyboardEvent, useMemo, useState } from 'react'
import { getController } from '../current'
import type { NameFilter } from '../names/controller'
import { Button, Buttons, Check, DialogForm, ErrorText, Field, useUpdates } from './common'

const FILTERS: Array<{ id: NameFilter; label: string }> = [
  { id: 'all', label: 'All names' },
  { id: 'workbook', label: 'Names scoped to workbook' },
  { id: 'sheet', label: 'Names scoped to this sheet' },
  { id: 'errors', label: 'Names with errors' },
  { id: 'names', label: 'Defined names' },
  { id: 'tables', label: 'Table names' },
]

export function NameManagerDialog() {
  const controller = getController()
  useUpdates(controller?.names.changed.subscribe ?? (() => () => {}))
  const [filter, setFilter] = useState<NameFilter>('all')
  const [selected, setSelected] = useState<string | null>(null)
  if (!controller) return null
  const { names } = controller
  const rows = names.rows(filter)
  const current = rows.find((row) => row.id === selected) ?? null
  const close = () => controller.dialogs.close('name-manager')
  const edit = () => current?.kind === 'name' && names.openEdit(current.id)
  const remove = () => {
    if (current?.kind !== 'name') return
    names.remove([current.id])
    setSelected(null)
  }
  const keyDown = (event: KeyboardEvent, id: string) => {
    if (event.key === 'Enter') {
      event.preventDefault()
      names.openEdit(id)
    } else if (event.key === 'Delete') remove()
    else if (event.key === 'ArrowDown' || event.key === 'ArrowUp') {
      event.preventDefault()
      const sibling = (event.currentTarget as HTMLElement)[event.key === 'ArrowDown' ? 'nextElementSibling' : 'previousElementSibling'] as HTMLElement | null
      sibling?.focus()
      sibling?.click()
    }
  }
  return (
    <DialogForm label="Name Manager" onCancel={close} className="au-names">
      <div className="au-names__bar">
        <Button onClick={() => names.openEdit()}>New…</Button>
        <Button onClick={edit} disabled={current?.kind !== 'name'}>Edit…</Button>
        <Button onClick={remove} disabled={current?.kind !== 'name'}>Delete</Button>
        <select className="au-select" aria-label="Filter" value={filter} onChange={(event) => setFilter(event.target.value as NameFilter)}>
          {FILTERS.map((item) => <option key={item.id} value={item.id}>{item.label}</option>)}
        </select>
      </div>
      <div className="au-table-wrap">
        <table className="au-table" aria-label="Names">
          <thead>
            <tr><th>Name</th><th>Value</th><th>Refers To</th><th>Scope</th><th>Comment</th></tr>
          </thead>
          <tbody>
            {rows.length === 0 && (
              <tr className="au-table__empty"><td colSpan={5}>{filter === 'all' ? 'This workbook has no names yet. Choose New to define one.' : 'No names match this filter.'}</td></tr>
            )}
            {rows.map((row) => (
              <tr
                key={row.id}
                tabIndex={0}
                aria-selected={row.id === selected}
                onClick={() => setSelected(row.id)}
                onFocus={() => setSelected(row.id)}
                onDoubleClick={() => row.kind === 'name' && names.openEdit(row.id)}
                onKeyDown={(event) => keyDown(event, row.id)}
              >
                <td title={row.name}>{row.name}{row.kind === 'table' ? ' (table)' : ''}</td>
                <td title={row.value}>{row.value}</td>
                <td title={row.refersTo}>{row.refersTo}</td>
                <td>{row.scopeLabel}</td>
                <td title={row.comment}>{row.comment}</td>
              </tr>
            ))}
          </tbody>
        </table>
      </div>
      <Buttons>
        <Button onClick={close}>Close</Button>
      </Buttons>
    </DialogForm>
  )
}

export function NameEditDialog() {
  const controller = getController()
  const initial = controller?.names.editing ?? null
  const [name, setName] = useState(initial?.name ?? '')
  const [scope, setScope] = useState(initial?.scope ?? '')
  const [comment, setComment] = useState(initial?.comment ?? '')
  const [refersTo, setRefersTo] = useState(initial?.refersTo ?? '=')
  const [error, setError] = useState<string | null>(null)
  const scopes = useMemo(() => controller?.names.scopes() ?? [], [controller])
  if (!controller || !initial) return null
  const close = () => controller.dialogs.close('name-edit')
  const save = () => {
    try {
      controller.names.save({ id: initial.id, name, scope, comment, refersTo })
      close()
    } catch (problem) {
      setError(problem instanceof Error ? problem.message : String(problem))
    }
  }
  return (
    <DialogForm label={initial.id ? 'Edit Name' : 'New Name'} onSubmit={save} onCancel={close}>
      <Field label="Name">
        {(id) => <input id={id} className="au-input" type="text" value={name} autoFocus spellCheck={false} autoComplete="off" onChange={(event) => setName(event.target.value)} />}
      </Field>
      <Field label="Scope" hint={initial.id ? undefined : 'A sheet-scoped name can be used without a prefix only on that sheet.'}>
        {(id) => (
          <select id={id} className="au-select" value={scope} onChange={(event) => setScope(event.target.value)}>
            {scopes.map((item) => <option key={item.id} value={item.id}>{item.label}</option>)}
          </select>
        )}
      </Field>
      <Field label="Comment">
        {(id) => <textarea id={id} className="au-textarea" value={comment} onChange={(event) => setComment(event.target.value)} />}
      </Field>
      <Field label="Refers to" hint="A range (=Sheet1!$A$1:$A$9), a constant (=0.2) or a formula, including =LAMBDA(x, x*2).">
        {(id) => <input id={id} className="au-input" type="text" value={refersTo} spellCheck={false} autoComplete="off" onChange={(event) => setRefersTo(event.target.value)} />}
      </Field>
      <ErrorText>{error}</ErrorText>
      <Buttons>
        <Button primary submit>OK</Button>
        <Button onClick={close}>Cancel</Button>
      </Buttons>
    </DialogForm>
  )
}

export function CreateNamesDialog() {
  const controller = getController()
  const guess = useMemo(() => controller?.names.guessEdges() ?? {}, [controller])
  const [top, setTop] = useState(!!guess.top)
  const [left, setLeft] = useState(!!guess.left)
  const [bottom, setBottom] = useState(false)
  const [right, setRight] = useState(false)
  const [error, setError] = useState<string | null>(null)
  if (!controller) return null
  const close = () => controller.dialogs.close('create-names')
  const create = () => {
    if (!top && !left && !bottom && !right) return setError('Choose where the labels are.')
    const result = controller.names.createFromSelection({ top, left, bottom, right })
    const made = result.created.length + result.replaced.length
    if (!made) return setError(result.skipped.length ? `No names could be made from: ${result.skipped.join(', ')}.` : 'No text labels were found along that edge of the selection.')
    controller.notify(`${made} name${made === 1 ? '' : 's'} created${result.replaced.length ? ` (${result.replaced.length} replaced)` : ''}${result.skipped.length ? `; skipped ${result.skipped.join(', ')}` : ''}.`)
    close()
  }
  return (
    <DialogForm label="Create Names from Selection" onSubmit={create} onCancel={close}>
      <div className="au-note">Create names from values in the:</div>
      <Check label="Top row" checked={top} onChange={setTop} />
      <Check label="Left column" checked={left} onChange={setLeft} />
      <Check label="Bottom row" checked={bottom} onChange={setBottom} />
      <Check label="Right column" checked={right} onChange={setRight} />
      <ErrorText>{error}</ErrorText>
      <Buttons>
        <Button primary submit autoFocus>OK</Button>
        <Button onClick={close}>Cancel</Button>
      </Buttons>
    </DialogForm>
  )
}

export function ApplyNamesDialog() {
  const controller = getController()
  const available = useMemo(() => controller?.names.namedRanges().map((item) => item.name) ?? [], [controller])
  const [chosen, setChosen] = useState<string[]>(available)
  const [error, setError] = useState<string | null>(null)
  if (!controller) return null
  const close = () => controller.dialogs.close('apply-names')
  const apply = () => {
    if (!chosen.length) return setError('Select at least one name.')
    const result = controller.names.applyNames(chosen)
    if (!result.cells) return setError('No formula in the selection refers to exactly the cells of these names.')
    controller.notify(`Names applied in ${result.cells} formula${result.cells === 1 ? '' : 's'} (${result.replaced} reference${result.replaced === 1 ? '' : 's'}).`)
    close()
  }
  return (
    <DialogForm label="Apply Names" onSubmit={apply} onCancel={close}>
      <label className="au-note" htmlFor="au-apply-names">Apply names (to the selected formulas, or the whole sheet when one cell is selected):</label>
      <select
        id="au-apply-names"
        className="au-list"
        multiple
        autoFocus
        value={chosen}
        onChange={(event) => setChosen([...event.target.selectedOptions].map((option) => option.value))}
      >
        {available.map((name) => <option key={name} value={name}>{name}</option>)}
      </select>
      <div className="au-hint">References are matched whether or not they use $.</div>
      <ErrorText>{error}</ErrorText>
      <Buttons>
        <Button primary submit>OK</Button>
        <Button onClick={close}>Cancel</Button>
      </Buttons>
    </DialogForm>
  )
}
