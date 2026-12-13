/**
 * Data > Relationships: the data model in one window.
 *
 * - Diagram: each data table is a box listing its columns. Drag a column of a fact
 *   table onto the matching column of a lookup table to relate them; drag a box by
 *   its title to move it (positions are saved with the workbook); click a line to
 *   change or delete that relationship. Lines end in * (many) and 1 (one); inactive
 *   ones are dashed.
 * - Relationships: the same as a list, a form to add one, and detected suggestions.
 * - Measures & columns: named measures (aggregates) and calculated columns (row-level).
 */
import { type KeyboardEvent, type PointerEvent as ReactPointerEvent, useEffect, useMemo, useRef, useState, useSyncExternalStore } from 'react'
import { FUNCTION_NAMES } from '../../query/expr'
import { useEscapeToClose } from '../../app/use-escape'
import type { DataController } from '../controller'
import type { ModelResult } from '../model/manager'
import { MEASURE_FUNCTIONS } from '../model/measures'
import type { Suggestion } from '../model/relationships'
import type { CrossFilter, DiagramPosition, Measure, ModelTable, Relationship } from '../model/types'
import './data.css'
import './model.css'

const BOX_WIDTH = 190
const HEADER = 28
const ROW = 22
const FORMATS: Array<[string, string]> = [
  ['', 'General'], ['#,##0', '1,235'], ['#,##0.00', '1,234.57'], ['0.0%', '12.3%'], ['0.00%', '12.35%'], ['$#,##0.00', '$1,234.57'],
]

type View = 'diagram' | 'list' | 'measures'

function useVersion(controller: DataController): void {
  useSyncExternalStore(controller.subscribe, controller.getVersion)
}

function Messages({ result }: { result: ModelResult | null }) {
  if (!result) return null
  return (
    <>
      {result.errors.map((text) => <p key={text} className="sd-note sd-note--error" role="alert">{text}</p>)}
      {result.warnings.map((text) => <p key={text} className="sd-note sd-note--warn">{text}</p>)}
      {result.ok && result.errors.length === 0 && result.warnings.length === 0 && <p className="sd-note sd-note--ok">Done.</p>}
    </>
  )
}

export function RelationshipsHost({ controller }: { controller: DataController }) {
  useVersion(controller)
  const { model } = controller
  useEscapeToClose(() => model.closeDialog(), model.isDialogOpen())
  if (!model.isDialogOpen()) return null
  const view = model.dialogView()
  const tabs: Array<[View, string]> = [['diagram', 'Diagram'], ['list', 'Relationships'], ['measures', 'Measures & columns']]
  // Keys stay in the dialog; Escape closes it.
  const onKeyDown = (event: KeyboardEvent) => {
    event.stopPropagation()
    if (event.key === 'Escape') model.closeDialog()
    // Undo and redo outside a text box act on the workbook, so a model change can be taken back here.
    const target = event.target as HTMLElement
    const typing = target.tagName === 'TEXTAREA' || target.tagName === 'SELECT' || (target instanceof HTMLInputElement && target.type !== 'checkbox')
    const key = event.key.toLowerCase()
    if (!typing && (event.metaKey || event.ctrlKey) && !event.altKey && (key === 'z' || key === 'y')) {
      event.preventDefault()
      if (key === 'y' || event.shiftKey) controller.redo()
      else controller.undo()
    }
  }
  return (
    <div className="sd-model-overlay" role="presentation" onMouseDown={(event) => event.target === event.currentTarget && model.closeDialog()}>
      <div className="sd-model" role="dialog" aria-modal="true" aria-label="Data model" onKeyDown={onKeyDown}>
        <div className="sd-model__head">
          <strong>Data model</strong>
          <div className="sd-model__tabs" role="tablist">
            {tabs.map(([id, label]) => (
              <button key={id} type="button" role="tab" aria-selected={view === id} className={`sd-model__tab${view === id ? ' is-active' : ''}`} onClick={() => model.setDialogView(id)}>{label}</button>
            ))}
          </div>
          <button type="button" className="sd-icon" aria-label="Close" onClick={() => model.closeDialog()}>×</button>
        </div>
        {model.tables().length === 0
          ? <p className="sd-note sd-model__empty">This workbook has no data tables yet. Import a file, load a query into a data table, or use "Add range as table" in the Data panel.</p>
          : view === 'diagram' ? <Diagram controller={controller} /> : view === 'list' ? <RelationshipList controller={controller} /> : <MeasuresView controller={controller} />}
      </div>
    </div>
  )
}

// ------------------------------------------------------------------ diagram

function defaultPosition(index: number): DiagramPosition {
  return { x: 24 + (index % 4) * (BOX_WIDTH + 70), y: 24 + Math.floor(index / 4) * 280 }
}

function Diagram({ controller }: { controller: DataController }) {
  const { model } = controller
  const tables = model.tables()
  const relationships = model.relationships()
  const saved = model.diagram()
  const [moving, setMoving] = useState<{ tableId: string; x: number; y: number } | null>(null)
  const [selected, setSelected] = useState<string | null>(null)
  const [result, setResult] = useState<ModelResult | null>(null)
  const [dropTarget, setDropTarget] = useState<string | null>(null)
  /** A column being dragged onto another to relate them: where it started and where the pointer is (diagram coordinates). */
  const [linking, setLinking] = useState<{ tableId: string; column: string; x: number; y: number; cx: number; cy: number } | null>(null)
  const drag = useRef<{ tableId: string; dx: number; dy: number; startX: number; startY: number } | null>(null)
  const canvas = useRef<HTMLDivElement | null>(null)

  const position = (table: ModelTable, index: number): DiagramPosition => {
    if (moving?.tableId === table.id) return moving
    return saved.get(table.id) ?? defaultPosition(index)
  }
  const boxes = new Map(tables.map((table, i) => [table.id, { table, ...position(table, i) }]))
  const width = Math.max(600, ...[...boxes.values()].map((box) => box.x + BOX_WIDTH + 40))
  const height = Math.max(360, ...[...boxes.values()].map((box) => box.y + HEADER + box.table.columns.length * ROW + 40))

  const onHeaderDown = (event: ReactPointerEvent, tableId: string) => {
    const box = boxes.get(tableId)
    if (!box || event.button !== 0) return
    ;(event.target as HTMLElement).setPointerCapture?.(event.pointerId)
    drag.current = { tableId, dx: event.clientX - box.x, dy: event.clientY - box.y, startX: box.x, startY: box.y }
  }
  const onHeaderMove = (event: ReactPointerEvent) => {
    const current = drag.current
    if (!current) return
    setMoving({ tableId: current.tableId, x: Math.max(0, event.clientX - current.dx), y: Math.max(0, event.clientY - current.dy) })
  }
  const onHeaderUp = () => {
    const current = drag.current
    drag.current = null
    if (current && moving && (moving.x !== current.startX || moving.y !== current.startY)) model.setPosition(current.tableId, moving)
    setMoving(null)
  }

  const relate = async (from: { tableId: string; column: string }, to: { tableId: string; column: string }) => {
    if (from.tableId === to.tableId) return
    setResult(await model.addRelationship({ fromTable: from.tableId, fromColumn: from.column, toTable: to.tableId, toColumn: to.column }))
  }

  /** The column under the pointer, from its data attributes. */
  const columnAt = (clientX: number, clientY: number) => {
    const element = document.elementFromPoint(clientX, clientY)?.closest('[data-model-table]') as HTMLElement | null
    return element ? { tableId: element.dataset.modelTable!, column: element.dataset.column! } : null
  }
  const toCanvas = (clientX: number, clientY: number) => {
    const rect = canvas.current?.getBoundingClientRect()
    return { x: clientX - (rect?.left ?? 0), y: clientY - (rect?.top ?? 0) }
  }
  // While linking, follow the pointer anywhere on the page and relate on release.
  useEffect(() => {
    if (!linking) return
    const move = (event: PointerEvent) => {
      const at = toCanvas(event.clientX, event.clientY)
      setLinking((current) => (current ? { ...current, cx: at.x, cy: at.y } : current))
      const over = columnAt(event.clientX, event.clientY)
      setDropTarget(over && over.tableId !== linking.tableId ? `${over.tableId}|${over.column}` : null)
    }
    const up = (event: PointerEvent) => {
      const over = columnAt(event.clientX, event.clientY)
      setLinking(null)
      setDropTarget(null)
      if (over && over.tableId !== linking.tableId) void relate({ tableId: linking.tableId, column: linking.column }, over)
    }
    window.addEventListener('pointermove', move)
    window.addEventListener('pointerup', up)
    return () => {
      window.removeEventListener('pointermove', move)
      window.removeEventListener('pointerup', up)
    }
  }, [linking?.tableId, linking?.column]) // eslint-disable-line react-hooks/exhaustive-deps

  const anchor = (tableId: string, column: string, side: 'left' | 'right') => {
    const box = boxes.get(tableId)
    if (!box) return null
    const index = box.table.columns.findIndex((candidate) => candidate.name === column)
    const y = box.y + HEADER + (index < 0 ? 0 : index * ROW + ROW / 2)
    return { x: side === 'left' ? box.x : box.x + BOX_WIDTH, y }
  }

  const selectedRel = relationships.find((rel) => rel.id === selected) ?? null

  return (
    <div className="sd-model__body sd-diagram-wrap">
      <p className="sd-note">Drag a column of a fact table (the "many" side) onto the matching column of a lookup table (the "one" side). Drag a table by its title to move it; click a line to edit it.</p>
      <Messages result={result} />
      <div className="sd-diagram" style={{ width, height }} data-testid="model-diagram" ref={canvas}>
        <svg className="sd-diagram__lines" width={width} height={height} aria-hidden={false}>
          {relationships.map((rel) => {
            const fromBox = boxes.get(rel.fromTable)
            const toBox = boxes.get(rel.toTable)
            if (!fromBox || !toBox) return null
            const leftToRight = fromBox.x <= toBox.x
            const a = anchor(rel.fromTable, rel.fromColumn, leftToRight ? 'right' : 'left')
            const b = anchor(rel.toTable, rel.toColumn, leftToRight ? 'left' : 'right')
            if (!a || !b) return null
            const bend = Math.max(40, Math.abs(b.x - a.x) / 2)
            const dir = leftToRight ? 1 : -1
            const d = `M${a.x},${a.y} C${a.x + bend * dir},${a.y} ${b.x - bend * dir},${b.y} ${b.x},${b.y}`
            const isSelected = rel.id === selected
            return (
              <g key={rel.id} className={`sd-rel${rel.active ? '' : ' is-inactive'}${isSelected ? ' is-selected' : ''}`} data-rel={rel.id}>
                <path d={d} className="sd-rel__hit" onClick={() => setSelected(rel.id)} />
                <path d={d} className="sd-rel__line" />
                <text x={a.x + 8 * dir} y={a.y - 5} className="sd-rel__end" textAnchor={leftToRight ? 'start' : 'end'}>{rel.cardinality === 'one-to-one' ? '1' : '*'}</text>
                <text x={b.x - 8 * dir} y={b.y - 5} className="sd-rel__end" textAnchor={leftToRight ? 'end' : 'start'}>1</text>
              </g>
            )
          })}
          {linking && <line x1={linking.x} y1={linking.y} x2={linking.cx} y2={linking.cy} className="sd-rel__draft" />}
        </svg>
        {[...boxes.values()].map(({ table, x, y }) => (
          <div key={table.id} className="sd-box" style={{ left: x, top: y, width: BOX_WIDTH }} data-table={table.name}>
            <div className="sd-box__head" onPointerDown={(event) => onHeaderDown(event, table.id)} onPointerMove={onHeaderMove} onPointerUp={onHeaderUp} title="Drag to move">
              {table.name}
            </div>
            <ul className="sd-box__columns">
              {table.columns.map((column) => {
                const key = `${table.id}|${column.name}`
                return (
                  <li
                    key={column.name}
                    className={`sd-box__column${dropTarget === key ? ' is-target' : ''}${linking?.tableId === table.id && linking.column === column.name ? ' is-source' : ''}`}
                    data-model-table={table.id}
                    data-column={column.name}
                    title={`${column.name} (${column.type}). Drag onto the matching column of a lookup table to relate them.`}
                    onPointerDown={(event) => {
                      if (event.button !== 0) return
                      event.preventDefault()
                      const index = table.columns.indexOf(column)
                      const start = { x: x + BOX_WIDTH, y: y + HEADER + index * ROW + ROW / 2 }
                      const at = toCanvas(event.clientX, event.clientY)
                      setLinking({ tableId: table.id, column: column.name, ...start, cx: at.x, cy: at.y })
                    }}
                  >
                    <span>{column.name}</span><code>{column.kind === 'number' ? '#' : column.kind === 'date' || column.kind === 'datetime' ? '◷' : column.kind === 'boolean' ? '✓' : 'A'}</code>
                  </li>
                )
              })}
            </ul>
          </div>
        ))}
      </div>
      {selectedRel && <RelationshipEditor controller={controller} rel={selectedRel} onDone={(next) => (next ? setResult(next) : setSelected(null))} />}
    </div>
  )
}

function describeRel(tables: readonly ModelTable[], rel: Relationship): { from: string; to: string } {
  const name = (id: string) => tables.find((table) => table.id === id)?.name ?? '(deleted)'
  return { from: `${name(rel.fromTable)}[${rel.fromColumn}]`, to: `${name(rel.toTable)}[${rel.toColumn}]` }
}

function RelationshipEditor({ controller, rel, onDone }: { controller: DataController; rel: Relationship; onDone(result: ModelResult | null): void }) {
  const { model } = controller
  const text = describeRel(model.tables(), rel)
  const change = async (patch: Partial<Relationship>) => onDone(await model.updateRelationship(rel.id, patch))
  return (
    <div className="sd-releditor" data-testid="relationship-editor">
      <strong>{text.from} → {text.to}</strong>
      <label className="sd-check"><input type="checkbox" checked={rel.active} onChange={(event) => void change({ active: event.target.checked })} />Active</label>
      <label>Cardinality
        <select className="sd-input" value={rel.cardinality} onChange={(event) => void change({ cardinality: event.target.value as Relationship['cardinality'] })}>
          <option value="many-to-one">Many to one (*:1)</option>
          <option value="one-to-one">One to one (1:1)</option>
        </select>
      </label>
      <label>Cross filter
        <select className="sd-input" value={rel.crossFilter} onChange={(event) => void change({ crossFilter: event.target.value as CrossFilter })}>
          <option value="single">Single (lookup filters facts)</option>
          <option value="both">Both (pivots still filter one way)</option>
        </select>
      </label>
      <button type="button" className="sd-button sd-button--danger" onClick={() => { model.removeRelationship(rel.id); onDone(null) }}>Delete</button>
    </div>
  )
}

// ------------------------------------------------------------------- list

function RelationshipList({ controller }: { controller: DataController }) {
  const { model } = controller
  const tables = model.tables()
  const relationships = model.relationships()
  const [form, setForm] = useState({ fromTable: tables[0]?.id ?? '', fromColumn: '', toTable: tables[1]?.id ?? '', toColumn: '' })
  const [result, setResult] = useState<ModelResult | null>(null)
  const [suggestions, setSuggestions] = useState<Suggestion[] | null>(null)
  const [busy, setBusy] = useState(false)
  const columnsOf = (tableId: string) => tables.find((table) => table.id === tableId)?.columns ?? []
  const nameOf = (tableId: string) => tables.find((table) => table.id === tableId)?.name ?? '?'

  const add = async (input: Suggestion) => {
    setBusy(true)
    try {
      const outcome = await model.addRelationship(input)
      setResult(outcome)
      if (outcome.ok) setSuggestions((list) => list?.filter((item) => item !== input) ?? null)
    } finally {
      setBusy(false)
    }
  }
  const detect = async () => {
    setBusy(true)
    try {
      setSuggestions(await model.suggestions())
    } finally {
      setBusy(false)
    }
  }

  return (
    <div className="sd-model__body">
      {relationships.length === 0 ? <p className="sd-note">No relationships yet.</p> : (
        <table className="sd-model__table">
          <thead><tr><th>From (many)</th><th>To (one)</th><th>Active</th><th>Cross filter</th><th /></tr></thead>
          <tbody>
            {relationships.map((rel) => {
              const text = describeRel(tables, rel)
              return (
                <tr key={rel.id} data-rel={rel.id}>
                  <td>{text.from}</td>
                  <td>{text.to}{rel.cardinality === 'one-to-one' ? ' (1:1)' : ''}</td>
                  <td><input type="checkbox" aria-label="Active" checked={rel.active} onChange={(event) => void model.updateRelationship(rel.id, { active: event.target.checked }).then(setResult)} /></td>
                  <td>{rel.crossFilter === 'both' ? 'Both' : 'Single'}</td>
                  <td><button type="button" className="sd-link" onClick={() => model.removeRelationship(rel.id)}>Delete</button></td>
                </tr>
              )
            })}
          </tbody>
        </table>
      )}

      <h3>New relationship</h3>
      <div className="sd-model__form">
        <label>Table (many)
          <select className="sd-input" value={form.fromTable} onChange={(event) => setForm({ ...form, fromTable: event.target.value, fromColumn: '' })}>
            {tables.map((table) => <option key={table.id} value={table.id}>{table.name}</option>)}
          </select>
        </label>
        <label>Column
          <select className="sd-input" value={form.fromColumn} onChange={(event) => setForm({ ...form, fromColumn: event.target.value })}>
            <option value="">Choose…</option>
            {columnsOf(form.fromTable).map((column) => <option key={column.name} value={column.name}>{column.name}</option>)}
          </select>
        </label>
        <label>Related table (one)
          <select className="sd-input" value={form.toTable} onChange={(event) => setForm({ ...form, toTable: event.target.value, toColumn: '' })}>
            {tables.map((table) => <option key={table.id} value={table.id}>{table.name}</option>)}
          </select>
        </label>
        <label>Related column
          <select className="sd-input" value={form.toColumn} onChange={(event) => setForm({ ...form, toColumn: event.target.value })}>
            <option value="">Choose…</option>
            {columnsOf(form.toTable).map((column) => <option key={column.name} value={column.name}>{column.name}</option>)}
          </select>
        </label>
        <button type="button" className="sd-button sd-button--primary" disabled={busy || !form.fromColumn || !form.toColumn} onClick={() => void add(form)}>Add</button>
      </div>
      <Messages result={result} />

      <h3>Suggestions</h3>
      <p className="sd-note">Columns with the same name in two tables, where one side has no repeated values.</p>
      <button type="button" className="sd-button" disabled={busy} onClick={() => void detect()}>{busy ? 'Checking…' : 'Detect relationships'}</button>
      {suggestions && suggestions.length === 0 && <p className="sd-note">Nothing found.</p>}
      {suggestions && suggestions.length > 0 && (
        <ul className="sd-list" data-testid="suggestions">
          {suggestions.map((item) => (
            <li key={`${item.fromTable}|${item.fromColumn}|${item.toTable}`} className="sd-row">
              <span>{nameOf(item.fromTable)}[{item.fromColumn}] → {nameOf(item.toTable)}[{item.toColumn}]</span>
              <button type="button" className="sd-link" disabled={busy} onClick={() => void add(item)}>Add</button>
            </li>
          ))}
        </ul>
      )}
    </div>
  )
}

// --------------------------------------------------------------- measures

const AGGREGATE_HELP = Object.keys(MEASURE_FUNCTIONS).join(', ')

function MeasureForm({ controller, measure, onDone }: { controller: DataController; measure?: Measure; onDone(): void }) {
  const { model } = controller
  const tables = model.tables()
  const [draft, setDraft] = useState<Omit<Measure, 'id'>>(measure ?? { tableId: tables[0]?.id ?? '', name: '', expression: '', format: '' })
  const [touched, setTouched] = useState(false)
  const problem = useMemo(() => (draft.name || draft.expression ? model.measureProblem(draft, measure?.id) : null), [model, draft, measure?.id])
  const save = () => {
    setTouched(true)
    const outcome = measure ? model.updateMeasure(measure.id, draft) : model.addMeasure(draft)
    if (outcome.ok) onDone()
  }
  return (
    <div className="sd-model__form sd-model__form--stack" data-testid="measure-form">
      <div className="sd-model__form">
        <label>Table
          <select className="sd-input" value={draft.tableId} onChange={(event) => setDraft({ ...draft, tableId: event.target.value })}>
            {tables.map((table) => <option key={table.id} value={table.id}>{table.name}</option>)}
          </select>
        </label>
        <label>Name<input className="sd-input" aria-label="Measure name" value={draft.name} onChange={(event) => setDraft({ ...draft, name: event.target.value })} placeholder="Margin" /></label>
        <label>Format
          <select className="sd-input" value={draft.format ?? ''} onChange={(event) => setDraft({ ...draft, format: event.target.value || undefined })}>
            {FORMATS.map(([pattern, sample]) => <option key={pattern} value={pattern}>{sample}</option>)}
            {draft.format && !FORMATS.some(([pattern]) => pattern === draft.format) && <option value={draft.format}>{draft.format}</option>}
          </select>
        </label>
      </div>
      <label>Expression
        <textarea className="sd-input sd-model__expr" aria-label="Measure expression" rows={2} value={draft.expression} placeholder="SUM([Profit]) / SUM([Revenue])" onChange={(event) => setDraft({ ...draft, expression: event.target.value })} />
      </label>
      {problem && (touched || draft.expression) ? <p className="sd-note sd-note--error" role="alert">{problem}</p> : null}
      <div className="sd-row">
        <button type="button" className="sd-button sd-button--primary" disabled={!!problem || !draft.name.trim()} onClick={save}>{measure ? 'Save' : 'Add measure'}</button>
        {measure && <button type="button" className="sd-button" onClick={onDone}>Cancel</button>}
      </div>
    </div>
  )
}

function CalculatedColumnForm({ controller }: { controller: DataController }) {
  const { model } = controller
  const tables = model.tables()
  const [draft, setDraft] = useState({ tableId: tables[0]?.id ?? '', name: '', expression: '' })
  const [result, setResult] = useState<ModelResult | null>(null)
  const [busy, setBusy] = useState(false)
  const add = async () => {
    setBusy(true)
    try {
      const outcome = await model.addCalculatedColumn(draft)
      setResult(outcome)
      if (outcome.ok) setDraft({ ...draft, name: '', expression: '' })
    } finally {
      setBusy(false)
    }
  }
  return (
    <div className="sd-model__form sd-model__form--stack" data-testid="calc-form">
      <div className="sd-model__form">
        <label>Table
          <select className="sd-input" value={draft.tableId} onChange={(event) => setDraft({ ...draft, tableId: event.target.value })}>
            {tables.map((table) => <option key={table.id} value={table.id}>{table.name}</option>)}
          </select>
        </label>
        <label>Name<input className="sd-input" aria-label="Column name" value={draft.name} onChange={(event) => setDraft({ ...draft, name: event.target.value })} placeholder="Profit" /></label>
      </div>
      <label>Expression (per row)
        <textarea className="sd-input sd-model__expr" aria-label="Column expression" rows={2} value={draft.expression} placeholder="[Revenue] - [Cost]" onChange={(event) => setDraft({ ...draft, expression: event.target.value })} />
      </label>
      <Messages result={result && !result.ok ? result : null} />
      <button type="button" className="sd-button sd-button--primary" disabled={busy || !draft.name.trim() || !draft.expression.trim()} onClick={() => void add()}>Add column</button>
    </div>
  )
}

function MeasuresView({ controller }: { controller: DataController }) {
  const { model } = controller
  const tables = model.tables()
  const measures = model.measures()
  const calculated = model.calculatedColumns()
  const [editing, setEditing] = useState<string | null>(null)
  const unitId = controller.activeUnitId()
  const nameOf = (tableId: string) => tables.find((table) => table.id === tableId)?.name ?? '(deleted)'
  useEffect(() => setEditing(null), [unitId])

  return (
    <div className="sd-model__body">
      <h3>Measures</h3>
      <p className="sd-note">
        A measure is calculated from aggregates for each cell of a pivot, e.g. <code>SUM([Profit]) / SUM([Revenue])</code> or <code>DISTINCTCOUNT(Customers[Region])</code>.
        Aggregates: {AGGREGATE_HELP}. Inside an aggregate, <code>[Column]</code> is a column of the measure's table and <code>Table[Column]</code> one of a related table;
        outside, <code>[Name]</code> is another measure. Also: DIVIDE(a, b, [if zero]), IF, ROUND, ABS and the other functions of custom columns.
      </p>
      {measures.length === 0 ? <p className="sd-note">No measures yet.</p> : (
        <ul className="sd-list">
          {measures.map((measure) => (
            <li key={measure.id} className="sd-measure" data-measure={measure.name}>
              {editing === measure.id
                ? <MeasureForm controller={controller} measure={measure} onDone={() => setEditing(null)} />
                : (
                  <>
                    <div className="sd-row"><strong>{measure.name}</strong><span className="sd-note">{nameOf(measure.tableId)}{measure.format ? ` · ${measure.format}` : ''}</span></div>
                    <code className="sd-measure__expr">{measure.expression}</code>
                    <div className="sd-row">
                      <button type="button" className="sd-link" onClick={() => setEditing(measure.id)}>Edit</button>
                      <button type="button" className="sd-link" onClick={() => model.removeMeasure(measure.id)}>Delete</button>
                    </div>
                  </>
                )}
            </li>
          ))}
        </ul>
      )}
      <MeasureForm key={measures.length} controller={controller} onDone={() => {}} />

      <h3>Calculated columns</h3>
      <p className="sd-note">A calculated column adds a value to every row of a table, like a custom column in a query. Functions: {FUNCTION_NAMES.join(', ')}.</p>
      {calculated.length === 0 ? <p className="sd-note">No calculated columns yet.</p> : (
        <ul className="sd-list">
          {calculated.map((column) => {
            const problem = unitId ? controller.calculatedColumnProblem(unitId, column.id) : null
            return (
              <li key={column.id} className="sd-measure" data-calc={column.name}>
                <div className="sd-row"><strong>{nameOf(column.tableId)}[{column.name}]</strong><span className="sd-note">{column.type}</span></div>
                <code className="sd-measure__expr">{column.expression}</code>
                {problem && <p className="sd-note sd-note--error">{problem}</p>}
                <button type="button" className="sd-link" onClick={() => model.removeCalculatedColumn(column.id)}>Delete</button>
              </li>
            )
          })}
        </ul>
      )}
      <CalculatedColumnForm controller={controller} />
    </div>
  )
}
