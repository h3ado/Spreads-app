/**
 * The pivot builder: a field list and four shelves (Filters, Columns, Rows, Values),
 * like Excel's. Fields are dragged between shelves or clicked into the natural one;
 * each placed field opens to its own settings. Every change calls `pivots.update`,
 * which redraws the pivot and is one undo step.
 */
import { type DragEvent, type KeyboardEvent, useCallback, useEffect, useState } from 'react'
import type { DataController } from '../controller'
import type { Column, DateGrouping, Filter, Grouping } from '../model'
import {
  AGGREGATE_LABELS, type Aggregate, aggregatesFor, type AxisField, defaultAggregate, defaultGrouping, type PivotDef, type PivotOptions,
  SHOW_AS, SHOW_AS_LABELS, type ShowAs, type ValueField, valueLabel,
} from '../pivot/model'
import type { Measure } from '../model/types'
import { CALCULATED_ITEM_TOTALS_WARNING } from '../pivot/model'
import { CalcDialog } from './CalcDialogs'
import { FilterEditor } from './FilterEditor'
import './model.css'
import './calc.css'

type Shelf = 'filters' | 'columns' | 'rows' | 'values'

interface DragPayload {
  column: string
  from: Shelf | 'fields'
  index: number
  /** Set when a measure is dragged from the field list (it can only go to Values). */
  measure?: string
}

const SHELVES: Array<[Shelf, string]> = [['filters', 'Filters'], ['columns', 'Columns'], ['rows', 'Rows'], ['values', 'Values']]
const DRAG_TYPE = 'application/x-sheet-pivot-field'
const FORMATS: Array<[string, string]> = [
  ['', 'General'], ['#,##0', '1,235'], ['#,##0.00', '1,234.57'], ['0.00', '1234.57'], ['0%', '12%'], ['0.00%', '12.35%'], ['$#,##0.00', '$1,234.57'],
]
const DATE_GROUPS: Array<[DateGrouping, string]> = [['year', 'Year'], ['quarter', 'Quarter'], ['month', 'Month'], ['week', 'Week'], ['day', 'Day']]

const kindGlyph = (column: Column | undefined) => (!column ? '?' : column.kind === 'number' ? '#' : column.kind === 'date' || column.kind === 'datetime' ? '◷' : column.kind === 'boolean' ? '✓' : 'A')

/** Removes a field from a shelf and fixes the references other fields hold to value positions. */
function withoutValue(def: PivotDef, index: number): PivotDef {
  const fix = (field: AxisField): AxisField => {
    const next = { ...field }
    if (next.sortBy) {
      if (next.sortBy.value === index) delete next.sortBy
      else if (next.sortBy.value > index) next.sortBy = { value: next.sortBy.value - 1 }
    }
    if (next.top) {
      if (next.top.value === index) delete next.top
      else if (next.top.value > index) next.top = { ...next.top, value: next.top.value - 1 }
    }
    return next
  }
  return { ...def, values: def.values.filter((_, i) => i !== index), rows: def.rows.map(fix), columns: def.columns.map(fix) }
}

function removeFrom(def: PivotDef, shelf: Shelf, index: number): PivotDef {
  if (shelf === 'values') return withoutValue(def, index)
  if (shelf === 'filters') return { ...def, filters: def.filters.filter((_, i) => i !== index) }
  return { ...def, [shelf]: def[shelf].filter((_, i) => i !== index) }
}

function addTo(def: PivotDef, shelf: Shelf, column: Column, at?: number): PivotDef {
  const insert = <T,>(list: T[], item: T) => {
    const next = [...list]
    next.splice(at ?? next.length, 0, item)
    return next
  }
  if (shelf === 'values') return { ...def, values: insert(def.values, { column: column.name, aggregate: defaultAggregate(column), showAs: 'none' }) }
  if (shelf === 'filters') {
    return def.filters.some((filter) => filter.column === column.name) ? def : { ...def, filters: insert<Filter>(def.filters, { column: column.name, op: 'notIn', values: [] }) }
  }
  // A field is on Rows or Columns at most once: the same key twice adds nothing.
  if (def.rows.some((field) => field.column === column.name) || def.columns.some((field) => field.column === column.name)) return def
  const field: AxisField = { column: column.name, group: defaultGrouping(column), subtotal: true }
  return { ...def, [shelf]: insert(def[shelf], field) }
}

function addMeasure(def: PivotDef, measure: Measure): PivotDef {
  return { ...def, values: [...def.values, { column: measure.name, aggregate: 'sum', showAs: 'none', measure: measure.id }] }
}

export function PivotPanel({ controller, pivotId }: { controller: DataController; pivotId: string }) {
  const { pivots } = controller
  const def = pivots.get(pivotId)
  const [open, setOpen] = useState<string | null>(null)
  const [over, setOver] = useState<Shelf | null>(null)
  const [name, setName] = useState(def?.name ?? '')
  useEffect(() => setName(def?.name ?? ''), [def?.name])

  const update = useCallback((change: (current: PivotDef) => PivotDef) => void pivots.update(pivotId, change), [pivots, pivotId])

  if (!def) {
    return (
      <div className="sd-panel">
        <p className="sd-note">This pivot table no longer exists.</p>
        <button type="button" className="sd-button" onClick={() => controller.openPanel({ kind: 'tables' })}>Back to data</button>
      </div>
    )
  }
  const fields = pivots.fields(def)
  const column = (columnName: string) => fields.find((field) => field.name === columnName)
  const problem = pivots.problem(pivotId)
  const used = new Set([...def.rows, ...def.columns, ...def.values.filter((value) => !value.measure && !value.calculated), ...def.filters].map((field) => field.column))
  const usedCalculated = new Set(def.values.filter((value) => value.calculated).map((value) => value.column))
  const calculatedFields = def.calculatedFields ?? []
  const calculatedItems = def.calculatedItems ?? []
  const dialog = pivots.dialogState()
  // With related tables the field list is grouped by table; measures can be used as values.
  const groups = pivots.fieldGroups(def)
  const measures = def.source.kind === 'table' ? controller.model.measures() : []
  const usedMeasures = new Set(def.values.map((value) => value.measure).filter(Boolean))

  const clickField = (field: Column) => update((current) => addTo(current, field.kind === 'number' ? 'values' : 'rows', field))

  const onDrop = (event: DragEvent, shelf: Shelf) => {
    event.preventDefault()
    setOver(null)
    let payload: DragPayload
    try {
      payload = JSON.parse(event.dataTransfer.getData(DRAG_TYPE)) as DragPayload
    } catch {
      return
    }
    if (payload.measure) {
      const measure = measures.find((candidate) => candidate.id === payload.measure)
      if (shelf !== 'values' || !measure || payload.from !== 'fields') return
      update((current) => addMeasure(current, measure))
      return
    }
    const field = column(payload.column)
    if (!field) return
    update((current) => {
      if (payload.from === shelf) return current
      // Moving between Rows and Columns keeps the field's settings.
      if (payload.from !== 'fields' && payload.from !== 'values' && payload.from !== 'filters' && (shelf === 'rows' || shelf === 'columns')) {
        const moved = current[payload.from][payload.index]
        return { ...current, [payload.from]: current[payload.from].filter((_, i) => i !== payload.index), [shelf]: [...current[shelf], moved] }
      }
      const removed = payload.from === 'fields' ? current : removeFrom(current, payload.from, payload.index)
      return addTo(removed, shelf, field)
    })
  }
  const dragStart = (event: DragEvent, payload: DragPayload) => {
    event.dataTransfer.setData(DRAG_TYPE, JSON.stringify(payload))
    event.dataTransfer.effectAllowed = 'move'
  }
  const move = (shelf: Shelf, index: number, delta: number) => update((current) => {
    const list = [...(current[shelf] as unknown[])]
    const to = index + delta
    if (to < 0 || to >= list.length) return current
    if (shelf === 'values') return current
    ;[list[index], list[to]] = [list[to], list[index]]
    return { ...current, [shelf]: list }
  })
  const setOption = <K extends keyof PivotOptions>(key: K, value: PivotOptions[K]) => update((current) => ({ ...current, options: { ...current.options, [key]: value } }))

  // Keys pressed in the panel stay in the panel; undo and redo outside a text box act on the workbook.
  const onKeyDown = (event: KeyboardEvent) => {
    event.stopPropagation()
    const target = event.target as HTMLElement
    const typing = target.tagName === 'TEXTAREA' || (target instanceof HTMLInputElement && ['text', 'number', 'date', 'search'].includes(target.type))
    if (typing || !(event.metaKey || event.ctrlKey) || event.altKey) return
    const key = event.key.toLowerCase()
    if (key === 'z' || key === 'y') {
      event.preventDefault()
      if (key === 'y' || event.shiftKey) controller.redo()
      else controller.undo()
    }
  }

  const chip = (shelf: Shelf, index: number, columnName: string, label: string) => {
    const id = `${shelf}:${index}`
    const expanded = open === id
    return (
      <li key={id} className={`sd-shelfchip${expanded ? ' is-open' : ''}`} draggable onDragStart={(event) => dragStart(event, { column: columnName, from: shelf, index })}>
        <div className="sd-shelfchip__head">
          <button type="button" className="sd-shelfchip__label" aria-expanded={expanded} onClick={() => setOpen(expanded ? null : id)} title="Settings">
            {shelf === 'values' && def.values[index]?.calculated
              ? <span className="sd-type sd-type--fx" title="Calculated field">fx</span>
              : shelf === 'values' && def.values[index]?.measure ? <span className="sd-type sd-type--measure" aria-hidden="true">Σ</span> : <span className="sd-type">{kindGlyph(column(columnName))}</span>}
            {label}<span aria-hidden> ▾</span>
          </button>
          {shelf !== 'values' && shelf !== 'filters' && (
            <>
              <button type="button" className="sd-icon" aria-label="Move up" onClick={() => move(shelf, index, -1)}>↑</button>
              <button type="button" className="sd-icon" aria-label="Move down" onClick={() => move(shelf, index, 1)}>↓</button>
            </>
          )}
          <button type="button" className="sd-icon" aria-label={`Remove ${label}`} onClick={() => update((current) => removeFrom(current, shelf, index))}>×</button>
        </div>
        {expanded && shelf === 'values' && <ValueSettings def={def} index={index} column={column(columnName)} update={update} />}
        {expanded && (shelf === 'rows' || shelf === 'columns') && <AxisSettings controller={controller} def={def} shelf={shelf} index={index} column={column(columnName)} update={update} />}
        {expanded && shelf === 'filters' && column(columnName) && (
          <FilterSettings controller={controller} def={def} index={index} column={column(columnName)!} update={update} />
        )}
      </li>
    )
  }

  return (
    <div className="sd-panel sd-pivot" onKeyDown={onKeyDown}>
      <div className="sd-row">
        <button type="button" className="sd-link" onClick={() => controller.openPanel({ kind: 'tables' })}>‹ Data</button>
        <input
          className="sd-card__name"
          aria-label="Pivot table name"
          value={name}
          onChange={(event) => setName(event.target.value)}
          onBlur={() => name.trim() && name !== def.name && update((current) => ({ ...current, name: name.trim() }))}
          onKeyDown={(event) => event.key === 'Enter' && (event.target as HTMLInputElement).blur()}
        />
      </div>
      <p className="sd-note">Source: {pivots.sourceLabel(def)}{pivots.isBusy(pivotId) ? ' · working…' : ''}</p>
      <section className="sd-analyze" aria-label="PivotTable Analyze" data-testid="pivot-analyze">
        <button type="button" className="sd-button" onClick={() => pivots.openDialog({ kind: 'field', pivotId })}>Calculated Field…</button>
        <button type="button" className="sd-button" onClick={() => pivots.openDialog({ kind: 'item', pivotId })}>Calculated Item…</button>
        <button type="button" className="sd-button" onClick={() => void pivots.refresh(pivotId, { announce: true })}>Refresh</button>
        <button type="button" className="sd-button" onClick={() => void pivots.refreshAll()}>Refresh All</button>
        <label className="sd-check" title="Redraw this pivot by itself, half a second after its source cells or data tables change">
          <input type="checkbox" checked={def.refreshOnChange !== false} onChange={(event) => void pivots.setRefreshOnChange(pivotId, event.target.checked)} />
          Refresh when data changes
        </label>
      </section>
      <div className="sd-panel__actions">
        <button type="button" className="sd-button" onClick={() => void pivots.insertChart(pivotId)}>Insert chart</button>
        <button type="button" className="sd-button sd-button--danger" onClick={() => void pivots.remove(pivotId)}>Delete</button>
      </div>
      {problem && <p className="sd-note sd-note--error" role="alert" data-testid="pivot-problem">{problem}</p>}
      {pivots.isStale(pivotId) && <p className="sd-note sd-note--warn">The source data has changed. Refresh to update this pivot.</p>}
      {pivots.notesOf(pivotId).map((note) => <p key={note} className="sd-note sd-note--warn">{note}</p>)}

      <h3>Fields</h3>
      {fields.length === 0 && <p className="sd-note">The source has no columns to use.</p>}
      {(groups ?? [null]).map((group) => {
        const list = group ? (group.problem ? [] : group.fields.map((field) => ({ ...field.column, name: field.field }))) : fields
        return (
          <div key={group?.table.id ?? 'fields'} className="sd-fieldgroup" data-table={group?.table.name}>
            {group && <h4 className="sd-fieldgroup__title">{group.table.name}{group.isBase ? '' : ' (related)'}</h4>}
            {group?.problem && <p className="sd-note sd-note--warn">{group.problem}</p>}
      <ul className="sd-fields">
        {list.map((field, i) => (
          <li key={field.name}>
            <button
              type="button"
              className={`sd-field${used.has(field.name) ? ' is-used' : ''}`}
              draggable
              onDragStart={(event) => dragStart(event, { column: field.name, from: 'fields', index: i })}
              onClick={() => clickField(field)}
              title={`${field.name} (${field.type}). Click to add, or drag to a shelf.`}
            >
              <span className="sd-type">{kindGlyph(field)}</span>{group && !group.isBase ? field.name.slice(group.table.name.length + 1, -1).replace(/]]/g, ']') : field.name}
            </button>
            <span className="sd-field__add">
              {SHELVES.map(([shelf, label]) => (
                <button key={shelf} type="button" className="sd-icon" title={`Add to ${label}`} aria-label={`Add ${field.name} to ${label}`} onClick={() => update((current) => addTo(current, shelf, field))}>
                  {label[0]}
                </button>
              ))}
            </span>
          </li>
        ))}
      </ul>
          </div>
        )
      })}
      {calculatedFields.length > 0 && (
        <div className="sd-fieldgroup" data-testid="pivot-calculated-fields">
          <h4 className="sd-fieldgroup__title">Calculated fields</h4>
          <ul className="sd-fields">
            {calculatedFields.map((field) => (
              <li key={field.name}>
                <button
                  type="button"
                  className={`sd-field${usedCalculated.has(field.name) ? ' is-used' : ''}`}
                  onClick={() => update((current) => (current.values.some((value) => value.calculated && value.column === field.name) ? current : { ...current, values: [...current.values, { column: field.name, aggregate: 'sum', showAs: 'none', calculated: true }] }))}
                  title={`${field.name} ${field.formula}. Click to add to Values.`}
                >
                  <span className="sd-type sd-type--fx" aria-label="Calculated field">fx</span>{field.name}
                </button>
                <span className="sd-field__add">
                  <button type="button" className="sd-icon" aria-label={`Edit calculated field ${field.name}`} title="Edit" onClick={() => pivots.openDialog({ kind: 'field', pivotId, edit: field.name })}>✎</button>
                  <button type="button" className="sd-icon" aria-label={`Delete calculated field ${field.name}`} title="Delete" onClick={() => void pivots.removeCalculatedField(pivotId, field.name)}>×</button>
                </span>
              </li>
            ))}
          </ul>
        </div>
      )}
      {calculatedItems.length > 0 && (
        <div className="sd-fieldgroup" data-testid="pivot-calculated-items">
          <h4 className="sd-fieldgroup__title">Calculated items</h4>
          <ul className="sd-calcitems">
            {calculatedItems.map((item) => (
              <li key={JSON.stringify([item.field, item.name])}>
                <span className="sd-type sd-type--fx" aria-hidden>fx</span>
                <code title={`${item.field}: ${item.name} ${item.formula}`}>{item.field}: {item.name} {item.formula}</code>
                <button type="button" className="sd-icon" aria-label={`Edit calculated item ${item.name}`} title="Edit" onClick={() => pivots.openDialog({ kind: 'item', pivotId, edit: item.name, field: item.field })}>✎</button>
                <button type="button" className="sd-icon" aria-label={`Delete calculated item ${item.name}`} title="Delete" onClick={() => void pivots.removeCalculatedItem(pivotId, item.field, item.name)}>×</button>
              </li>
            ))}
          </ul>
          <p className="sd-note sd-note--warn">{CALCULATED_ITEM_TOTALS_WARNING}</p>
        </div>
      )}
      {measures.length > 0 && (
        <div className="sd-fieldgroup" data-testid="pivot-measures">
          <h4 className="sd-fieldgroup__title">Measures</h4>
          <ul className="sd-fields">
            {measures.map((measure, i) => (
              <li key={measure.id}>
                <button
                  type="button"
                  className={`sd-field${usedMeasures.has(measure.id) ? ' is-used' : ''}`}
                  draggable
                  onDragStart={(event) => dragStart(event, { column: measure.name, from: 'fields', index: i, measure: measure.id })}
                  onClick={() => update((current) => addMeasure(current, measure))}
                  title={`${measure.name} := ${measure.expression}. Click to add to Values.`}
                  aria-label={`Measure ${measure.name}: add to Values`}
                >
                  <span className="sd-type sd-type--measure" aria-hidden="true">Σ</span>{measure.name}
                </button>
              </li>
            ))}
          </ul>
        </div>
      )}

      <div className="sd-shelves">
        {SHELVES.map(([shelf, label]) => (
          <section
            key={shelf}
            className={`sd-shelf${over === shelf ? ' is-over' : ''}`}
            data-shelf={shelf}
            onDragOver={(event) => {
              if (!event.dataTransfer.types.includes(DRAG_TYPE)) return
              event.preventDefault()
              setOver(shelf)
            }}
            onDragLeave={() => setOver((current) => (current === shelf ? null : current))}
            onDrop={(event) => onDrop(event, shelf)}
          >
            <h4>{label}</h4>
            <ul>
              {shelf === 'values' && def.values.map((value, i) => chip('values', i, value.column, valueLabel(value)))}
              {shelf === 'filters' && def.filters.map((filter, i) => chip('filters', i, filter.column, filter.column))}
              {(shelf === 'rows' || shelf === 'columns') && def[shelf].map((field, i) => chip(shelf, i, field.column, field.column))}
            </ul>
            {(def[shelf] as unknown[]).length === 0 && <p className="sd-shelf__hint">Drop fields here</p>}
          </section>
        ))}
      </div>

      <h3>Layout</h3>
      <div className="sd-options">
        <label>Rows as
          <select className="sd-input" value={def.options.layout} onChange={(event) => setOption('layout', event.target.value as PivotOptions['layout'])}>
            <option value="compact">Compact (one column)</option>
            <option value="tabular">Tabular (a column per field)</option>
          </select>
        </label>
        <label className="sd-check"><input type="checkbox" checked={def.options.repeatLabels} disabled={def.options.layout !== 'tabular'} onChange={(event) => setOption('repeatLabels', event.target.checked)} />Repeat item labels</label>
        <label className="sd-check"><input type="checkbox" checked={def.options.totalRow} onChange={(event) => setOption('totalRow', event.target.checked)} />Grand total row</label>
        <label className="sd-check"><input type="checkbox" checked={def.options.totalColumn} onChange={(event) => setOption('totalColumn', event.target.checked)} />Grand total column</label>
        <label>Empty cells show
          <DeferredInput value={def.options.emptyText} placeholder="(blank)" onCommit={(text) => setOption('emptyText', text)} />
        </label>
      </div>
      {dialog?.pivotId === pivotId && <CalcDialog key={`${dialog.kind}:${dialog.edit ?? ''}`} controller={controller} def={def} dialog={dialog} />}
    </div>
  )
}

/** A text box that commits on blur or Enter, so a pivot is not recomputed on every keystroke. */
function DeferredInput({ value, onCommit, placeholder, type = 'text' }: { value: string; onCommit(value: string): void; placeholder?: string; type?: string }) {
  const [text, setText] = useState(value)
  useEffect(() => setText(value), [value])
  return (
    <input
      className="sd-input"
      type={type}
      value={text}
      aria-label={placeholder}
      placeholder={placeholder}
      onChange={(event) => setText(event.target.value)}
      onBlur={() => text !== value && onCommit(text)}
      onKeyDown={(event) => event.key === 'Enter' && (event.target as HTMLInputElement).blur()}
    />
  )
}

interface SettingsProps {
  def: PivotDef
  index: number
  column: Column | undefined
  update(change: (current: PivotDef) => PivotDef): void
}

function ValueSettings({ def, index, column, update }: SettingsProps) {
  const value = def.values[index]
  const set = (change: Partial<ValueField>) => update((current) => ({ ...current, values: current.values.map((entry, i) => (i === index ? { ...entry, ...change } : entry)) }))
  const custom = !FORMATS.some(([pattern]) => pattern === (value.format ?? ''))
  return (
    <div className="sd-settings">
      {value.calculated ? <p className="sd-note">Calculated field {def.calculatedFields?.find((field) => field.name === value.column)?.formula ?? ''}; computed on the sums of the fields it names.</p> : value.measure ? <p className="sd-note">A measure; edit its formula in Data › Relationships › Measures.</p> : (
        <label>Summarise by
          <select className="sd-input" value={value.aggregate} onChange={(event) => set({ aggregate: event.target.value as Aggregate })}>
            {aggregatesFor(column).map((aggregate) => <option key={aggregate} value={aggregate}>{AGGREGATE_LABELS[aggregate]}</option>)}
          </select>
        </label>
      )}
      <label>Show values as
        <select className="sd-input" value={value.showAs ?? 'none'} onChange={(event) => set({ showAs: event.target.value as ShowAs })}>
          {SHOW_AS.map((showAs) => <option key={showAs} value={showAs}>{SHOW_AS_LABELS[showAs]}</option>)}
        </select>
      </label>
      <label>Number format
        <select className="sd-input" value={custom ? 'custom' : value.format ?? ''} onChange={(event) => set({ format: event.target.value === 'custom' ? value.format || '0.0' : event.target.value || undefined })}>
          {FORMATS.map(([pattern, sample]) => <option key={pattern} value={pattern}>{sample}</option>)}
          <option value="custom">Custom…</option>
        </select>
      </label>
      {custom && <label>Pattern<DeferredInput value={value.format ?? ''} onCommit={(format) => set({ format: format || undefined })} /></label>}
      <label>Heading<DeferredInput value={value.label ?? ''} placeholder={valueLabel({ ...value, label: undefined })} onCommit={(label) => set({ label: label || undefined })} /></label>
    </div>
  )
}

function AxisSettings({ controller, def, shelf, index, column, update }: SettingsProps & { controller: DataController; shelf: 'rows' | 'columns' }) {
  const field = def[shelf][index]
  const set = (change: Partial<AxisField>) => update((current) => ({ ...current, [shelf]: current[shelf].map((entry, i) => (i === index ? { ...entry, ...change } : entry)) }))
  const isDate = column?.kind === 'date' || column?.kind === 'datetime'
  const isNumber = column?.kind === 'number'
  const setGroup = (group: Grouping | undefined) => set({ group })
  return (
    <div className="sd-settings">
      {isDate && (
        <label>Group by
          <select className="sd-input" value={field.group?.kind === 'date' ? field.group.by : 'day'} onChange={(event) => setGroup({ kind: 'date', by: event.target.value as DateGrouping })}>
            {DATE_GROUPS.map(([by, label]) => <option key={by} value={by}>{label}</option>)}
          </select>
        </label>
      )}
      {isNumber && (
        <label>Bin size (empty for each value)
          <DeferredInput
            type="number"
            value={field.group?.kind === 'bin' ? String(field.group.size) : ''}
            onCommit={(text) => setGroup(Number(text) > 0 ? { kind: 'bin', size: Number(text) } : undefined)}
          />
        </label>
      )}
      <label>Sort by
        <select
          className="sd-input"
          value={field.sortBy ? String(field.sortBy.value) : 'label'}
          onChange={(event) => set({ sortBy: event.target.value === 'label' ? undefined : { value: Number(event.target.value) } })}
        >
          <option value="label">Label</option>
          {def.values.map((value, i) => <option key={i} value={i}>{valueLabel(value)}</option>)}
        </select>
      </label>
      <label>Order
        <select className="sd-input" value={field.descending ? 'desc' : 'asc'} onChange={(event) => set({ descending: event.target.value === 'desc' })}>
          <option value="asc">Ascending</option>
          <option value="desc">Descending</option>
        </select>
      </label>
      <label className="sd-check"><input type="checkbox" checked={!!field.subtotal} onChange={(event) => set({ subtotal: event.target.checked })} />Subtotals</label>
      <label className="sd-check">
        <input
          type="checkbox"
          checked={!!field.top}
          disabled={def.values.length === 0}
          onChange={(event) => set({ top: event.target.checked ? { count: 10, value: 0 } : undefined })}
        />
        Only the top or bottom items
      </label>
      {field.top && (
        <div className="sd-filter__row">
          <select className="sd-input" aria-label="Top or bottom" value={field.top.bottom ? 'bottom' : 'top'} onChange={(event) => set({ top: { ...field.top!, bottom: event.target.value === 'bottom' } })}>
            <option value="top">Top</option>
            <option value="bottom">Bottom</option>
          </select>
          <DeferredInput type="number" value={String(field.top.count)} onCommit={(text) => Number(text) >= 1 && set({ top: { ...field.top!, count: Math.floor(Number(text)) } })} />
          <select className="sd-input" aria-label="By value" value={field.top.value} onChange={(event) => set({ top: { ...field.top!, value: Number(event.target.value) } })}>
            {def.values.map((value, i) => <option key={i} value={i}>{valueLabel(value)}</option>)}
          </select>
        </div>
      )}
      <div className="sd-filter__row">
        <button type="button" className="sd-button" onClick={() => controller.pivots.addSlicer(def.id, field.column, 'list')}>Add slicer</button>
        {isDate && <button type="button" className="sd-button" onClick={() => controller.pivots.addSlicer(def.id, field.column, 'timeline')}>Add timeline</button>}
      </div>
    </div>
  )
}

function FilterSettings({ controller, def, index, column, update }: { controller: DataController; def: PivotDef; index: number; column: Column; update: SettingsProps['update'] }) {
  const filter = def.filters[index]
  const loadDistinct = useCallback(() => controller.pivots.fieldItems(def.id, column.name), [controller, def.id, column.name])
  // A filter that excludes nothing is how "on the shelf, not filtering yet" is stored.
  const active = filter.op === 'notIn' && filter.values.length === 0 ? null : filter
  return (
    <div className="sd-settings">
      <FilterEditor
        column={column}
        filter={active}
        loadDistinct={loadDistinct}
        onChange={(next) => update((current) => ({
          ...current,
          filters: current.filters.map((entry, i) => (i === index ? next ?? { column: column.name, op: 'notIn', values: [] } : entry)),
        }))}
      />
      <div className="sd-filter__row">
        <button type="button" className="sd-button" onClick={() => controller.pivots.addSlicer(def.id, column.name, 'list')}>Add slicer</button>
        {(column.kind === 'date' || column.kind === 'datetime') && <button type="button" className="sd-button" onClick={() => controller.pivots.addSlicer(def.id, column.name, 'timeline')}>Add timeline</button>}
      </div>
    </div>
  )
}
