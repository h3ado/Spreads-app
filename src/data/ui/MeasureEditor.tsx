/**
 * Data model window › Measures and › Date tables.
 *
 * Measures are listed per table (New / Edit / Delete). The editor highlights the
 * formula as it is typed, suggests tables, columns, measures and functions
 * (arrows + Enter/Tab, Esc closes the list), checks the formula on every change
 * (the message says where, and the place is underlined), and shows the measure's
 * value over the whole model. Formats: General, Number, Percent, Currency with
 * decimals. Saving is one undo step ("New measure …", "Edit measure …").
 */
import { type KeyboardEvent, useEffect, useId, useMemo, useRef, useState, useSyncExternalStore } from 'react'
import type { DataController } from '../controller'
import type { ModelResult } from '../model/manager'
import { applySuggestion, type Catalog, formatPattern, type FormatKind, formatValue, highlight, parseFormat, suggest, type Suggestions } from '../model/dax/editor'
import { DAX_FUNCTIONS } from '../model/dax/functions'
import { parseDefinition } from '../model/dax/parser'
import type { Measure } from '../model/types'

function useVersion(controller: DataController): void {
  useSyncExternalStore(controller.subscribe, controller.getVersion)
}

const FORMAT_KINDS: Array<[FormatKind, string]> = [['general', 'General'], ['number', 'Number'], ['percent', 'Percent'], ['currency', 'Currency']]

const EXAMPLES = [
  'Total Sales := SUM(Sales[Amount])',
  'Sales West := CALCULATE([Total Sales], Region[Name] = "West")',
  "Sales YTD := TOTALYTD([Total Sales], 'Date'[Date])",
  "Sales LY := CALCULATE([Total Sales], SAMEPERIODLASTYEAR('Date'[Date]))",
  'Growth % := DIVIDE([Total Sales] - [Sales LY], [Sales LY])',
]

// ------------------------------------------------------------ formula box

interface FormulaBoxProps {
  value: string
  onChange(value: string): void
  catalog: Catalog
  error: { message: string; at: number; end: number } | null
  describedBy?: string
  label: string
}

/** A textarea over a highlighted copy of its text, with a suggestion list under it. */
export function FormulaBox({ value, onChange, catalog, error, describedBy, label }: FormulaBoxProps) {
  const area = useRef<HTMLTextAreaElement | null>(null)
  const layer = useRef<HTMLPreElement | null>(null)
  const [suggestions, setSuggestions] = useState<Suggestions | null>(null)
  const [active, setActive] = useState(0)
  const listId = useId()
  const runs = useMemo(() => highlight(value, catalog), [value, catalog])

  const refresh = (text: string, caret: number) => {
    const next = suggest(text, caret, catalog)
    setSuggestions(next)
    setActive(0)
  }
  const accept = (index: number) => {
    const element = area.current
    if (!suggestions || !element) return
    const item = suggestions.items[index]
    if (!item) return
    const { text, caret } = applySuggestion(value, suggestions, item)
    onChange(text)
    setSuggestions(null)
    requestAnimationFrame(() => {
      element.focus()
      element.setSelectionRange(caret, caret)
    })
  }
  const onKeyDown = (event: KeyboardEvent<HTMLTextAreaElement>) => {
    if (!suggestions?.items.length) {
      if (event.key === ' ' && event.ctrlKey) {
        event.preventDefault()
        refresh(value, event.currentTarget.selectionStart)
      }
      return
    }
    if (event.key === 'ArrowDown' || event.key === 'ArrowUp') {
      event.preventDefault()
      const n = suggestions.items.length
      setActive((current) => (current + (event.key === 'ArrowDown' ? 1 : n - 1)) % n)
    } else if (event.key === 'Enter' || event.key === 'Tab') {
      event.preventDefault()
      accept(active)
    } else if (event.key === 'Escape') {
      // Closes the list, not the window.
      event.preventDefault()
      event.stopPropagation()
      setSuggestions(null)
    }
  }
  const sync = () => {
    if (layer.current && area.current) {
      layer.current.scrollTop = area.current.scrollTop
      layer.current.scrollLeft = area.current.scrollLeft
    }
  }
  const lines = Math.min(12, Math.max(3, value.split('\n').length + 1))
  const errorAt = error && error.at >= 0 ? error : null

  return (
    <div className="sd-dax">
      <div className="sd-dax__box">
        <pre ref={layer} className="sd-dax__layer" aria-hidden="true">
          {runs.map((run, i) => {
            const wrong = errorAt && run.at < Math.max(errorAt.end, errorAt.at + 1) && run.at + run.text.length > errorAt.at
            return <span key={i} className={`sd-dax__t sd-dax__t--${run.kind}${wrong ? ' is-wrong' : ''}`}>{run.text}</span>
          })}
          {errorAt && errorAt.at >= value.length ? <span className="sd-dax__t is-wrong"> </span> : null}
          {'\n'}
        </pre>
        <textarea
          ref={area}
          className="sd-dax__input"
          aria-label={label}
          aria-invalid={error ? true : undefined}
          aria-describedby={describedBy}
          aria-autocomplete="list"
          aria-controls={suggestions?.items.length ? listId : undefined}
          aria-activedescendant={suggestions?.items.length ? `${listId}-${active}` : undefined}
          spellCheck={false}
          autoCapitalize="off"
          autoCorrect="off"
          rows={lines}
          value={value}
          placeholder="SUM(Sales[Amount])"
          onChange={(event) => {
            onChange(event.target.value)
            refresh(event.target.value, event.target.selectionStart)
          }}
          onKeyDown={onKeyDown}
          onScroll={sync}
          onBlur={() => setTimeout(() => setSuggestions(null), 150)}
          onClick={() => setSuggestions(null)}
        />
      </div>
      {suggestions?.items.length ? (
        <ul id={listId} className="sd-dax__list" role="listbox" aria-label="Suggestions">
          {suggestions.items.map((item, i) => (
            <li
              key={`${item.kind}:${item.label}`}
              id={`${listId}-${i}`}
              role="option"
              aria-selected={i === active}
              className={`sd-dax__option${i === active ? ' is-active' : ''}`}
              onMouseDown={(event) => {
                event.preventDefault()
                accept(i)
              }}
            >
              <span className={`sd-dax__kind sd-dax__kind--${item.kind}`} aria-hidden="true">{item.kind === 'function' ? 'ƒ' : item.kind === 'measure' ? 'Σ' : item.kind === 'table' ? '▦' : '▤'}</span>
              <span className="sd-dax__label">{item.label}</span>
              <span className="sd-dax__detail">{item.detail}</span>
            </li>
          ))}
        </ul>
      ) : null}
    </div>
  )
}

// ---------------------------------------------------------------- editor

interface Draft {
  tableId: string
  name: string
  expression: string
  formatKind: FormatKind
  decimals: number
}

function MeasureForm({ controller, measure, tableId, onDone }: { controller: DataController; measure?: Measure; tableId?: string; onDone(): void }) {
  const { model } = controller
  const tables = model.tables()
  const initialFormat = parseFormat(measure?.format)
  const [draft, setDraft] = useState<Draft>({
    tableId: measure?.tableId ?? tableId ?? tables[0]?.id ?? '',
    name: measure?.name ?? '',
    expression: measure?.expression ?? '',
    formatKind: initialFormat.kind,
    decimals: initialFormat.decimals,
  })
  const [result, setResult] = useState<ModelResult | null>(null)
  const [preview, setPreview] = useState<{ value: number | null } | { error: string } | null>(null)
  const errorId = useId()
  const format = formatPattern(draft.formatKind, draft.decimals) || undefined
  const input = useMemo((): Omit<Measure, 'id'> => ({ tableId: draft.tableId, name: draft.name, expression: draft.expression, format, language: 'dax' }), [draft.tableId, draft.name, draft.expression, format])
  const diagnostic = useMemo(() => (draft.expression.trim() || draft.name.trim() ? model.measureDiagnostic(input, measure?.id) : null), [model, input, measure?.id, draft.expression, draft.name])
  const home = tables.find((table) => table.id === draft.tableId)
  const catalog = useMemo((): Catalog => ({
    tables: tables.map((table) => ({ name: table.name, columns: table.columns.map((column) => column.name) })),
    measures: model.measures().filter((m) => m.id !== measure?.id).map((m) => m.name),
    home: home?.name,
  }), [tables, model, measure?.id, home?.name])

  // The value over the whole model, a moment after typing stops.
  useEffect(() => {
    if (!draft.expression.trim() || (diagnostic && diagnostic.at >= 0)) {
      setPreview(null)
      return
    }
    let live = true
    const timer = setTimeout(() => {
      void model.previewMeasure({ ...input, name: input.name || 'Preview' }, measure?.id).then((outcome) => {
        if (live) setPreview(outcome)
      })
    }, 300)
    return () => {
      live = false
      clearTimeout(timer)
    }
  }, [model, input, measure?.id, diagnostic, draft.expression])

  const setExpression = (text: string) => {
    // "Name := formula" typed in one go fills the name.
    try {
      const definition = parseDefinition(text)
      if (definition.name && (!draft.name.trim() || draft.name === definition.name)) {
        setDraft({ ...draft, name: definition.name, expression: definition.expression.replace(/^\s+/, '') })
        return
      }
    } catch {
      // Not a definition; keep the text as typed.
    }
    setDraft({ ...draft, expression: text })
  }
  const save = () => {
    const outcome = measure ? model.updateMeasure(measure.id, { ...input, format: format ?? '' }) : model.addMeasure(input)
    setResult(outcome)
    if (outcome.ok) onDone()
  }
  const position = diagnostic && diagnostic.at >= 0 ? ` (at character ${diagnostic.at + 1})` : ''
  const problem = diagnostic && (draft.expression.trim() || diagnostic.at < 0) ? `${diagnostic.message}${position}` : null

  return (
    <div className="sd-model__form sd-model__form--stack sd-measure-editor" data-testid="measure-form" role="group" aria-label={measure ? `Edit measure ${measure.name}` : 'New measure'}>
      <div className="sd-model__form">
        <label>Table
          <select className="sd-input" aria-label="Measure table" value={draft.tableId} onChange={(event) => setDraft({ ...draft, tableId: event.target.value })}>
            {tables.map((table) => <option key={table.id} value={table.id}>{table.name}</option>)}
          </select>
        </label>
        <label>Name<input className="sd-input" aria-label="Measure name" value={draft.name} onChange={(event) => setDraft({ ...draft, name: event.target.value })} placeholder="Total Sales" /></label>
        <label>Format
          <select className="sd-input" aria-label="Measure format" value={draft.formatKind} onChange={(event) => setDraft({ ...draft, formatKind: event.target.value as FormatKind })}>
            {FORMAT_KINDS.map(([kind, label]) => <option key={kind} value={kind}>{label}</option>)}
          </select>
        </label>
        {draft.formatKind !== 'general' && (
          <label>Decimals
            <input className="sd-input sd-input--narrow" type="number" min={0} max={10} aria-label="Decimal places" value={draft.decimals} onChange={(event) => setDraft({ ...draft, decimals: Math.max(0, Math.min(10, Number(event.target.value) || 0)) })} />
          </label>
        )}
      </div>
      <div className="sd-dax__field">
        <span className="sd-dax__caption" aria-hidden="true">Formula</span>
        <FormulaBox value={draft.expression} onChange={setExpression} catalog={catalog} error={diagnostic && draft.expression.trim() ? diagnostic : null} describedBy={problem ? errorId : undefined} label="Measure formula" />
      </div>
      {problem
        ? <p id={errorId} className="sd-note sd-note--error" role="alert" data-testid="measure-problem">{problem}</p>
        : draft.expression.trim()
          ? (
            <p className="sd-note sd-dax__preview" data-testid="measure-preview" aria-live="polite">
              Value over the whole model: <strong>{preview === null ? '…' : 'error' in preview ? preview.error : formatValue(preview.value, format)}</strong>
            </p>
          )
          : null}
      {result && !result.ok ? result.errors.map((text) => <p key={text} className="sd-note sd-note--error">{text}</p>) : null}
      <div className="sd-row">
        <button type="button" className="sd-button sd-button--primary" disabled={!!diagnostic || !draft.name.trim() || !draft.expression.trim()} onClick={save}>{measure ? 'Save measure' : 'Add measure'}</button>
        <button type="button" className="sd-button" onClick={onDone}>Cancel</button>
      </div>
    </div>
  )
}

export function MeasuresView({ controller }: { controller: DataController }) {
  useVersion(controller)
  const { model } = controller
  const tables = model.tables()
  const measures = model.measures()
  const unitId = controller.activeUnitId()
  const [editing, setEditing] = useState<{ id?: string; tableId?: string } | null>(null)
  const [confirm, setConfirm] = useState<string | null>(null)
  useEffect(() => setEditing(null), [unitId])
  const byTable = tables.map((table) => ({ table, measures: measures.filter((measure) => measure.tableId === table.id) }))
  const orphans = measures.filter((measure) => !tables.some((table) => table.id === measure.tableId))

  const item = (measure: Measure) => (
    <li key={measure.id} className="sd-measure" data-measure={measure.name}>
      {editing?.id === measure.id
        ? <MeasureForm controller={controller} measure={measure} onDone={() => setEditing(null)} />
        : (
          <>
            <div className="sd-row">
              <span className="sd-type sd-type--measure" aria-hidden="true">Σ</span>
              <strong>{measure.name}</strong>
              <span className="sd-note">{measure.format ?? 'General'}{measure.language === 'dax' ? '' : ' · older formula (saved as DAX when edited)'}</span>
            </div>
            <code className="sd-measure__expr">{measure.expression}</code>
            <div className="sd-row">
              <button type="button" className="sd-link" aria-label={`Edit measure ${measure.name}`} onClick={() => setEditing({ id: measure.id })}>Edit</button>
              {confirm === measure.id
                ? (
                  <>
                    <span className="sd-note">Delete "{measure.name}"? Pivots that show it will report it missing. (Undo brings it back.)</span>
                    <button type="button" className="sd-link" onClick={() => { model.removeMeasure(measure.id); setConfirm(null) }}>Delete</button>
                    <button type="button" className="sd-link" onClick={() => setConfirm(null)}>Keep</button>
                  </>
                )
                : <button type="button" className="sd-link" aria-label={`Delete measure ${measure.name}`} onClick={() => setConfirm(measure.id)}>Delete</button>}
            </div>
          </>
        )}
    </li>
  )

  return (
    <div className="sd-model__body sd-measures">
      <div className="sd-row sd-measures__head">
        <h3>Measures</h3>
        <button type="button" className="sd-button sd-button--primary" onClick={() => setEditing({})} disabled={!!editing && !editing.id}>New measure</button>
      </div>
      <p className="sd-note">
        A measure is a DAX formula evaluated for each cell of a pivot, in that cell&apos;s filter context (its rows, columns, filters and slicers).
        Examples: {EXAMPLES.map((example, i) => <code key={i} className="sd-dax__example">{example}</code>)}
      </p>
      {editing && !editing.id && <MeasureForm controller={controller} tableId={editing.tableId} onDone={() => setEditing(null)} />}
      {measures.length === 0 && !editing ? <p className="sd-note">No measures yet.</p> : null}
      {byTable.filter((group) => group.measures.length).map(({ table, measures: list }) => (
        <section key={table.id} className="sd-measures__table" aria-label={`Measures of ${table.name}`}>
          <h4>{table.name}</h4>
          <ul className="sd-list">{list.map(item)}</ul>
        </section>
      ))}
      {orphans.length > 0 && (
        <section className="sd-measures__table" aria-label="Measures of deleted tables">
          <h4>(deleted table)</h4>
          <ul className="sd-list">{orphans.map(item)}</ul>
        </section>
      )}
      <details className="sd-dax__help">
        <summary>Functions</summary>
        <dl>
          {DAX_FUNCTIONS.map((fn) => (
            <div key={fn.name}><dt><code>{fn.signature}</code></dt><dd>{fn.description}</dd></div>
          ))}
        </dl>
      </details>
    </div>
  )
}

// ------------------------------------------------------------ date tables

export function DateTablesView({ controller }: { controller: DataController }) {
  useVersion(controller)
  const { model } = controller
  const tables = model.tables()
  const marks = model.dateTables()
  const dateColumns = (tableId: string) => tables.find((table) => table.id === tableId)?.columns.filter((column) => column.kind === 'date' || column.kind === 'datetime') ?? []
  const withDates = tables.filter((table) => dateColumns(table.id).length > 0)
  const [markTable, setMarkTable] = useState(withDates[0]?.id ?? '')
  const [markColumn, setMarkColumn] = useState('')
  const [sourceTable, setSourceTable] = useState(withDates[0]?.id ?? '')
  const [sourceColumn, setSourceColumn] = useState('')
  const [name, setName] = useState('Calendar')
  const [result, setResult] = useState<ModelResult | null>(null)
  const [busy, setBusy] = useState(false)
  const columnOf = (tableId: string, chosen: string) => (dateColumns(tableId).some((column) => column.name === chosen) ? chosen : dateColumns(tableId)[0]?.name ?? '')
  const run = async (work: () => Promise<ModelResult>) => {
    setBusy(true)
    try {
      setResult(await work())
    } finally {
      setBusy(false)
    }
  }
  const nameOf = (tableId: string) => tables.find((table) => table.id === tableId)?.name ?? '(deleted table)'

  return (
    <div className="sd-model__body">
      <h3>Date tables</h3>
      <p className="sd-note">Time intelligence (TOTALYTD, SAMEPERIODLASTYEAR, DATEADD, PREVIOUSMONTH…) works over a table marked as a date table: one row per day, no gaps, related to your data by its date column.</p>
      {marks.size === 0 ? <p className="sd-note">No table is marked as a date table.</p> : (
        <ul className="sd-list" aria-label="Marked date tables">
          {[...marks].map(([tableId, column]) => (
            <li key={tableId} className="sd-measure" data-date-table={nameOf(tableId)}>
              <div className="sd-row">
                <strong>{nameOf(tableId)}</strong><span className="sd-note">date column {column}</span>
                <button type="button" className="sd-link" onClick={() => model.unmarkDateTable(tableId)}>Unmark</button>
              </div>
            </li>
          ))}
        </ul>
      )}

      <h3>Mark as Date Table</h3>
      {withDates.length === 0 ? <p className="sd-note">No table has a date column.</p> : (
        <div className="sd-model__form" data-testid="mark-date-table">
          <label>Table
            <select className="sd-input" aria-label="Date table to mark" value={markTable} onChange={(event) => setMarkTable(event.target.value)}>
              {withDates.map((table) => <option key={table.id} value={table.id}>{table.name}</option>)}
            </select>
          </label>
          <label>Date column
            <select className="sd-input" aria-label="Date column to mark" value={columnOf(markTable, markColumn)} onChange={(event) => setMarkColumn(event.target.value)}>
              {dateColumns(markTable).map((column) => <option key={column.name} value={column.name}>{column.name}</option>)}
            </select>
          </label>
          <button type="button" className="sd-button" disabled={busy || !markTable} onClick={() => void run(() => model.markDateTable(markTable, columnOf(markTable, markColumn)))}>Mark as Date Table</button>
        </div>
      )}

      <h3>Create Date Table</h3>
      {withDates.length === 0 ? <p className="sd-note">Import a table with a date column first.</p> : (
        <div className="sd-model__form" data-testid="create-date-table">
          <label>From table
            <select className="sd-input" aria-label="Table with dates" value={sourceTable} onChange={(event) => setSourceTable(event.target.value)}>
              {withDates.map((table) => <option key={table.id} value={table.id}>{table.name}</option>)}
            </select>
          </label>
          <label>Date column
            <select className="sd-input" aria-label="Dates to cover" value={columnOf(sourceTable, sourceColumn)} onChange={(event) => setSourceColumn(event.target.value)}>
              {dateColumns(sourceTable).map((column) => <option key={column.name} value={column.name}>{column.name}</option>)}
            </select>
          </label>
          <label>New table name<input className="sd-input" aria-label="New date table name" value={name} onChange={(event) => setName(event.target.value)} /></label>
          <button type="button" className="sd-button sd-button--primary" disabled={busy || !sourceTable || !name.trim()} onClick={() => void run(() => model.createDateTable(sourceTable, columnOf(sourceTable, sourceColumn), name.trim()))}>Create Date Table</button>
        </div>
      )}
      <p className="sd-note">The new table has every day of the whole years the column spans, with Year, Quarter, Month, MonthName and Day columns; it is marked as a date table and related to the column.</p>
      {result && (
        <>
          {result.errors.map((text) => <p key={text} className="sd-note sd-note--error" role="alert">{text}</p>)}
          {result.warnings.map((text) => <p key={text} className="sd-note sd-note--warn">{text}</p>)}
          {result.ok && <p className="sd-note sd-note--ok" role="status">Done.</p>}
        </>
      )}
    </div>
  )
}
