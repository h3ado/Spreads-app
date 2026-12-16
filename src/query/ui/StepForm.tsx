/**
 * The settings form of each step type, shown over the Query Editor when a step is
 * added from the toolbar or a column menu, or when a step's settings are edited.
 */
import { useEffect, useMemo, useState } from 'react'
import type { Column } from '../../data/model'
import type { MergeReport } from '../compile'
import { compileExpression, FUNCTION_NAMES } from '../expr'
import {
  FUZZY_METHOD_LABELS, type FuzzyMethod,
  AGGREGATE_LABELS, AGGREGATES, type Aggregate, DEFAULT_LOCALE, FILTER_OP_LABELS, FILTER_OPS, type FilterCondition, type FilterGroup, JOIN_KINDS, JOIN_LABELS,
  EXTRACT_MODE_LABELS, EXTRACT_MODES, type ExtractMode, type Query, type Scalar, STEP_LABELS, type StepBody, type StepType, TARGET_TYPE_LABELS, TARGET_TYPES, TEXT_TRANSFORM_LABELS, TEXT_TRANSFORMS,
} from '../model'

export interface CombineTarget {
  ref: string
  name: string
  group: string
}

export interface StepFormProps {
  type: StepType
  initial?: Partial<StepBody>
  editing: boolean
  /** Columns the step may use. */
  columns: Column[]
  /** Columns selected in the preview. */
  selected: string[]
  /** What can be merged or appended: other queries of the workbook, then tables. */
  targets: CombineTarget[]
  /** Columns of another query's result or a table (merge keys). */
  queryColumns(ref: string): Promise<Column[]>
  /** What a merge with these settings matches (shown while the form is open). */
  matchPreview?(body: Extract<StepBody, { type: 'merge' }>): Promise<MergeReport | string>
  distinct(column: string): Promise<string[]>
  /** First preview rows, to suggest split parts. */
  sample: Array<Array<string | number | boolean | null>>
  onSubmit(body: StepBody): void
  onCancel(): void
}

/** Starting settings for a new step of a type, from the selected columns. */
export function defaultBody(type: StepType, selected: string[], columns: Column[]): StepBody {
  const first = selected[0] ?? columns[0]?.name ?? ''
  const picked = selected.length ? selected : []
  switch (type) {
    case 'filter': return { type, group: { join: 'and', items: [{ column: first, op: 'equals', value: '' }] } }
    case 'keepColumns': return { type, columns: picked.length ? picked : columns.map((c) => c.name) }
    case 'removeColumns': return { type, columns: picked }
    case 'reorderColumns': return { type, columns: picked }
    case 'rename': return { type, renames: [{ from: first, to: first }] }
    case 'changeType': return { type, changes: (picked.length ? picked : [first]).map((column) => ({ column, to: 'text' })), locale: DEFAULT_LOCALE }
    case 'split': return { type, column: first, mode: 'delimiter', delimiter: ',', at: 'each', parts: 2 }
    case 'mergeColumns': return { type, columns: picked, separator: ' ', name: 'Merged' }
    case 'unpivot': return { type, columns: picked, mode: 'selected', attribute: 'Attribute', value: 'Value' }
    case 'pivot': return { type, column: first, valueColumn: columns.find((c) => c.name !== first && c.kind === 'number')?.name ?? columns.find((c) => c.name !== first)?.name ?? '', aggregate: 'sum', values: [] }
    case 'groupBy': return { type, keys: picked.length ? picked : [first], aggregates: [{ name: 'Count', op: 'countRows' }] }
    case 'removeDuplicates': return { type, columns: picked }
    case 'fill': return { type, columns: picked.length ? picked : [first], direction: 'down' }
    case 'replace': return { type, columns: picked.length ? picked : [first], find: '', replace: '', match: 'exact' }
    case 'transform': return { type, columns: picked.length ? picked : [first], op: 'trim' }
    case 'addColumn': return { type, name: 'Custom', expression: '' }
    case 'sort': return { type, keys: [{ column: first }] }
    case 'keepRows': return { type, mode: 'top', count: 100 }
    case 'merge': return { type, queryId: '', join: 'left', keys: [{ left: first, right: '' }], expand: [] }
    case 'append': return { type, queryIds: [] }
    case 'expand': {
      const table = columns.find((c) => c.name === first && c.fields) ?? columns.find((c) => c.fields)
      return { type, column: table?.name ?? first, columns: table?.fields?.map((f) => f.name) ?? [], prefix: table?.name }
    }
    case 'extract': return { type, column: first, mode: 'after', delimiter: '-' }
    case 'affix': return { type, column: first, prefix: '', suffix: '' }
    case 'formatNumber': return { type, column: first, decimals: 2, thousands: false }
    case 'formatDate': return { type, column: first, from: 'dd/mm/yyyy', to: 'yyyy-mm-dd' }
    case 'mapValues': return { type, column: first, pairs: [{ from: '', to: '' }], otherwise: 'keep' }
    case 'mask': return { type, column: first, pattern: '(###) ###-####' }
    case 'amount': return { type, mode: 'single', column: first, decimal: '.', name: 'Amount' }
    case 'categorise': return { type, column: first, amountColumn: columns.find((c) => c.kind === 'number')?.name, name: 'Category', rulesTable: 'Category_Rules' }
  }
}

function ColumnSelect({ columns, value, onChange, allowEmpty, label }: { columns: Column[]; value: string; onChange(v: string): void; allowEmpty?: boolean; label?: string }) {
  const known = columns.some((c) => c.name === value)
  return (
    <select value={value} onChange={(e) => onChange(e.target.value)} aria-label={label}>
      {(allowEmpty || !value) && <option value="">(choose)</option>}
      {!known && value && <option value={value}>{value} (not found)</option>}
      {columns.map((c) => <option key={c.name} value={c.name}>{c.name}</option>)}
    </select>
  )
}

function ColumnChecks({ columns, value, onChange }: { columns: Column[]; value: string[]; onChange(v: string[]): void }) {
  const set = new Set(value)
  const missing = value.filter((v) => !columns.some((c) => c.name === v))
  return (
    <div className="qe-checks">
      <div className="qe-checks__bar">
        <button type="button" onClick={() => onChange(columns.map((c) => c.name))}>All</button>
        <button type="button" onClick={() => onChange([])}>None</button>
      </div>
      {columns.map((c) => (
        <label key={c.name} className="qe-check">
          <input type="checkbox" checked={set.has(c.name)} onChange={(e) => onChange(e.target.checked ? [...value, c.name] : value.filter((v) => v !== c.name))} />
          {c.name}
        </label>
      ))}
      {missing.map((name) => <label key={name} className="qe-check qe-missing"><input type="checkbox" checked onChange={() => onChange(value.filter((v) => v !== name))} />{name} (not found)</label>)}
    </div>
  )
}

/** "4 of 5 rows matched", both ways, and the pairs a fuzzy merge matched approximately. */
export function MatchSummary({ report, otherName }: { report: MergeReport; otherName: string }) {
  const n = (x: number) => x.toLocaleString()
  return (
    <div className="qe-match__summary">
      <div><strong>{n(report.leftMatched)} of {n(report.leftRows)}</strong> row{report.leftRows === 1 ? '' : 's'} matched{otherName ? `; ${n(report.rightMatched)} of ${n(report.rightRows)} rows of ${otherName} have a match` : ''}.</div>
      {report.fuzzy && (
        <div>
          {report.fuzzy.total === 0 ? 'Fuzzy matching found no matches beyond the exact ones.' : `Fuzzy matching paired ${n(report.fuzzy.total)} key${report.fuzzy.total === 1 ? '' : 's'} that are not equal${report.fuzzy.total > report.fuzzy.pairs.length ? ` (the closest ${report.fuzzy.pairs.length} shown)` : ''}:`}
          {report.fuzzy.pairs.length > 0 && (
            <ul className="qe-match__pairs">
              {report.fuzzy.pairs.slice(0, 12).map((p, i) => <li key={i}>"{p.left}" → "{p.right}" <span className="qe-muted">{p.score.toFixed(2)}</span></li>)}
            </ul>
          )}
        </div>
      )}
    </div>
  )
}

function Field({ label, children, wide }: { label: string; children: React.ReactNode; wide?: boolean }) {
  return (
    <label className={`qe-field${wide ? ' qe-field--wide' : ''}`}>
      <span>{label}</span>
      {children}
    </label>
  )
}

/** A typed value: numbers stay numbers when the column is a number column. */
function parseValue(text: string, column: Column | undefined): Scalar {
  if (column?.kind === 'number' && text.trim() !== '' && Number.isFinite(Number(text))) return Number(text)
  if (column?.kind === 'boolean' && /^(true|false)$/i.test(text.trim())) return text.trim().toLowerCase() === 'true'
  return text
}

function ConditionRow({ condition, columns, onChange, onRemove }: { condition: FilterCondition; columns: Column[]; onChange(c: FilterCondition): void; onRemove(): void }) {
  const column = columns.find((c) => c.name === condition.column)
  const needsValue = condition.op !== 'blank' && condition.op !== 'notBlank'
  const isText = column?.kind === 'text'
  const inputType = column?.kind === 'date' ? 'date' : 'text'
  return (
    <div className="qe-row">
      <ColumnSelect columns={columns} value={condition.column} onChange={(v) => onChange({ ...condition, column: v })} />
      <select value={condition.op} onChange={(e) => onChange({ ...condition, op: e.target.value as FilterCondition['op'] })}>
        {FILTER_OPS.map((op) => <option key={op} value={op}>{FILTER_OP_LABELS[op]}</option>)}
      </select>
      {needsValue && <input type={inputType} value={condition.value === null || condition.value === undefined ? '' : String(condition.value)} onChange={(e) => onChange({ ...condition, value: parseValue(e.target.value, column) })} aria-label="Value" />}
      {condition.op === 'between' && <input type={inputType} value={condition.value2 === null || condition.value2 === undefined ? '' : String(condition.value2)} onChange={(e) => onChange({ ...condition, value2: parseValue(e.target.value, column) })} aria-label="Second value" />}
      {needsValue && isText && <label className="qe-inline"><input type="checkbox" checked={!!condition.caseSensitive} onChange={(e) => onChange({ ...condition, caseSensitive: e.target.checked || undefined })} />Match case</label>}
      <button type="button" onClick={onRemove} title="Remove this condition" aria-label="Remove condition">×</button>
    </div>
  )
}

function FilterEditor({ group, columns, onChange, depth = 0 }: { group: FilterGroup; columns: Column[]; onChange(g: FilterGroup): void; depth?: number }) {
  const set = (i: number, item: FilterGroup['items'][number] | null) => {
    const items = [...group.items]
    if (item) items[i] = item
    else items.splice(i, 1)
    onChange({ ...group, items })
  }
  return (
    <div className={`qe-group${depth ? ' qe-group--nested' : ''}`}>
      <div className="qe-row">
        <span>Keep rows where</span>
        <select value={group.join} onChange={(e) => onChange({ ...group, join: e.target.value as 'and' | 'or' })}>
          <option value="and">all of these are true (AND)</option>
          <option value="or">any of these is true (OR)</option>
        </select>
      </div>
      {group.items.map((item, i) => ('items' in item
        ? <div key={i} className="qe-row qe-row--top"><FilterEditor group={item} columns={columns} depth={depth + 1} onChange={(g) => set(i, g)} /><button type="button" onClick={() => set(i, null)} aria-label="Remove group">×</button></div>
        : <ConditionRow key={i} condition={item} columns={columns} onChange={(c) => set(i, c)} onRemove={() => set(i, null)} />))}
      <div className="qe-row">
        <button type="button" onClick={() => onChange({ ...group, items: [...group.items, { column: columns[0]?.name ?? '', op: 'equals', value: '' }] })}>Add condition</button>
        {depth < 3 && <button type="button" onClick={() => onChange({ ...group, items: [...group.items, { join: group.join === 'and' ? 'or' : 'and', items: [{ column: columns[0]?.name ?? '', op: 'equals', value: '' }] }] })}>Add group</button>}
      </div>
    </div>
  )
}

export function StepForm(props: StepFormProps) {
  const { type, columns, targets } = props
  const [body, setBody] = useState<StepBody>(() => ({ ...defaultBody(type, props.selected, columns), ...(props.initial ?? {}) } as StepBody))
  const [otherColumns, setOtherColumns] = useState<Column[]>([])
  const [valuesText, setValuesText] = useState(() => (body.type === 'pivot' ? body.values.join('\n') : ''))
  const [loadingValues, setLoadingValues] = useState(false)
  const update = (patch: Partial<StepBody>) => setBody((b) => ({ ...b, ...patch } as StepBody))

  const [report, setReport] = useState<MergeReport | string | null>(null)
  const mergeKey = body.type === 'merge' ? JSON.stringify(body) : ''
  useEffect(() => {
    if (body.type !== 'merge' || !props.matchPreview || !body.queryId || !body.keys.length || body.keys.some((k) => !k.left || !k.right)) return setReport(null)
    let live = true
    const timer = setTimeout(() => {
      void props.matchPreview!(body).then((r) => live && setReport(r), () => live && setReport(null))
    }, 300)
    return () => {
      live = false
      clearTimeout(timer)
    }
  }, [mergeKey])

  const mergeQuery = body.type === 'merge' ? body.queryId : ''
  useEffect(() => {
    if (!mergeQuery) return setOtherColumns([])
    let live = true
    void props.queryColumns(mergeQuery).then((c) => live && setOtherColumns(c))
    return () => {
      live = false
    }
  }, [mergeQuery])

  const loadPivotValues = async (column: string) => {
    setLoadingValues(true)
    const values = await props.distinct(column)
    setLoadingValues(false)
    setValuesText(values.join('\n'))
  }
  const pivotColumn = body.type === 'pivot' ? body.column : ''
  useEffect(() => {
    if (body.type === 'pivot' && pivotColumn && !props.editing && !valuesText) void loadPivotValues(pivotColumn)
  }, [pivotColumn])

  const expression = body.type === 'addColumn' ? compileExpression(body.expression || '""', columns) : null

  const submit = (event: React.FormEvent) => {
    event.preventDefault()
    if (body.type === 'pivot') props.onSubmit({ ...body, values: valuesText.split('\n').map((v) => v.trim()).filter(Boolean) })
    else props.onSubmit(body)
  }

  const splitGuess = useMemo(() => {
    if (body.type !== 'split') return null
    const index = columns.findIndex((c) => c.name === body.column)
    if (index < 0) return null
    let most = 1
    for (const row of props.sample) {
      const text = row[index] === null ? '' : String(row[index])
      if (body.mode === 'delimiter' && body.delimiter) most = Math.max(most, text.split(body.delimiter).length)
      if (body.mode === 'chars' && body.chars) most = Math.max(most, Math.ceil(text.length / body.chars))
    }
    return most
  }, [body, columns, props.sample])

  const targetOptions = (exclude: string[] = []) => {
    const groups = [...new Set(targets.map((t) => t.group))]
    return groups.map((group) => (
      <optgroup key={group} label={group}>
        {targets.filter((t) => t.group === group && !exclude.includes(t.ref)).map((t) => <option key={t.ref} value={t.ref}>{t.name}</option>)}
      </optgroup>
    ))
  }
  const targetName = (ref: string) => targets.find((t) => t.ref === ref)?.name ?? ref
  const tableColumns = columns.filter((c) => c.fields)
  const expandFields = body.type === 'expand' ? columns.find((c) => c.name === body.column)?.fields ?? [] : []

  return (
    <div className="qe-modal" role="dialog" aria-modal="true" aria-label={STEP_LABELS[type]} onKeyDown={(e) => e.key === 'Escape' && props.onCancel()}>
      <form className="qe-form" onSubmit={submit}>
        <h3>{props.editing ? 'Edit step: ' : ''}{STEP_LABELS[type]}</h3>
        <div className="qe-form__body">
          {body.type === 'filter' && <FilterEditor group={body.group} columns={columns} onChange={(group) => update({ group })} />}

          {(body.type === 'keepColumns' || body.type === 'removeColumns' || body.type === 'removeDuplicates') && (
            <Field label={body.type === 'keepColumns' ? 'Columns to keep' : body.type === 'removeColumns' ? 'Columns to remove' : 'Compare these columns (none: all columns)'} wide>
              <ColumnChecks columns={columns} value={body.columns} onChange={(v) => update({ columns: v })} />
            </Field>
          )}

          {body.type === 'reorderColumns' && (
            <Field label="Columns to move to the front, in order" wide>
              <div className="qe-list">
                {body.columns.map((name, i) => (
                  <div key={name} className="qe-row">
                    <span className="qe-grow">{name}</span>
                    <button type="button" disabled={i === 0} onClick={() => { const c = [...body.columns]; [c[i - 1], c[i]] = [c[i], c[i - 1]]; update({ columns: c }) }} aria-label="Move up">↑</button>
                    <button type="button" disabled={i === body.columns.length - 1} onClick={() => { const c = [...body.columns]; [c[i + 1], c[i]] = [c[i], c[i + 1]]; update({ columns: c }) }} aria-label="Move down">↓</button>
                    <button type="button" onClick={() => update({ columns: body.columns.filter((x) => x !== name) })} aria-label="Remove">×</button>
                  </div>
                ))}
                <ColumnSelect columns={columns.filter((c) => !body.columns.includes(c.name))} value="" allowEmpty onChange={(v) => v && update({ columns: [...body.columns, v] })} />
              </div>
            </Field>
          )}

          {body.type === 'rename' && (
            <Field label="New names" wide>
              <div className="qe-list">
                {body.renames.map((r, i) => (
                  <div key={i} className="qe-row">
                    <ColumnSelect columns={columns} value={r.from} onChange={(v) => update({ renames: body.renames.map((x, k) => (k === i ? { from: v, to: x.to === x.from ? v : x.to } : x)) })} />
                    <span>→</span>
                    <input autoFocus={i === 0} value={r.to} onChange={(e) => update({ renames: body.renames.map((x, k) => (k === i ? { ...x, to: e.target.value } : x)) })} aria-label="New name" />
                    <button type="button" onClick={() => update({ renames: body.renames.filter((_, k) => k !== i) })} aria-label="Remove">×</button>
                  </div>
                ))}
                <button type="button" onClick={() => update({ renames: [...body.renames, { from: columns[0]?.name ?? '', to: '' }] })}>Add a column</button>
              </div>
            </Field>
          )}

          {body.type === 'changeType' && (
            <>
              <Field label="Columns and their new types" wide>
                <div className="qe-list">
                  {body.changes.map((c, i) => (
                    <div key={i} className="qe-row">
                      <ColumnSelect columns={columns} value={c.column} onChange={(v) => update({ changes: body.changes.map((x, k) => (k === i ? { ...x, column: v } : x)) })} />
                      <select value={c.to} onChange={(e) => update({ changes: body.changes.map((x, k) => (k === i ? { ...x, to: e.target.value as typeof c.to } : x)) })}>
                        {TARGET_TYPES.map((t) => <option key={t} value={t}>{TARGET_TYPE_LABELS[t]}</option>)}
                      </select>
                      <button type="button" onClick={() => update({ changes: body.changes.filter((_, k) => k !== i) })} aria-label="Remove">×</button>
                    </div>
                  ))}
                  <button type="button" onClick={() => update({ changes: [...body.changes, { column: columns[0]?.name ?? '', to: 'text' }] })}>Add a column</button>
                </div>
              </Field>
              <Field label="Decimal separator in text">
                <select value={(body.locale ?? DEFAULT_LOCALE).decimal} onChange={(e) => update({ locale: { ...(body.locale ?? DEFAULT_LOCALE), decimal: e.target.value as '.' | ',' } })}>
                  <option value=".">Point (1,234.5)</option>
                  <option value=",">Comma (1.234,5)</option>
                </select>
              </Field>
              <Field label="Dates in text are written">
                <select value={(body.locale ?? DEFAULT_LOCALE).dateOrder} onChange={(e) => update({ locale: { ...(body.locale ?? DEFAULT_LOCALE), dateOrder: e.target.value as 'mdy' } })}>
                  <option value="mdy">Month/Day/Year</option>
                  <option value="dmy">Day/Month/Year</option>
                  <option value="ymd">Year/Month/Day</option>
                </select>
              </Field>
              <small className="qe-hint">Values that cannot be converted become blank; the preview shows how many.</small>
            </>
          )}

          {body.type === 'split' && (
            <>
              <Field label="Column"><ColumnSelect columns={columns} value={body.column} onChange={(v) => update({ column: v })} /></Field>
              <Field label="Split by">
                <select value={body.mode} onChange={(e) => update({ mode: e.target.value as 'delimiter' | 'chars' })}>
                  <option value="delimiter">Delimiter</option>
                  <option value="chars">Number of characters</option>
                </select>
              </Field>
              {body.mode === 'delimiter' ? (
                <>
                  <Field label="Delimiter"><input value={body.delimiter ?? ''} onChange={(e) => update({ delimiter: e.target.value.replace(/\\t/g, '\t') })} placeholder="e.g. , or ; or \t" /></Field>
                  <Field label="At">
                    <select value={body.at ?? 'each'} onChange={(e) => update({ at: e.target.value as 'each' })}>
                      <option value="left">Left-most delimiter</option>
                      <option value="right">Right-most delimiter</option>
                      <option value="each">Each occurrence</option>
                    </select>
                  </Field>
                </>
              ) : (
                <Field label="Characters per part"><input type="number" min={1} value={body.chars ?? 1} onChange={(e) => update({ chars: Math.max(1, Math.floor(Number(e.target.value) || 1)) })} /></Field>
              )}
              <Field label="Into">
                <select value={body.intoRows ? 'rows' : 'columns'} onChange={(e) => update({ intoRows: e.target.value === 'rows' || undefined })}>
                  <option value="columns">Columns</option>
                  <option value="rows">Rows</option>
                </select>
              </Field>
              {!body.intoRows && (body.mode === 'chars' || (body.at ?? 'each') === 'each') && (
                <Field label="Number of columns">
                  <span className="qe-row">
                    <input type="number" min={1} max={500} value={body.parts ?? 2} onChange={(e) => update({ parts: Math.max(1, Math.min(500, Math.floor(Number(e.target.value) || 1))) })} />
                    {splitGuess !== null && splitGuess !== body.parts && <button type="button" onClick={() => update({ parts: splitGuess })}>Use {splitGuess} (from the preview)</button>}
                  </span>
                </Field>
              )}
            </>
          )}

          {body.type === 'mergeColumns' && (
            <>
              <Field label="Columns to merge, in order" wide><ColumnChecks columns={columns} value={body.columns} onChange={(v) => update({ columns: v })} /></Field>
              <Field label="Separator"><input value={body.separator} onChange={(e) => update({ separator: e.target.value })} /></Field>
              <Field label="New column name"><input value={body.name} onChange={(e) => update({ name: e.target.value })} /></Field>
              <label className="qe-inline"><input type="checkbox" checked={!!body.keep} onChange={(e) => update({ keep: e.target.checked || undefined })} />Keep the merged columns</label>
            </>
          )}

          {body.type === 'unpivot' && (
            <>
              <Field label="Unpivot">
                <select value={body.mode} onChange={(e) => update({ mode: e.target.value as 'selected' | 'other' })}>
                  <option value="selected">The selected columns</option>
                  <option value="other">All other columns</option>
                </select>
              </Field>
              <Field label={body.mode === 'selected' ? 'Columns to unpivot' : 'Columns to keep'} wide><ColumnChecks columns={columns} value={body.columns} onChange={(v) => update({ columns: v })} /></Field>
              <Field label="Attribute column name"><input value={body.attribute} onChange={(e) => update({ attribute: e.target.value })} /></Field>
              <Field label="Value column name"><input value={body.value} onChange={(e) => update({ value: e.target.value })} /></Field>
            </>
          )}

          {body.type === 'pivot' && (
            <>
              <Field label="Column whose values become columns"><ColumnSelect columns={columns} value={body.column} onChange={(v) => { update({ column: v }); void loadPivotValues(v) }} /></Field>
              <Field label="Values column"><ColumnSelect columns={columns} value={body.valueColumn} onChange={(v) => update({ valueColumn: v })} /></Field>
              <Field label="Aggregate">
                <select value={body.aggregate} onChange={(e) => update({ aggregate: e.target.value as Aggregate })}>
                  {AGGREGATES.map((a) => <option key={a} value={a}>{AGGREGATE_LABELS[a]}</option>)}
                </select>
              </Field>
              <Field label={`New columns, one per line${loadingValues ? ' (reading…)' : ''}`} wide>
                <textarea rows={6} value={valuesText} onChange={(e) => setValuesText(e.target.value)} />
                <button type="button" onClick={() => void loadPivotValues(body.column)}>Read the values again</button>
              </Field>
            </>
          )}

          {body.type === 'groupBy' && (
            <>
              <Field label="Group by" wide><ColumnChecks columns={columns} value={body.keys} onChange={(v) => update({ keys: v })} /></Field>
              <Field label="New columns" wide>
                <div className="qe-list">
                  {body.aggregates.map((a, i) => (
                    <div key={i} className="qe-row">
                      <input value={a.name} onChange={(e) => update({ aggregates: body.aggregates.map((x, k) => (k === i ? { ...x, name: e.target.value } : x)) })} aria-label="New column name" />
                      <select value={a.op} onChange={(e) => update({ aggregates: body.aggregates.map((x, k) => (k === i ? { ...x, op: e.target.value as Aggregate } : x)) })}>
                        {AGGREGATES.map((op) => <option key={op} value={op}>{AGGREGATE_LABELS[op]}</option>)}
                      </select>
                      {a.op !== 'countRows' && <ColumnSelect columns={columns} value={a.column ?? ''} onChange={(v) => update({ aggregates: body.aggregates.map((x, k) => (k === i ? { ...x, column: v } : x)) })} />}
                      <button type="button" onClick={() => update({ aggregates: body.aggregates.filter((_, k) => k !== i) })} aria-label="Remove">×</button>
                    </div>
                  ))}
                  <button type="button" onClick={() => update({ aggregates: [...body.aggregates, { name: `Column ${body.aggregates.length + 1}`, op: 'sum', column: columns.find((c) => c.kind === 'number')?.name ?? columns[0]?.name }] })}>Add aggregation</button>
                </div>
              </Field>
            </>
          )}

          {body.type === 'fill' && (
            <>
              <Field label="Columns" wide><ColumnChecks columns={columns} value={body.columns} onChange={(v) => update({ columns: v })} /></Field>
              <Field label="Direction">
                <select value={body.direction} onChange={(e) => update({ direction: e.target.value as 'down' | 'up' })}>
                  <option value="down">Down</option>
                  <option value="up">Up</option>
                </select>
              </Field>
            </>
          )}

          {body.type === 'replace' && (
            <>
              <Field label="In columns" wide><ColumnChecks columns={columns} value={body.columns} onChange={(v) => update({ columns: v })} /></Field>
              <Field label="Value to find (empty: blanks)"><input autoFocus value={body.find === null ? '' : String(body.find)} onChange={(e) => update({ find: parseValue(e.target.value, columns.find((c) => c.name === body.columns[0])) })} /></Field>
              <Field label="Replace with"><input value={body.replace === null ? '' : String(body.replace)} onChange={(e) => update({ replace: parseValue(e.target.value, columns.find((c) => c.name === body.columns[0])) })} /></Field>
              <Field label="Match">
                <select value={body.match} onChange={(e) => update({ match: e.target.value as 'exact' | 'contains' })}>
                  <option value="exact">The entire cell value</option>
                  <option value="contains">Any part of the text</option>
                </select>
              </Field>
              <label className="qe-inline"><input type="checkbox" checked={!!body.caseSensitive} onChange={(e) => update({ caseSensitive: e.target.checked || undefined })} />Match case</label>
            </>
          )}

          {body.type === 'transform' && (
            <>
              <Field label="Columns" wide><ColumnChecks columns={columns.filter((c) => c.kind === 'text')} value={body.columns} onChange={(v) => update({ columns: v })} /></Field>
              <Field label="Change">
                <select value={body.op} onChange={(e) => update({ op: e.target.value as typeof body.op })}>
                  {TEXT_TRANSFORMS.map((t) => <option key={t} value={t}>{TEXT_TRANSFORM_LABELS[t]}</option>)}
                </select>
              </Field>
            </>
          )}

          {(body.type === 'extract' || body.type === 'affix' || body.type === 'formatNumber' || body.type === 'formatDate' || body.type === 'mapValues' || body.type === 'mask') && (
            <Field label="Column"><ColumnSelect columns={columns} value={body.column} onChange={(v) => update({ column: v })} /></Field>
          )}

          {body.type === 'extract' && (
            <>
              <Field label="Extract">
                <select value={body.mode} onChange={(e) => update({ mode: e.target.value as ExtractMode })}>
                  {EXTRACT_MODES.map((m) => <option key={m} value={m}>{EXTRACT_MODE_LABELS[m]}</option>)}
                </select>
              </Field>
              {body.mode === 'range' && <Field label="Starting at character"><input type="number" min={1} value={body.start ?? 1} onChange={(e) => update({ start: Math.max(1, Number(e.target.value) || 1) })} /></Field>}
              {(body.mode === 'first' || body.mode === 'last' || body.mode === 'range') && <Field label="Number of characters"><input type="number" min={1} value={body.count ?? 1} onChange={(e) => update({ count: Math.max(1, Number(e.target.value) || 1) })} /></Field>}
              {(body.mode === 'before' || body.mode === 'after' || body.mode === 'between' || body.mode === 'token' || body.mode === 'initials') && (
                <Field label={body.mode === 'initials' ? 'Join initials with' : body.mode === 'between' ? 'Start delimiter' : 'Delimiter'}><input value={body.delimiter ?? ''} onChange={(e) => update({ delimiter: e.target.value })} /></Field>
              )}
              {body.mode === 'between' && <Field label="End delimiter"><input value={body.endDelimiter ?? ''} onChange={(e) => update({ endDelimiter: e.target.value })} /></Field>}
              {body.mode === 'token' && <Field label="Part (1 = first, -1 = last)"><input type="number" value={body.index ?? 1} onChange={(e) => update({ index: Math.trunc(Number(e.target.value)) || 1 })} /></Field>}
              {(body.mode === 'before' || body.mode === 'after') && <label className="qe-inline"><input type="checkbox" checked={!!body.fromEnd} onChange={(e) => update({ fromEnd: e.target.checked || undefined })} />At the last occurrence</label>}
              <div className="qe-hint">An empty result, or a row without the delimiter, becomes blank.</div>
            </>
          )}

          {body.type === 'affix' && (
            <>
              <Field label="Prefix"><input value={body.prefix ?? ''} onChange={(e) => update({ prefix: e.target.value })} /></Field>
              <Field label="Suffix"><input value={body.suffix ?? ''} onChange={(e) => update({ suffix: e.target.value })} /></Field>
              <Field label="Pad on the left to length (0: no padding)"><input type="number" min={0} value={body.padLength ?? 0} onChange={(e) => update({ padLength: Math.max(0, Math.trunc(Number(e.target.value)) || 0) || undefined })} /></Field>
              <Field label="Pad with"><input maxLength={1} value={body.padChar ?? '0'} onChange={(e) => update({ padChar: e.target.value || undefined })} /></Field>
            </>
          )}

          {body.type === 'formatNumber' && (
            <>
              <Field label="Decimals"><input type="number" min={0} max={10} value={body.decimals} onChange={(e) => update({ decimals: Math.min(10, Math.max(0, Math.trunc(Number(e.target.value)) || 0)) })} /></Field>
              <label className="qe-inline"><input type="checkbox" checked={body.thousands} onChange={(e) => update({ thousands: e.target.checked })} />Thousands separators</label>
              <div className="qe-hint">Text is read as a number first ("1,234.5", "$12", "12%"); anything else becomes blank.</div>
            </>
          )}

          {body.type === 'formatDate' && (
            <>
              <Field label="Read text dates as (ignored for date columns)"><input value={body.from ?? ''} onChange={(e) => update({ from: e.target.value || undefined })} placeholder="dd/mm/yyyy" /></Field>
              <Field label="Write as"><input value={body.to} onChange={(e) => update({ to: e.target.value })} placeholder="yyyy-mm-dd" /></Field>
              <div className="qe-hint">Patterns: d dd (day), m mm mmm mmmm (month), yy yyyy (year), ddd dddd (weekday); other characters are kept.</div>
            </>
          )}

          {body.type === 'mapValues' && (
            <>
              <Field label="Replace (compared without case and outer spaces)" wide>
                <div className="qe-list">
                  {body.pairs.map((p, i) => (
                    <div key={i} className="qe-row">
                      <input aria-label={`Value ${i + 1}`} value={p.from} onChange={(e) => update({ pairs: body.pairs.map((x, k) => (k === i ? { ...x, from: e.target.value } : x)) })} />
                      <span>→</span>
                      <input aria-label={`Replacement ${i + 1}`} value={p.to} onChange={(e) => update({ pairs: body.pairs.map((x, k) => (k === i ? { ...x, to: e.target.value } : x)) })} />
                      <button type="button" onClick={() => update({ pairs: body.pairs.filter((_, k) => k !== i) })} aria-label={`Remove value ${i + 1}`}>×</button>
                    </div>
                  ))}
                  <button type="button" onClick={() => update({ pairs: [...body.pairs, { from: '', to: '' }] })}>Add value</button>
                </div>
              </Field>
              <Field label="Other values">
                <select value={body.otherwise} onChange={(e) => update({ otherwise: e.target.value as 'keep' | 'blank' })}>
                  <option value="keep">Keep them</option>
                  <option value="blank">Make them blank</option>
                </select>
              </Field>
            </>
          )}

          {body.type === 'amount' && (
            <>
              <Field label="Read from">
                <select value={body.mode} onChange={(e) => update({ mode: e.target.value as 'single' | 'inOut' })}>
                  <option value="single">One amount column</option>
                  <option value="inOut">Money in and money out columns</option>
                </select>
              </Field>
              {body.mode === 'single'
                ? <Field label="Amount column"><ColumnSelect columns={columns} value={body.column ?? ''} onChange={(v) => update({ column: v })} /></Field>
                : (
                  <>
                    <Field label="Money in (credit)"><ColumnSelect columns={columns} value={body.moneyIn ?? ''} allowEmpty onChange={(v) => update({ moneyIn: v || undefined })} /></Field>
                    <Field label="Money out (debit)"><ColumnSelect columns={columns} value={body.moneyOut ?? ''} allowEmpty onChange={(v) => update({ moneyOut: v || undefined })} /></Field>
                  </>
                )}
              <Field label="Decimal mark">
                <select value={body.decimal} onChange={(e) => update({ decimal: e.target.value === ',' ? ',' : '.' })}>
                  <option value=".">1,234.56 (point)</option>
                  <option value=",">1.234,56 (comma)</option>
                </select>
              </Field>
              <Field label="New column name"><input value={body.name} onChange={(e) => update({ name: e.target.value })} /></Field>
              <label className="qe-check"><input type="checkbox" checked={!!body.flip} onChange={(e) => update({ flip: e.target.checked || undefined })} />Flip the sign (money out is positive in the file)</label>
              <div className="qe-hint">Reads "$1,234.56", "(12.00)", "12.00-", "12.00 DR", "GBP 3.50". Money in minus money out uses the size of each value.</div>
            </>
          )}

          {body.type === 'categorise' && (
            <>
              <Field label="Description column"><ColumnSelect columns={columns} value={body.column} onChange={(v) => update({ column: v })} /></Field>
              <Field label="Amount column (for amount ranges)"><ColumnSelect columns={columns} value={body.amountColumn ?? ''} allowEmpty onChange={(v) => update({ amountColumn: v || undefined })} /></Field>
              <Field label="Rules table (a table on a sheet)"><input value={body.rulesTable ?? ''} onChange={(e) => update({ rulesTable: e.target.value.trim() || undefined })} /></Field>
              <Field label="New column name"><input value={body.name} onChange={(e) => update({ name: e.target.value })} /></Field>
              <Field label="When no rule matches"><input value={body.otherwise ?? ''} placeholder="(blank)" onChange={(e) => update({ otherwise: e.target.value || undefined })} /></Field>
              {!body.rulesTable && <div className="qe-hint">{body.rules?.length ?? 0} rule(s) are kept in the step itself. Name a rules table to use its rows instead.</div>}
              <div className="qe-hint">The rules table has columns Match (contains, starts with, equals, regex), Pattern, Min Amount, Max Amount, Category and Priority (lower first).</div>
            </>
          )}

          {body.type === 'mask' && (
            <>
              <Field label="Pattern (# = a digit)"><input value={body.pattern} onChange={(e) => update({ pattern: e.target.value })} /></Field>
              <div className="qe-hint">The value's last digits fill the # places in order; a value with too few digits becomes blank.</div>
            </>
          )}

          {body.type === 'addColumn' && (
            <>
              <Field label="New column name"><input value={body.name} onChange={(e) => update({ name: e.target.value })} /></Field>
              <Field label="Formula" wide>
                <textarea autoFocus rows={4} className="qe-code" value={body.expression} onChange={(e) => update({ expression: e.target.value })} placeholder='if [Quantity] > 10 then [Price] * 0.9 else [Price]' spellCheck={false} />
              </Field>
              <div className="qe-hint">
                {body.expression && expression && !expression.ok ? <span className="qe-error">{expression.error}</span> : body.expression && expression?.ok ? <span>Result type: {expression.type}</span> : null}
                <div>Columns: {columns.map((c) => <button type="button" className="qe-chip" key={c.name} onClick={() => update({ expression: `${body.expression}[${c.name.replace(/]/g, ']]')}]` })}>{c.name}</button>)}</div>
                <div>Operators: + - * / ^ &amp; = &lt;&gt; &lt; &lt;= &gt; &gt;= and or not, if … then … else …, "text", true, false, null</div>
                <div>Functions: {FUNCTION_NAMES.join(', ')}</div>
              </div>
            </>
          )}

          {body.type === 'sort' && (
            <Field label="Sort by" wide>
              <div className="qe-list">
                {body.keys.map((k, i) => (
                  <div key={i} className="qe-row">
                    <ColumnSelect columns={columns} value={k.column} onChange={(v) => update({ keys: body.keys.map((x, j) => (j === i ? { ...x, column: v } : x)) })} />
                    <select value={k.descending ? 'desc' : 'asc'} onChange={(e) => update({ keys: body.keys.map((x, j) => (j === i ? (e.target.value === 'desc' ? { column: x.column, descending: true } : { column: x.column }) : x)) })}>
                      <option value="asc">Ascending</option>
                      <option value="desc">Descending</option>
                    </select>
                    <button type="button" onClick={() => update({ keys: body.keys.filter((_, j) => j !== i) })} aria-label="Remove">×</button>
                  </div>
                ))}
                <button type="button" onClick={() => update({ keys: [...body.keys, { column: columns[0]?.name ?? '' }] })}>Then by…</button>
              </div>
            </Field>
          )}

          {body.type === 'keepRows' && (
            <>
              <Field label="Keep">
                <select value={body.mode} onChange={(e) => update({ mode: e.target.value as 'top' | 'bottom' })}>
                  <option value="top">Top rows</option>
                  <option value="bottom">Bottom rows</option>
                </select>
              </Field>
              <Field label="Number of rows"><input autoFocus type="number" min={0} value={body.count} onChange={(e) => update({ count: Math.max(0, Math.floor(Number(e.target.value) || 0)) })} /></Field>
            </>
          )}

          {body.type === 'merge' && (() => {
            const match = body.match ?? {}
            const fuzzy = match.fuzzy
            const setMatch = (patch: Partial<typeof match>) => {
              const next = { ...match, ...patch }
              for (const key of Object.keys(next) as Array<keyof typeof next>) if (next[key] === undefined || next[key] === false) delete next[key]
              update({ match: Object.keys(next).length ? next : undefined })
            }
            const setFuzzy = (patch: Partial<NonNullable<typeof fuzzy>>) => setMatch({ fuzzy: { threshold: 0.8, ...fuzzy, ...patch } })
            const otherName = targetName(body.queryId)
            return (
              <>
                <Field label="Merge with">
                  <select value={body.queryId} onChange={(e) => update({ queryId: e.target.value, expand: [], keys: body.keys.map((k) => ({ ...k, right: '' })) })}>
                    <option value="">(choose a query or table)</option>
                    {targetOptions()}
                  </select>
                </Field>
                <Field label="Join kind">
                  <select value={body.join} onChange={(e) => update({ join: e.target.value as typeof body.join })}>
                    {JOIN_KINDS.map((k) => <option key={k} value={k}>{JOIN_LABELS[k]}</option>)}
                  </select>
                </Field>
                <Field label="Matching columns (this query = the other)" wide>
                  <div className="qe-list">
                    {body.keys.map((k, i) => (
                      <div key={i} className="qe-row">
                        <ColumnSelect columns={columns} value={k.left} label={`Key ${i + 1} in this query`} onChange={(v) => update({ keys: body.keys.map((x, j) => (j === i ? { ...x, left: v } : x)) })} />
                        <span>=</span>
                        <ColumnSelect columns={otherColumns} value={k.right} label={`Key ${i + 1} in ${otherName || 'the other'}`} allowEmpty onChange={(v) => update({ keys: body.keys.map((x, j) => (j === i ? { ...x, right: v } : x)) })} />
                        <button type="button" onClick={() => update({ keys: body.keys.filter((_, j) => j !== i) })} aria-label="Remove">×</button>
                      </div>
                    ))}
                    <button type="button" onClick={() => update({ keys: [...body.keys, { left: columns[0]?.name ?? '', right: '' }] })}>Add a pair</button>
                  </div>
                </Field>
                <fieldset className="qe-fieldset qe-field--wide">
                  <legend>Matching text keys</legend>
                  <label className="qe-inline"><input type="checkbox" checked={!!match.ignoreCase || !!fuzzy} disabled={!!fuzzy} onChange={(e) => setMatch({ ignoreCase: e.target.checked || undefined })} />Ignore case</label>
                  <label className="qe-inline"><input type="checkbox" checked={!!match.trim || !!fuzzy} disabled={!!fuzzy} onChange={(e) => setMatch({ trim: e.target.checked || undefined })} />Ignore spaces before and after</label>
                  <label className="qe-inline"><input type="checkbox" checked={!!fuzzy} onChange={(e) => setMatch({ fuzzy: e.target.checked ? { threshold: 0.8 } : undefined })} />Use fuzzy matching</label>
                  {fuzzy && (
                    <div className="qe-row">
                      <label className="qe-inline">Similarity threshold
                        <input type="number" min={0} max={1} step={0.05} value={fuzzy.threshold} aria-label="Similarity threshold" onChange={(e) => setFuzzy({ threshold: Math.max(0, Math.min(1, Number(e.target.value) || 0)) })} />
                      </label>
                      <select value={fuzzy.method ?? 'jaroWinkler'} aria-label="Similarity method" onChange={(e) => setFuzzy({ method: e.target.value === 'tokens' ? 'tokens' : undefined })}>
                        {(Object.keys(FUZZY_METHOD_LABELS) as FuzzyMethod[]).map((m) => <option key={m} value={m}>{FUZZY_METHOD_LABELS[m]}</option>)}
                      </select>
                      <label className="qe-inline">Matches per row
                        <input type="number" min={1} max={1000} value={fuzzy.maxMatches ?? ''} placeholder="all" aria-label="Maximum matches per row" onChange={(e) => setFuzzy({ maxMatches: e.target.value ? Math.max(1, Math.min(1000, Math.floor(Number(e.target.value) || 1))) : undefined })} />
                      </label>
                    </div>
                  )}
                  {fuzzy && <small className="qe-hint">Text keys are compared trimmed and in lower case; 1 means identical. Fuzzy merges compare every pair of rows, so they are slower on big tables.</small>}
                </fieldset>
                <div className="qe-match qe-field--wide" role="status" aria-live="polite" data-testid="merge-match">
                  {typeof report === 'string' ? <span className="qe-error">{report}</span> : report ? <MatchSummary report={report} otherName={otherName} /> : <span className="qe-muted">Choose the matching columns to see how many rows match.</span>}
                </div>
                {body.join !== 'anti' || body.nested !== undefined ? (
                  <fieldset className="qe-fieldset qe-field--wide">
                    <legend>Result</legend>
                    <label className="qe-inline"><input type="radio" name="merge-result" checked={body.nested === undefined} onChange={() => update({ nested: undefined })} />Add chosen columns now</label>
                    <label className="qe-inline"><input type="radio" name="merge-result" checked={body.nested !== undefined} onChange={() => update({ nested: (otherName || 'Merged').slice(0, 100), expand: [] })} />As a table column, to expand later</label>
                    {body.nested !== undefined
                      ? <Field label="Table column name"><input value={body.nested} onChange={(e) => update({ nested: e.target.value })} /></Field>
                      : (
                        <>
                          <Field label="Columns to add from it" wide><ColumnChecks columns={otherColumns} value={body.expand} onChange={(v) => update({ expand: v })} /></Field>
                          <Field label="Prefix for names already used"><input value={body.prefix ?? ''} placeholder={otherName || 'Merged'} onChange={(e) => update({ prefix: e.target.value || undefined })} /></Field>
                        </>
                      )}
                  </fieldset>
                ) : <small className="qe-hint">A left anti join keeps only this query's columns. Choose "As a table column" in the result to keep an (empty) table column too.</small>}
              </>
            )
          })()}

          {body.type === 'append' && (
            <>
              <Field label="Tables to append (rows added below, in this order)" wide>
                <div className="qe-list">
                  {body.queryIds.map((ref, i) => (
                    <div key={ref} className="qe-row">
                      <span className="qe-grow">{targetName(ref)}</span>
                      <button type="button" disabled={i === 0} onClick={() => { const c = [...body.queryIds]; [c[i - 1], c[i]] = [c[i], c[i - 1]]; update({ queryIds: c }) }} aria-label="Move up">↑</button>
                      <button type="button" disabled={i === body.queryIds.length - 1} onClick={() => { const c = [...body.queryIds]; [c[i + 1], c[i]] = [c[i], c[i + 1]]; update({ queryIds: c }) }} aria-label="Move down">↓</button>
                      <button type="button" onClick={() => update({ queryIds: body.queryIds.filter((x) => x !== ref) })} aria-label={`Remove ${targetName(ref)}`}>×</button>
                    </div>
                  ))}
                  {targets.length === 0 && <span className="qe-hint">There are no other queries or tables yet. Create one first.</span>}
                  <select value="" aria-label="Add a table to append" onChange={(e) => e.target.value && update({ queryIds: [...body.queryIds, e.target.value] })}>
                    <option value="">Add a query or table…</option>
                    {targetOptions(body.queryIds)}
                  </select>
                </div>
              </Field>
              <label className="qe-inline"><input type="checkbox" checked={!!body.byPosition} onChange={(e) => update({ byPosition: e.target.checked || undefined })} />Match columns by position (names from this query)</label>
              <small className="qe-hint">{body.byPosition ? 'The first column goes under the first, and so on; a table with fewer columns leaves the rest blank.' : 'Columns are matched by name (without case); a column missing from a table is blank for its rows.'}</small>
            </>
          )}

          {body.type === 'expand' && (
            <>
              <Field label="Table column">
                <select value={body.column} onChange={(e) => {
                  const table = tableColumns.find((c) => c.name === e.target.value)
                  update({ column: e.target.value, columns: table?.fields?.map((f) => f.name) ?? [], prefix: body.prefix ? e.target.value : undefined })
                }}>
                  {!tableColumns.some((c) => c.name === body.column) && <option value={body.column}>{body.column} (not a table column)</option>}
                  {tableColumns.map((c) => <option key={c.name} value={c.name}>{c.name}</option>)}
                </select>
              </Field>
              <Field label="Columns to expand" wide><ColumnChecks columns={expandFields} value={body.columns} onChange={(v) => update({ columns: v })} /></Field>
              <label className="qe-inline"><input type="checkbox" checked={!!body.prefix} onChange={(e) => update({ prefix: e.target.checked ? body.column : undefined })} />Use the column name as prefix</label>
              {!!body.prefix && <Field label="Prefix"><input value={body.prefix} onChange={(e) => update({ prefix: e.target.value })} /></Field>}
            </>
          )}
        </div>
        <div className="qe-form__buttons">
          <button type="button" onClick={props.onCancel}>Cancel</button>
          <button type="submit" className="qe-primary">OK</button>
        </div>
      </form>
    </div>
  )
}
