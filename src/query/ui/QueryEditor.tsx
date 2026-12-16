/**
 * The Query Editor: Applied Steps on the left, a formula-bar line with the
 * selected step's settings, the preview grid (first 1,000 rows at the selected
 * step) with a menu on each column header, and a toolbar for table-level steps.
 * Close & Load asks where the result goes.
 */
import { type ReactNode, useEffect, useRef, useState, useSyncExternalStore } from 'react'
import { type CellScalar, type Column, isoDate, isoDateTime } from '../../data/model'
import { describeStep } from '../describe'
import { combineTargets, refColumns } from '../combine'
import type { QueryEditor } from '../editor'
import { type QueryDestination, type Step, type StepBody, stepName, type StepType, type TargetType, TARGET_TYPE_LABELS, TARGET_TYPES, TEXT_TRANSFORM_LABELS, TEXT_TRANSFORMS } from '../model'
import { ByExamplePanel } from './ByExample'
import { type CombineTarget, MatchSummary, StepForm } from './StepForm'
import { useEscapeToClose } from '../../app/use-escape'
import { MenuItem } from '../../app/menu-item'

function typeIcon(column: Column): { label: string; title: string } {
  if (column.fields) return { label: 'TBL', title: `Table column (${column.fields.length} columns): expand it from its menu` }
  switch (column.kind) {
    case 'number': return /INT/i.test(column.type) ? { label: '123', title: `Whole number (${column.type})` } : { label: '1.2', title: `Decimal number (${column.type})` }
    case 'text': return { label: 'ABC', title: 'Text' }
    case 'date': return { label: 'DATE', title: 'Date' }
    case 'datetime': return { label: 'D/T', title: 'Date/Time' }
    case 'boolean': return { label: 'T/F', title: 'True/False' }
    default: return { label: '?', title: column.type }
  }
}

function cellText(value: CellScalar, column: Column | undefined): string {
  if (value === null) return ''
  if (column?.kind === 'date' && typeof value === 'number') return isoDate(value)
  if (column?.kind === 'datetime' && typeof value === 'number') return isoDateTime(value)
  if (typeof value === 'boolean') return value ? 'TRUE' : 'FALSE'
  return String(value)
}

/** Expand settings for a table column: every column, with the column's name as prefix (Power Query's default). */
function expandSettings(table: Column | undefined): Partial<StepBody> {
  return table ? { column: table.name, columns: (table.fields ?? []).map((f) => f.name), prefix: table.name } : {}
}

interface Menu {
  column: string
  x: number
  y: number
}

export function QueryEditorView({ editor }: { editor: QueryEditor }) {
  useSyncExternalStore(editor.subscribe, editor.getVersion)
  const { state, controller } = editor
  const { draft, preview, selected } = state
  const [menu, setMenu] = useState<Menu | null>(null)
  const [renaming, setRenaming] = useState<string | null>(null)
  const [dragging, setDragging] = useState<string | null>(null)
  const dialog = useRef<HTMLDivElement>(null)

  useEffect(() => {
    dialog.current?.focus()
  }, [])

  const columns = preview?.columns ?? []
  const compiled = preview?.compiled ?? null
  const stepResult = (id: string) => compiled?.steps.find((s) => s.id === id) ?? null
  const queryName = (id: string) => (id === draft.id ? draft.name : controller.refName(id))
  // Queries and tables a merge or append can read (data tables are listed once DuckDB answers).
  const [targets, setTargets] = useState<CombineTarget[]>([])
  const formType = state.form?.type
  useEffect(() => {
    if (formType !== 'merge' && formType !== 'append') return
    let live = true
    void combineTargets(controller, draft.id).then((t) => live && setTargets(t), () => live && setTargets([]))
    return () => {
      live = false
    }
  }, [formType, controller, draft.id])
  const selectedStep: Step | null = selected >= 0 ? draft.steps[selected] ?? null : null
  const picked = state.columns

  const add = (body: StepBody) => {
    setMenu(null)
    editor.addStep(body)
  }
  const form = (type: StepType, initial?: Partial<StepBody>) => {
    setMenu(null)
    editor.openForm({ type, initial })
  }
  const forColumns = (column?: string) => (column && !picked.includes(column) ? [column] : picked.length ? picked : column ? [column] : [])

  const byExample = (mode: 'replace' | 'add', column?: string) => {
    setMenu(null)
    const columns = mode === 'replace' ? (column ? [column] : picked.slice(0, 1)) : column && !picked.includes(column) ? [column] : picked.length ? picked : column ? [column] : []
    const fallback = columns.length ? columns : preview?.columns.find((c) => c.kind === 'text')?.name ?? preview?.columns[0]?.name
    const problem = editor.openByExample(mode, Array.isArray(fallback) ? fallback : fallback ? [fallback] : [])
    if (problem) window.alert(problem)
  }

  const onKeyDown = (event: React.KeyboardEvent) => {
    if (state.form || state.loadDialog || state.byExample) return
    const mod = event.metaKey || event.ctrlKey
    if (mod && event.key.toLowerCase() === 'z') {
      event.preventDefault()
      event.stopPropagation()
      if (event.shiftKey) editor.redo()
      else editor.undo()
    } else if (mod && event.key.toLowerCase() === 'y') {
      event.preventDefault()
      event.stopPropagation()
      editor.redo()
    } else if (event.key === 'Escape') {
      if (menu) setMenu(null)
    }
  }

  const close = () => {
    if (editor.canUndo() && !window.confirm('Discard the changes to this query?')) return
    editor.close()
  }
  // Esc from anywhere (focus may still be on the grid): first closes an open column menu, then the editor.
  useEscapeToClose(() => (menu ? setMenu(null) : state.byExample ? editor.closeByExample() : close()), !state.form && !state.loadDialog)

  const toolbar: Array<{ label: string; title: string; run(): void; disabled?: boolean } | 'sep'> = [
    { label: 'Choose Columns', title: 'Keep only some columns', run: () => form('keepColumns') },
    { label: 'Remove Columns', title: 'Remove the selected columns', run: () => (picked.length ? add({ type: 'removeColumns', columns: picked }) : form('removeColumns')) },
    { label: 'Keep Top Rows', title: 'Keep the first rows', run: () => form('keepRows', { mode: 'top' }) },
    { label: 'Keep Bottom Rows', title: 'Keep the last rows', run: () => form('keepRows', { mode: 'bottom' }) },
    { label: 'Remove Duplicates', title: 'Keep the first row of each combination of the selected columns (all columns when none is selected)', run: () => add({ type: 'removeDuplicates', columns: picked }) },
    'sep',
    { label: 'Sort', title: 'Sort rows', run: () => form('sort') },
    { label: 'Filter Rows', title: 'Keep rows that match conditions', run: () => form('filter') },
    { label: 'Group By', title: 'Group rows and aggregate', run: () => form('groupBy') },
    { label: 'Unpivot', title: 'Turn the selected columns into attribute/value rows', run: () => form('unpivot') },
    { label: 'Pivot', title: 'Turn values of a column into columns', run: () => form('pivot') },
    'sep',
    { label: 'Split Column', title: 'Split a text column by a delimiter or a number of characters', run: () => form('split') },
    { label: 'Merge Columns', title: 'Join several columns into one text column', run: () => form('mergeColumns') },
    { label: 'Replace Values', title: 'Replace values in columns', run: () => form('replace') },
    { label: 'Add Column', title: 'Add a column from a formula', run: () => form('addColumn') },
    { label: 'Parse Amount', title: 'Read bank amounts ("(1,234.56)", "12.00 DR", money in/out columns) as signed numbers', run: () => form('amount') },
    { label: 'Categorise', title: 'Add a category column from rules (contains, starts with, equals, regex, amount range)', run: () => form('categorise') },
    'sep',
    { label: 'Clean by Example', title: 'Type what the selected column should look like for a few rows; the steps that do it are worked out for you', run: () => byExample('replace'), disabled: !preview || !!preview.error },
    { label: 'Column from Examples', title: 'Add a column from examples of what it should contain, computed from the selected columns', run: () => byExample('add'), disabled: !preview || !!preview.error },
    'sep',
    { label: 'Merge Queries', title: 'Join another query or table on matching columns (exact, ignoring case, or fuzzy)', run: () => form('merge') },
    { label: 'Merge as New', title: 'Save this query and make a new one that merges it with another query or table', run: () => void editor.combineAsNew('merge') },
    { label: 'Append Queries', title: 'Add the rows of other queries or tables below', run: () => form('append') },
    { label: 'Append as New', title: 'Save this query and make a new one that appends other queries or tables to it', run: () => void editor.combineAsNew('append') },
    { label: 'Expand', title: 'Open a table column (from a merge) into the columns you choose', run: () => form('expand', expandSettings(columns.find((c) => c.fields && picked.includes(c.name)) ?? columns.find((c) => c.fields))), disabled: !columns.some((c) => c.fields) },
  ]

  const rowCountText = preview && !preview.error
    ? `${columns.length} column${columns.length === 1 ? '' : 's'}, ${state.rowCount === null ? `${preview.rows.length >= 1000 ? 'counting rows…' : `${preview.rows.length} rows`}` : `${state.rowCount.toLocaleString()} row${state.rowCount === 1 ? '' : 's'}`}${state.rowCount !== null && state.rowCount > preview.rows.length ? ` (showing the first ${preview.rows.length.toLocaleString()})` : ''}`
    : ''
  const changeTypeErrors = selectedStep?.type === 'changeType' && state.conversionErrors
    ? selectedStep.changes.map((c, i) => ({ column: c.column, count: state.conversionErrors![i] ?? 0 })).filter((e) => e.count > 0)
    : []

  return (
    <div className="qe-overlay" onMouseDown={() => setMenu(null)}>
      <div className="qe-dialog" role="dialog" aria-modal="true" aria-label="Query Editor" tabIndex={-1} ref={dialog} onKeyDown={onKeyDown} onMouseDown={(e) => e.stopPropagation()} onClick={() => setMenu(null)}>
        <div className="qe-head">
          <strong>Query Editor</strong>
          <input className="qe-name" value={draft.name} onChange={(e) => editor.setName(e.target.value)} aria-label="Query name" />
          <span className="qe-muted">from {controller.sourceLabel(draft.source)}</span>
          <span className="qe-grow" />
          <button type="button" onClick={() => editor.undo()} disabled={!editor.canUndo()} title="Undo (Ctrl+Z)">Undo</button>
          <button type="button" onClick={() => editor.redo()} disabled={!editor.canRedo()} title="Redo (Ctrl+Shift+Z)">Redo</button>
          <button type="button" onClick={() => void editor.refreshPreview(true)} title="Read the source again and refresh the preview">Refresh Preview</button>
          <button type="button" onClick={close} aria-label="Close" title="Close without saving">×</button>
        </div>

        <div className="qe-toolbar" role="toolbar" aria-label="Transform">
          {toolbar.map((item, i) => (item === 'sep'
            ? <span key={i} className="qe-sep" />
            : <button type="button" key={item.label} title={item.title} disabled={item.disabled} onClick={item.run}>{item.label}</button>))}
        </div>

        <div className="qe-body">
          <aside className="qe-steps" aria-label="Applied Steps">
            <div className="qe-steps__title">Applied Steps</div>
            <ol>
              <li className={`qe-step${selected === -1 ? ' qe-step--on' : ''}${compiled?.sourceError ? ' qe-step--error' : ''}`} onClick={() => editor.select(-1)} title={compiled?.sourceError ?? controller.sourceLabel(draft.source)}>
                <span className="qe-step__name">Source</span>
                {compiled?.sourceError && <span className="qe-step__flag" aria-label="Error">!</span>}
              </li>
              {draft.steps.map((step, i) => {
                const result = stepResult(step.id)
                const error = result?.error
                return (
                  <li
                    key={step.id}
                    className={`qe-step${selected === i ? ' qe-step--on' : ''}${error ? ' qe-step--error' : ''}${result?.blocked && !error ? ' qe-step--blocked' : ''}${dragging === step.id ? ' qe-step--drag' : ''}`}
                    draggable={renaming !== step.id}
                    onDragStart={(e) => {
                      setDragging(step.id)
                      e.dataTransfer.effectAllowed = 'move'
                      e.dataTransfer.setData('text/plain', step.id)
                    }}
                    onDragEnd={() => setDragging(null)}
                    onDragOver={(e) => e.preventDefault()}
                    onDrop={(e) => {
                      e.preventDefault()
                      const id = e.dataTransfer.getData('text/plain') || dragging
                      setDragging(null)
                      if (id && id !== step.id) {
                        const rect = (e.currentTarget as HTMLElement).getBoundingClientRect()
                        editor.moveStep(id, e.clientY > rect.top + rect.height / 2 ? i + 1 : i)
                      }
                    }}
                    onClick={() => editor.select(i)}
                    onDoubleClick={() => setRenaming(step.id)}
                    title={error ?? describeStep(step, queryName)}
                  >
                    {renaming === step.id ? (
                      <input
                        autoFocus
                        defaultValue={stepName(step)}
                        onClick={(e) => e.stopPropagation()}
                        onBlur={(e) => {
                          editor.renameStep(step.id, e.target.value)
                          setRenaming(null)
                        }}
                        onKeyDown={(e) => {
                          e.stopPropagation()
                          if (e.key === 'Enter') (e.target as HTMLInputElement).blur()
                          if (e.key === 'Escape') setRenaming(null)
                        }}
                        aria-label="Step name"
                      />
                    ) : <span className="qe-step__name">{stepName(step)}</span>}
                    {error && <span className="qe-step__flag" aria-label="Error">!</span>}
                    <button type="button" className="qe-icon" title="Edit settings" aria-label={`Edit ${stepName(step)}`} onClick={(e) => { e.stopPropagation(); editor.select(i); editor.openForm({ type: step.type, initial: step, stepId: step.id }) }}>⚙</button>
                    <button type="button" className="qe-icon" title="Delete step" aria-label={`Delete ${stepName(step)}`} onClick={(e) => { e.stopPropagation(); editor.removeStep(step.id) }}>×</button>
                  </li>
                )
              })}
            </ol>
            <div className="qe-steps__hint">New steps go after the selected one. Drag to reorder; double-click to rename.</div>
          </aside>

          <section className={`qe-main${state.byExample ? ' qe-main--narrow' : ''}`}>
            <div className="qe-formula" title="The selected step's settings">
              <span className="qe-fx">fx</span>
              <span className="qe-formula__text">{selectedStep ? describeStep(selectedStep, queryName) : `Source: ${controller.sourceLabel(draft.source)}`}</span>
              {selectedStep && <button type="button" onClick={() => editor.openForm({ type: selectedStep.type, initial: selectedStep, stepId: selectedStep.id })}>Edit</button>}
            </div>
            {preview?.error && <div className="qe-banner qe-banner--error" role="alert">{preview.error}</div>}
            {changeTypeErrors.length > 0 && (
              <div className="qe-banner qe-banner--warn">
                {changeTypeErrors.map((e) => `${e.count.toLocaleString()} value${e.count === 1 ? '' : 's'} in "${e.column}" could not be converted (now blank)`).join('; ')}.
              </div>
            )}
            {state.message && <div className="qe-banner">{state.message}</div>}
            {selectedStep?.type === 'merge' && state.mergeReport && (
              <div className={`qe-banner${typeof state.mergeReport === 'string' ? ' qe-banner--error' : ''}`} data-testid="merge-report">
                {typeof state.mergeReport === 'string' ? state.mergeReport : <MatchSummary report={state.mergeReport} otherName={queryName(selectedStep.queryId)} />}
              </div>
            )}
            <div className={`qe-grid${state.loading ? ' qe-grid--loading' : ''}`}>
              <table>
                <thead>
                  <tr>
                    <th className="qe-rownum">#</th>
                    {columns.map((column) => {
                      const icon = typeIcon(column)
                      const on = picked.includes(column.name)
                      return (
                        <th
                          key={column.name}
                          className={on ? 'qe-col--on' : ''}
                          onClick={(e) => {
                            e.stopPropagation()
                            if (e.ctrlKey || e.metaKey) editor.selectColumns(on ? picked.filter((c) => c !== column.name) : [...picked, column.name])
                            else if (e.shiftKey && picked.length) {
                              const names = columns.map((c) => c.name)
                              const a = names.indexOf(picked[picked.length - 1])
                              const b = names.indexOf(column.name)
                              editor.selectColumns(names.slice(Math.min(a, b), Math.max(a, b) + 1))
                            } else editor.selectColumns([column.name])
                          }}
                        >
                          <span className="qe-type" title={icon.title}>{icon.label}</span>
                          <span className="qe-colname">{column.name}</span>
                          <button
                            type="button"
                            className="qe-icon"
                            aria-label={`Column ${column.name} menu`}
                            onClick={(e) => {
                              e.stopPropagation()
                              if (!picked.includes(column.name)) editor.selectColumns([column.name])
                              const rect = (e.currentTarget as HTMLElement).getBoundingClientRect()
                              setMenu({ column: column.name, x: rect.left, y: rect.bottom })
                            }}
                          >▾</button>
                        </th>
                      )
                    })}
                  </tr>
                </thead>
                <tbody>
                  {(preview?.rows ?? []).map((row, r) => (
                    <tr key={r}>
                      <td className="qe-rownum">{r + 1}</td>
                      {row.map((value, c) => {
                        const column = columns[c]
                        return <td key={c} className={`${value === null ? 'qe-null' : ''}${column?.kind === 'number' ? ' qe-num' : ''}${picked.includes(column?.name ?? '') ? ' qe-col--on' : ''}`}>{value === null ? 'null' : cellText(value, column)}</td>
                      })}
                    </tr>
                  ))}
                </tbody>
              </table>
              {!state.loading && preview && !preview.error && preview.rows.length === 0 && <div className="qe-empty">No rows.</div>}
              {state.loading && !preview && <div className="qe-empty">Loading…</div>}
            </div>
            <div className="qe-status">
              <span>{state.loading ? 'Running…' : rowCountText}</span>
              <span className="qe-grow" />
              <span className="qe-muted">Load to: {controller.destinationLabel(draft.destination)}</span>
            </div>
          </section>
          {state.byExample && <ByExamplePanel editor={editor} />}
        </div>

        <div className="qe-foot">
          <span className="qe-muted">Edits apply to this query only when you save or load it; Undo in the sheet reverts a save.</span>
          <span className="qe-grow" />
          <button type="button" onClick={close}>Cancel</button>
          <button type="button" onClick={() => editor.save()} disabled={state.busy}>Save</button>
          <button type="button" onClick={() => editor.openLoadDialog(true)} disabled={state.busy}>Close &amp; Load To…</button>
          <button type="button" className="qe-primary" disabled={state.busy} onClick={() => (draft.destination.kind === 'none' && state.isNew ? editor.openLoadDialog(true) : void editor.closeAndLoad())}>{state.busy ? 'Loading…' : 'Close & Load'}</button>
        </div>

        {menu && (
          <ColumnMenu
            menu={menu}
            table={columns.find((c) => c.name === menu.column && c.fields) ?? null}
            columns={forColumns(menu.column)}
            onClose={() => setMenu(null)}
            add={add}
            form={form}
            byExample={byExample}
          />
        )}

        {state.form && (
          <StepForm
            key={`${state.form.type}:${state.form.stepId ?? 'new'}`}
            type={state.form.type}
            initial={state.form.initial}
            editing={!!state.form.stepId}
            columns={editor.columnsBefore(state.form.stepId)}
            selected={picked}
            targets={targets}
            queryColumns={(ref) => refColumns(controller, ref)}
            matchPreview={(body) => editor.previewMerge(body, state.form?.stepId)}
            distinct={(column) => editor.distinct(column)}
            sample={preview?.rows ?? []}
            onCancel={() => editor.openForm(null)}
            onSubmit={(body) => {
              const request = state.form!
              editor.openForm(null)
              if (request.stepId) editor.updateStep(request.stepId, body)
              else editor.addStep(body)
            }}
          />
        )}

        {state.loadDialog && <LoadDialog editor={editor} />}
      </div>
    </div>
  )
}

function ColumnMenu({ menu, table, columns, onClose, add, form, byExample }: { menu: Menu; table: Column | null; columns: string[]; onClose(): void; add(body: StepBody): void; form(type: StepType, initial?: Partial<StepBody>): void; byExample(mode: 'replace' | 'add', column?: string): void }) {
  const [sub, setSub] = useState<'type' | 'transform' | null>(null)
  const one = columns.length === 1
  const label = one ? `"${columns[0]}"` : `${columns.length} columns`
  const item = (text: string, run: () => void, title?: string): ReactNode => <MenuItem label={text} description={title} onClick={(e) => { e.stopPropagation(); run() }} />
  const style = { left: Math.min(menu.x, window.innerWidth - 240), top: Math.min(menu.y, window.innerHeight - 420) }
  return (
    <div className="qe-menu" role="menu" style={style} onClick={(e) => e.stopPropagation()} onMouseDown={(e) => e.stopPropagation()}>
      <div className="qe-menu__title">{label}</div>
      {table && item('Expand…', () => form('expand', expandSettings(table)), 'Open this table column into the columns you choose')}
      {table && <hr />}
      {item('Sort Ascending', () => add({ type: 'sort', keys: columns.map((column) => ({ column })) }))}
      {item('Sort Descending', () => add({ type: 'sort', keys: columns.map((column) => ({ column, descending: true })) }))}
      {item('Filter…', () => form('filter', { group: { join: 'and', items: [{ column: columns[0], op: 'equals', value: '' }] } }))}
      <hr />
      {item('Remove', () => add({ type: 'removeColumns', columns }))}
      {item('Remove Other Columns', () => add({ type: 'keepColumns', columns }))}
      {one && item('Rename…', () => form('rename', { renames: [{ from: columns[0], to: columns[0] }] }))}
      {item('Move to Front', () => add({ type: 'reorderColumns', columns }))}
      <button type="button" role="menuitem" aria-haspopup="menu" onClick={(e) => { e.stopPropagation(); setSub(sub === 'type' ? null : 'type') }}>Change Type ▸</button>
      {sub === 'type' && <div className="qe-menu__sub">{TARGET_TYPES.map((t: TargetType) => <span key={t}>{item(TARGET_TYPE_LABELS[t], () => add({ type: 'changeType', changes: columns.map((column) => ({ column, to: t })) }))}</span>)}{item('Using locale…', () => form('changeType', { changes: columns.map((column) => ({ column, to: 'number' as TargetType })) }))}</div>}
      <button type="button" role="menuitem" aria-haspopup="menu" onClick={(e) => { e.stopPropagation(); setSub(sub === 'transform' ? null : 'transform') }}>Transform ▸</button>
      {sub === 'transform' && <div className="qe-menu__sub">{TEXT_TRANSFORMS.map((t) => <span key={t}>{item(TEXT_TRANSFORM_LABELS[t], () => add({ type: 'transform', columns, op: t }))}</span>)}</div>}
      <hr />
      {one && item('Split Column…', () => form('split', { column: columns[0] }))}
      {one && item('Extract Text…', () => form('extract', { column: columns[0] }), 'First/last characters, text before/after/between delimiters, a part, digits or initials')}
      {!one && item('Merge Columns…', () => form('mergeColumns', { columns }))}
      {item('Replace Values…', () => form('replace', { columns }))}
      {one && item('Clean by Example…', () => byExample('replace', columns[0]), 'Type what this column should look like for a few rows')}
      {item('Add Column from Examples…', () => byExample('add', menu.column), 'A new column from examples of what it should contain')}
      {item('Fill Down', () => add({ type: 'fill', columns, direction: 'down' }))}
      {item('Fill Up', () => add({ type: 'fill', columns, direction: 'up' }))}
      <hr />
      {item('Group By…', () => form('groupBy', { keys: columns }))}
      {item('Remove Duplicates', () => add({ type: 'removeDuplicates', columns }))}
      {item('Unpivot Columns', () => add({ type: 'unpivot', columns, mode: 'selected', attribute: 'Attribute', value: 'Value' }))}
      {item('Unpivot Other Columns', () => add({ type: 'unpivot', columns, mode: 'other', attribute: 'Attribute', value: 'Value' }))}
      {one && item('Pivot Column…', () => form('pivot', { column: columns[0] }))}
      {item('Add Column…', () => form('addColumn', { expression: one ? `[${columns[0].replace(/]/g, ']]')}]` : '' }))}
      <hr />
      {item('Close', onClose)}
    </div>
  )
}

function LoadDialog({ editor }: { editor: QueryEditor }) {
  const { controller, state } = editor
  const sheets = controller.sheets()
  const current = state.draft.destination
  const [kind, setKind] = useState<QueryDestination['kind']>(current.kind === 'none' && state.isNew ? 'sheet' : current.kind)
  const [sheetId, setSheetId] = useState(current.kind === 'sheet' ? current.sheetId : '__new__')
  const [cell, setCell] = useState(current.kind === 'sheet' ? a1(current.row, current.column) : 'A1')
  const [table, setTable] = useState(current.kind === 'sheet' ? current.table : true)
  const [name, setName] = useState(current.kind === 'duckdb' ? current.table : state.draft.name.replace(/[^A-Za-z0-9_]+/g, '_').replace(/^[^A-Za-z_]+/, '').toLowerCase() || 'query_result')
  const [withSource, setWithSource] = useState(state.draft.loadOptions?.refreshWithSource !== false)
  const [error, setError] = useState<string | null>(null)

  const load = async () => {
    let destination: QueryDestination
    if (kind === 'sheet') {
      const parsed = parseA1(cell)
      if (!parsed) return setError('Enter a cell like A1.')
      let target = sheetId
      if (target === '__new__') {
        const created = controller.newSheet(state.draft.name)
        if (!created) return setError('Could not add a sheet.')
        target = created
      }
      destination = { kind: 'sheet', sheetId: target, row: parsed.row, column: parsed.column, table }
    } else if (kind === 'duckdb') destination = { kind: 'duckdb', table: name.trim() }
    else destination = { kind: 'none' }
    editor.setDestination(destination, withSource)
    editor.openLoadDialog(false)
    await editor.closeAndLoad()
  }

  return (
    <div className="qe-modal" role="dialog" aria-modal="true" aria-label="Load To" onKeyDown={(e) => e.key === 'Escape' && editor.openLoadDialog(false)}>
      <form className="qe-form" onSubmit={(e) => { e.preventDefault(); void load() }}>
        <h3>Load "{state.draft.name}" to</h3>
        <div className="qe-form__body">
          <label className="qe-inline"><input type="radio" checked={kind === 'sheet'} onChange={() => setKind('sheet')} />Cells in a sheet</label>
          {kind === 'sheet' && (
            <div className="qe-indent">
              <div className="qe-row">
                <select value={sheetId} onChange={(e) => setSheetId(e.target.value)} aria-label="Sheet">
                  <option value="__new__">New sheet</option>
                  {sheets.map((s) => <option key={s.id} value={s.id}>{s.name}</option>)}
                </select>
                <input value={cell} onChange={(e) => setCell(e.target.value)} aria-label="Top-left cell" size={8} />
              </div>
              <label className="qe-inline"><input type="checkbox" checked={table} onChange={(e) => setTable(e.target.checked)} />As a table (filter buttons)</label>
            </div>
          )}
          <label className="qe-inline"><input type="radio" checked={kind === 'duckdb'} onChange={() => setKind('duckdb')} />A data table (DuckDB: for SQL(), pivots and big results)</label>
          {kind === 'duckdb' && <div className="qe-indent"><input value={name} onChange={(e) => setName(e.target.value)} aria-label="Data table name" /></div>}
          <label className="qe-inline"><input type="radio" checked={kind === 'none'} onChange={() => setKind('none')} />Only create the query (other queries can use it)</label>
          <label className="qe-inline"><input type="checkbox" checked={withSource} onChange={(e) => setWithSource(e.target.checked)} />Refresh when its data connection refreshes</label>
          {error && <div className="qe-error">{error}</div>}
        </div>
        <div className="qe-form__buttons">
          <button type="button" onClick={() => editor.openLoadDialog(false)}>Cancel</button>
          <button type="submit" className="qe-primary">Load</button>
        </div>
      </form>
    </div>
  )
}

function a1(row: number, column: number): string {
  let letters = ''
  for (let n = column + 1; n > 0; n = Math.floor((n - 1) / 26)) letters = String.fromCharCode(65 + ((n - 1) % 26)) + letters
  return `${letters}${row + 1}`
}

function parseA1(text: string): { row: number; column: number } | null {
  const m = /^\s*\$?([A-Za-z]{1,3})\$?(\d{1,7})\s*$/.exec(text)
  if (!m) return null
  let column = 0
  for (const ch of m[1].toUpperCase()) column = column * 26 + (ch.charCodeAt(0) - 64)
  const row = Number(m[2])
  if (row < 1) return null
  return { row: row - 1, column: column - 1 }
}
