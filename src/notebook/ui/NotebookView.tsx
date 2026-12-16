/**
 * The notebook page: a document over the grid area. Read mode shows the
 * document; edit mode adds per-block tools (move up/down, edit, delete), "+"
 * inserters between blocks and in-place editors. Keyboard: Tab to a block,
 * Enter edits it, Esc stops editing, Alt+Up/Down moves it, Ctrl/Cmd+Z undoes.
 *
 * Each block subscribes to its own live result, so a recalculation re-renders
 * only the blocks whose values changed.
 */
import { type KeyboardEvent as ReactKeyboardEvent, type ReactNode, useEffect, useId, useRef, useState, useSyncExternalStore } from 'react'
import { getUiSettings, subscribeUiSettings } from '../../app/ui-settings'
import { CHART_LABELS } from '../../charts/catalog'
import type { NotebookController } from '../controller'
import type { BlockResult } from '../live'
import { type Block, BLOCK_LABELS, BLOCK_TYPES, type BlockType, NOTEBOOK_CHART_TYPES, type Notebook } from '../model'
import type { CellView, TableView } from '../resolve'
import { FORMAT_PRESETS } from '../values'
import { hasRefError } from '../../refs/mover'
import { ChartView } from './ChartView'
import { NotebookMarkdown } from './Markdown'

function useController(controller: NotebookController): void {
  useSyncExternalStore(controller.subscribe, controller.getVersion)
}

function useResult(controller: NotebookController, blockId: string): BlockResult | undefined {
  return useSyncExternalStore((listener) => controller.live.subscribeBlock(blockId, listener), () => controller.live.result(blockId))
}

// ------------------------------------------------------------------ page

export function NotebookView({ controller }: { controller: NotebookController }) {
  useController(controller)
  const { ui } = controller
  const notebook = controller.current()
  const picking = ui.state.picking
  const pageRef = useRef<HTMLDivElement>(null)

  // Focus the block that was just moved, inserted or left.
  useEffect(() => {
    const id = controller.focusBlock
    if (!id || controller.editing === id) return
    controller.focusBlock = null
    const element = pageRef.current?.querySelector<HTMLElement>(`[data-block-id="${CSS.escape(id)}"]`)
    element?.focus()
  })

  const onKeyDown = (event: ReactKeyboardEvent) => {
    const target = event.target as HTMLElement
    const typing = !!target.closest('input, textarea, select')
    if ((event.metaKey || event.ctrlKey) && !event.altKey && event.key.toLowerCase() === 'z' && !typing) {
      event.preventDefault()
      if (event.shiftKey) controller.redo()
      else controller.undo()
    }
    // Keys typed here belong to the page, not to the grid underneath.
    event.stopPropagation()
  }

  return (
    <section
      className={`nb-host${picking ? ' nb-host--picking' : ''}`}
      role="region"
      aria-label={notebook ? `Notebook: ${notebook.title}` : 'Notebook'}
      aria-hidden={picking ? true : undefined}
      data-mode={ui.state.mode}
      onKeyDown={onKeyDown}
      onContextMenu={(event) => event.stopPropagation()}
    >
      <Toolbar controller={controller} notebook={notebook} />
      <div className="nb-scroll" ref={pageRef}>
        {notebook ? <Page controller={controller} notebook={notebook} /> : <EmptyState controller={controller} />}
      </div>
      {controller.status && (
        <div className={`nb-status nb-status--${controller.status.kind}`} role="status">
          <span>{controller.status.text}</span>
          <button type="button" className="nb-link" onClick={() => { controller.status = null; controller.changed() }}>Dismiss</button>
        </div>
      )}
    </section>
  )
}

/** Shown over the grid while the user selects a range for a block. */
export function PickBar({ controller }: { controller: NotebookController }) {
  useController(controller)
  if (!controller.ui.state.picking) return null
  return (
    <div className="nb-pickbar" role="dialog" aria-label="Pick a range">
      <span>Select the cells on any sheet, then choose Use selection.</span>
      <button type="button" className="nb-button nb-button--primary" onClick={() => controller.finishPick(true)}>Use selection</button>
      <button type="button" className="nb-button" onClick={() => controller.finishPick(false)}>Cancel</button>
    </div>
  )
}

function EmptyState({ controller }: { controller: NotebookController }) {
  return (
    <div className="nb-page nb-empty">
      <h1>Notebooks</h1>
      <p>A notebook is a page inside this workbook that mixes text with live values, tables and charts. It stays up to date as the cells change, and exports as a web page, PDF or Markdown.</p>
      <button type="button" className="nb-button nb-button--primary" onClick={() => controller.createNotebook()}>New notebook</button>
    </div>
  )
}

function Toolbar({ controller, notebook }: { controller: NotebookController; notebook: Notebook | null }) {
  const notebooks = controller.notebooks()
  const mode = controller.ui.state.mode
  const selectId = useId()
  const [confirmDelete, setConfirmDelete] = useState(false)
  return (
    <div className="nb-toolbar" role="toolbar" aria-label="Notebook">
      {notebooks.length > 0 && (
        <>
          <label htmlFor={selectId} className="nb-toolbar__label">Notebook</label>
          <select id={selectId} className="nb-input nb-select" value={notebook?.id ?? ''} onChange={(event) => controller.select(event.target.value)}>
            {notebooks.map((n) => <option key={n.id} value={n.id}>{n.title}</option>)}
          </select>
          <button type="button" className="nb-button" onClick={() => controller.createNotebook()}>New</button>
          {confirmDelete
            ? (
              <span className="nb-confirm" role="group" aria-label="Delete this notebook?">
                <span>Delete “{notebook?.title}”?</span>
                <button type="button" className="nb-button nb-button--danger" onClick={() => { setConfirmDelete(false); controller.deleteNotebook() }}>Delete</button>
                <button type="button" className="nb-button" onClick={() => setConfirmDelete(false)}>Keep</button>
              </span>
            )
            : <button type="button" className="nb-button" onClick={() => setConfirmDelete(true)}>Delete…</button>}
          <span className="nb-toolbar__sep" />
          <div className="nb-segmented" role="radiogroup" aria-label="Mode">
            <button type="button" role="radio" aria-checked={mode === 'read'} className={mode === 'read' ? 'is-on' : ''} onClick={() => controller.setMode('read')}>Read</button>
            <button type="button" role="radio" aria-checked={mode === 'edit'} className={mode === 'edit' ? 'is-on' : ''} onClick={() => controller.setMode('edit')}>Edit</button>
          </div>
          <ExportMenu controller={controller} />
        </>
      )}
      <span className="nb-toolbar__grow" />
      <button type="button" className="nb-button" onClick={() => controller.ui.close()} title="Back to the sheet (or click a sheet tab)">Back to sheet</button>
    </div>
  )
}

function ExportMenu({ controller }: { controller: NotebookController }) {
  const [open, setOpen] = useState(false)
  const menuId = useId()
  const wrap = useRef<HTMLDivElement>(null)
  useEffect(() => {
    if (!open) return
    const close = (event: MouseEvent) => {
      if (!wrap.current?.contains(event.target as Node)) setOpen(false)
    }
    document.addEventListener('mousedown', close)
    wrap.current?.querySelector<HTMLElement>('[role=menuitem]')?.focus()
    return () => document.removeEventListener('mousedown', close)
  }, [open])
  const run = (kind: 'html' | 'pdf' | 'md') => {
    setOpen(false)
    void controller.export(kind)
  }
  const onKeyDown = (event: ReactKeyboardEvent) => {
    if (event.key === 'Escape') {
      setOpen(false)
      wrap.current?.querySelector<HTMLElement>('button')?.focus()
    } else if (event.key === 'ArrowDown' || event.key === 'ArrowUp') {
      event.preventDefault()
      const items = [...(wrap.current?.querySelectorAll<HTMLElement>('[role=menuitem]') ?? [])]
      const at = items.indexOf(document.activeElement as HTMLElement)
      items[(at + (event.key === 'ArrowDown' ? 1 : -1) + items.length) % items.length]?.focus()
    }
  }
  return (
    <div className="nb-menu-wrap" ref={wrap} onKeyDown={onKeyDown}>
      <button type="button" className="nb-button" aria-haspopup="menu" aria-expanded={open} aria-controls={open ? menuId : undefined} onClick={() => setOpen(!open)}>Export notebook ▾</button>
      {open && (
        <div className="nb-menu" role="menu" id={menuId} aria-label="Export notebook">
          <button type="button" role="menuitem" onClick={() => run('html')}>Web page (.html)</button>
          <button type="button" role="menuitem" onClick={() => run('pdf')}>PDF (.pdf)</button>
          <button type="button" role="menuitem" onClick={() => run('md')}>Markdown (.md)</button>
          <button type="button" role="menuitem" onClick={() => { setOpen(false); void controller.exportOffice('pptx') }}>PowerPoint (.pptx)</button>
          <button type="button" role="menuitem" onClick={() => { setOpen(false); void controller.exportOffice('docx') }}>Word (.docx)</button>
          <button type="button" role="menuitem" onClick={() => { setOpen(false); controller.openBoardPack('pdf') }}>Board pack (PDF)…</button>
          <button type="button" role="menuitem" onClick={() => { setOpen(false); controller.openBoardPack('docx') }}>Board pack (Word)…</button>
        </div>
      )}
    </div>
  )
}

function Page({ controller, notebook }: { controller: NotebookController; notebook: Notebook }) {
  const editMode = controller.ui.state.mode === 'edit'
  const [title, setTitle] = useState(notebook.title)
  useEffect(() => setTitle(notebook.title), [notebook.title])
  const total = notebook.blocks.length
  return (
    <article className="nb-page" aria-label={notebook.title}>
      {editMode
        ? <input className="nb-title-input" aria-label="Notebook title" value={title} onChange={(e) => setTitle(e.target.value)} onBlur={() => controller.rename(title)} onKeyDown={(e) => { if (e.key === 'Enter') (e.target as HTMLInputElement).blur() }} />
        : <h1 className="nb-title">{notebook.title}</h1>}
      {editMode && <Inserter controller={controller} index={0} />}
      {notebook.blocks.map((block, i) => (
        <div key={block.id}>
          <BlockShell controller={controller} block={block} index={i} total={total} editMode={editMode} />
          {editMode && <Inserter controller={controller} index={i + 1} />}
        </div>
      ))}
      {!total && <p className="nb-hint">This notebook is empty. {editMode ? 'Use + to add text, a live value, a table or a chart.' : 'Switch to Edit to add blocks.'}</p>}
    </article>
  )
}

function Inserter({ controller, index }: { controller: NotebookController; index: number }) {
  const [open, setOpen] = useState(false)
  const menuId = useId()
  const wrap = useRef<HTMLDivElement>(null)
  useEffect(() => {
    if (!open) return
    wrap.current?.querySelector<HTMLElement>('[role=menuitem]')?.focus()
    const close = (event: MouseEvent) => {
      if (!wrap.current?.contains(event.target as Node)) setOpen(false)
    }
    document.addEventListener('mousedown', close)
    return () => document.removeEventListener('mousedown', close)
  }, [open])
  const onKeyDown = (event: ReactKeyboardEvent) => {
    if (event.key === 'Escape') {
      event.preventDefault()
      setOpen(false)
      wrap.current?.querySelector<HTMLElement>('.nb-inserter__button')?.focus()
    } else if (event.key === 'ArrowDown' || event.key === 'ArrowUp') {
      event.preventDefault()
      const items = [...(wrap.current?.querySelectorAll<HTMLElement>('[role=menuitem]') ?? [])]
      const at = items.indexOf(document.activeElement as HTMLElement)
      items[(at + (event.key === 'ArrowDown' ? 1 : -1) + items.length) % items.length]?.focus()
    }
  }
  return (
    <div className={`nb-inserter${open ? ' nb-inserter--open' : ''}`} ref={wrap} onKeyDown={onKeyDown}>
      <button type="button" className="nb-inserter__button" aria-label={`Insert a block at position ${index + 1}`} title="Insert a block here" aria-haspopup="menu" aria-expanded={open} aria-controls={open ? menuId : undefined} onClick={() => setOpen(!open)}>+</button>
      {open && (
        <div className="nb-menu nb-menu--types" role="menu" id={menuId} aria-label="Block type">
          {BLOCK_TYPES.map((t) => (
            <button key={t.type} type="button" role="menuitem" onClick={() => { setOpen(false); controller.insert(t.type, index) }}>
              <span className="nb-menu__title">{t.label}</span>
              <span className="nb-menu__desc">{t.description}</span>
            </button>
          ))}
        </div>
      )}
    </div>
  )
}

// ------------------------------------------------------------------ one block

function BlockShell({ controller, block, index, total, editMode }: { controller: NotebookController; block: Block; index: number; total: number; editMode: boolean }) {
  const editing = editMode && controller.editing === block.id
  const label = `${BLOCK_LABELS[block.type]} block, ${index + 1} of ${total}`
  const onKeyDown = (event: ReactKeyboardEvent<HTMLDivElement>) => {
    if (!editMode || event.target !== event.currentTarget) return
    if (event.altKey && (event.key === 'ArrowUp' || event.key === 'ArrowDown')) {
      event.preventDefault()
      controller.move(block.id, event.key === 'ArrowUp' ? -1 : 1)
    } else if (event.key === 'Enter' && block.type !== 'divider') {
      event.preventDefault()
      controller.startEditing(block.id)
    }
  }
  return (
    <div
      className={`nb-block nb-block--${block.type}${editing ? ' nb-block--editing' : ''}`}
      data-block-id={block.id}
      data-block-type={block.type}
      role="group"
      aria-label={label}
      tabIndex={editMode ? 0 : undefined}
      onKeyDown={onKeyDown}
      onDoubleClick={(event) => {
        if (editMode && !editing && block.type !== 'divider' && !(event.target as HTMLElement).closest('a, button, input, textarea, select')) controller.startEditing(block.id)
      }}
    >
      {editMode && !editing && (
        <div className="nb-block__tools">
          <span className="nb-block__kind" aria-hidden="true">{BLOCK_LABELS[block.type]}</span>
          <button type="button" className="nb-tool" aria-label={`Move ${BLOCK_LABELS[block.type].toLowerCase()} block up`} title="Move up (Alt+Up)" disabled={index === 0} onClick={() => controller.move(block.id, -1)}>↑</button>
          <button type="button" className="nb-tool" aria-label={`Move ${BLOCK_LABELS[block.type].toLowerCase()} block down`} title="Move down (Alt+Down)" disabled={index === total - 1} onClick={() => controller.move(block.id, 1)}>↓</button>
          {block.type !== 'divider' && <button type="button" className="nb-tool" aria-label={`Edit ${BLOCK_LABELS[block.type].toLowerCase()} block`} title="Edit (Enter)" onClick={() => controller.startEditing(block.id)}>Edit</button>}
          <button type="button" className="nb-tool nb-tool--danger" aria-label={`Delete ${BLOCK_LABELS[block.type].toLowerCase()} block`} title="Delete (Undo brings it back)" onClick={() => controller.remove(block.id)}>Delete</button>
        </div>
      )}
      {editing ? <BlockEditor controller={controller} block={block} /> : <BlockContent controller={controller} block={block} editMode={editMode} />}
    </div>
  )
}

function BlockContent({ controller, block, editMode }: { controller: NotebookController; block: Block; editMode: boolean }) {
  const result = useResult(controller, block.id)
  const error = result?.kind === 'error' ? <p className="nb-error" role="note">{result.message}</p> : null
  const placeholder = (text: string) => (editMode ? <p className="nb-hint">{text}</p> : null)
  switch (block.type) {
    case 'text':
      return block.text.trim() ? <NotebookMarkdown text={block.text} values={result?.kind === 'text' ? result.values : undefined} /> : placeholder('Empty text block. Press Enter to write.')
    case 'callout':
      return (
        <div className={`nb-callout nb-callout--${block.tone}`} role="note" aria-label={block.tone === 'warning' ? 'Warning' : 'Note'}>
          {block.text.trim() ? <NotebookMarkdown text={block.text} values={result?.kind === 'text' ? result.values : undefined} /> : <p className="nb-hint">Empty callout.</p>}
        </div>
      )
    case 'divider':
      return <hr className="nb-divider" />
    case 'formula': {
      if (!block.formula.trim()) return placeholder('No formula yet. Press Enter to add one.')
      const value = result?.kind === 'value' ? result.value : null
      return (
        <div className="nb-value">
          <div className="nb-value__label">{block.label || block.formula}</div>
          <div className={`nb-value__number nb-value__number--${value?.kind ?? 'pending'}`} data-value>{value ? value.text : '…'}</div>
        </div>
      )
    }
    case 'range':
    case 'pivot':
    case 'query': {
      const empty = block.type === 'range' ? !block.ref.trim() : block.type === 'pivot' ? !block.pivotId : !block.queryId
      if (empty) return placeholder(block.type === 'range' ? 'No range yet. Press Enter to choose one.' : `No ${block.type === 'pivot' ? 'pivot table' : 'query'} chosen yet.`)
      if (block.type === 'range' && hasRefError(block.ref)) return <LostReference controller={controller} block={block} />
      if (error) return error
      return result?.kind === 'table' ? <TableBlock controller={controller} blockId={block.id} table={result.table} title={block.title} /> : <p className="nb-hint">Reading…</p>
    }
    case 'chart': {
      if (!block.chartId && !block.ref.trim()) return placeholder('No chart yet. Press Enter to choose a chart or a range.')
      if (!block.chartId && hasRefError(block.ref)) return <LostReference controller={controller} block={block} />
      if (error) return error
      if (result?.kind !== 'chart') return <p className="nb-hint">Drawing…</p>
      const title = block.title || result.spec.title || `${CHART_LABELS[result.spec.type]} chart`
      return (
        <figure className="nb-figure">
          <ChartView unitId={controller.unitId()} spec={result.spec} data={result.data} height={block.height} label={`Chart: ${title}`} />
          {block.title && <figcaption>{block.title}</figcaption>}
        </figure>
      )
    }
  }
}

/** A range or chart block whose cells (or sheet) were deleted: Excel's #REF!, with a way to choose new cells. */
function LostReference({ controller, block }: { controller: NotebookController; block: Extract<Block, { type: 'range' | 'chart' }> }) {
  return (
    <div className="nb-ref-lost" role="note" data-ref-lost>
      <span className="nb-ref-lost__code">#REF!</span>
      <span className="nb-ref-lost__text">The cells this block showed were deleted ({block.ref}).</span>
      <button type="button" className="nb-button" onClick={() => controller.startPick(block.id, (ref) => controller.update(block.id, block.type === 'chart' ? { chartId: '', ref } : { ref }))}>Pick range…</button>
    </div>
  )
}

function cellStyle(cell: CellView): React.CSSProperties | undefined {
  if (!cell.color && !cell.fill && !cell.bold && !cell.italic && !cell.align) return undefined
  return {
    // Colours were checked (safeCssColor) when the cells were read.
    color: cell.color,
    background: cell.fill,
    fontWeight: cell.bold ? 700 : undefined,
    fontStyle: cell.italic ? 'italic' : undefined,
    textAlign: cell.align,
  }
}

function TableBlock({ controller, blockId, table, title }: { controller: NotebookController; blockId: string; table: TableView; title: string }) {
  const [head, ...body] = table.header ? table.rows : [null, ...table.rows]
  const shown = table.rows.length
  return (
    <div className="nb-table-block">
      <div className="nb-table-wrap" tabIndex={0} role="region" aria-label={title || table.source}>
        <table className="nb-table nb-table--cells">
          <caption>{title || table.source}</caption>
          {head && <thead><tr>{head.map((cell, i) => <th key={i} scope="col" className={`nb-cell--${cell.kind}`} style={cellStyle(cell)}>{cell.text}</th>)}</tr></thead>}
          <tbody>
            {body.map((row, r) => <tr key={r}>{(row ?? []).map((cell, c) => <td key={c} className={`nb-cell--${cell.kind}`} style={cellStyle(cell)}>{cell.text}</td>)}</tr>)}
          </tbody>
        </table>
      </div>
      {table.totalRows > shown && (
        <p className="nb-more">
          Showing {shown} of {table.totalRows} rows.{' '}
          <button type="button" className="nb-link" onClick={() => controller.showMore(blockId)}>Show more</button>
        </p>
      )}
    </div>
  )
}

// ------------------------------------------------------------------ editors

function Field({ label, children, hint }: { label: string; children: (id: string) => ReactNode; hint?: string }) {
  const id = useId()
  return (
    <div className="nb-field">
      <label htmlFor={id}>{label}</label>
      {children(id)}
      {hint && <span className="nb-field__hint">{hint}</span>}
    </div>
  )
}

function BlockEditor({ controller, block }: { controller: NotebookController; block: Block }) {
  const [draft, setDraft] = useState<Block>(block)
  const first = useRef<HTMLDivElement>(null)
  useEffect(() => {
    const field = first.current?.querySelector<HTMLElement>('textarea, input, select')
    field?.focus()
    // Continue writing at the end of the text.
    if (field instanceof HTMLTextAreaElement) field.setSelectionRange(field.value.length, field.value.length)
  }, [])
  const set = (patch: Partial<Block>) => setDraft((d) => ({ ...d, ...patch } as Block))
  const commit = () => {
    if (JSON.stringify(draft) !== JSON.stringify(block)) controller.update(block.id, draft)
    controller.stopEditing(block.id)
  }
  const cancel = () => controller.stopEditing(block.id)
  const onKeyDown = (event: ReactKeyboardEvent) => {
    if (event.key === 'Escape') {
      event.preventDefault()
      event.stopPropagation()
      commit()
    } else if (event.key === 'Enter' && (event.metaKey || event.ctrlKey)) {
      event.preventDefault()
      commit()
    }
  }
  const pick = (apply: (ref: string) => void) => controller.startPick(block.id, apply)

  let fields: ReactNode = null
  switch (draft.type) {
    case 'text':
    case 'callout':
      fields = <TextEditor controller={controller} draft={draft} set={set} />
      break
    case 'formula':
      fields = (
        <>
          <Field label="Label">{(id) => <input id={id} className="nb-input" value={draft.label} placeholder="Total revenue" onChange={(e) => set({ label: e.target.value })} />}</Field>
          <Field label="Formula" hint="Any formula: =SUM(Sales!B2:B100), =Revenue, =Table1[[#Totals],[Sales]]">{(id) => <input id={id} className="nb-input nb-input--mono" value={draft.formula} placeholder="=SUM(B2:B10)" spellCheck={false} onChange={(e) => set({ formula: e.target.value })} />}</Field>
          <Field label="Number format">{(id) => (
            <span className="nb-row">
              <select id={id} className="nb-input nb-select" value={FORMAT_PRESETS.some((p) => p.format === draft.format) ? draft.format : '__custom'} onChange={(e) => { if (e.target.value !== '__custom') set({ format: e.target.value }) }}>
                {FORMAT_PRESETS.map((p) => <option key={p.label} value={p.format}>{p.label}</option>)}
                <option value="__custom">Custom…</option>
              </select>
              <input className="nb-input nb-input--mono" aria-label="Custom number format" value={draft.format} placeholder="General" onChange={(e) => set({ format: e.target.value })} />
            </span>
          )}</Field>
        </>
      )
      break
    case 'range':
      fields = (
        <>
          <Field label="Range, table or name" hint="Sales!A1:D20, Table1, Table1[[Region]:[Sales]] or a defined name">{(id) => (
            <span className="nb-row">
              <input id={id} className="nb-input nb-input--mono" value={draft.ref} placeholder="Sheet1!A1:D10" spellCheck={false} onChange={(e) => set({ ref: e.target.value })} />
              <button type="button" className="nb-button" onClick={() => pick((ref) => set({ ref }))}>Pick range…</button>
            </span>
          )}</Field>
          <Field label="Title">{(id) => <input id={id} className="nb-input" value={draft.title} onChange={(e) => set({ title: e.target.value })} />}</Field>
          <Field label="Rows shown before Show more">{(id) => <input id={id} type="number" min={1} max={1000} className="nb-input nb-input--short" value={draft.maxRows} onChange={(e) => set({ maxRows: Number(e.target.value) || 1 })} />}</Field>
        </>
      )
      break
    case 'chart': {
      const charts = controller.charts()
      const fromSheet = !!draft.chartId || (!draft.ref && charts.length > 0)
      fields = (
        <>
          <fieldset className="nb-fieldset">
            <legend>Chart</legend>
            <label className="nb-radio"><input type="radio" name={`src-${block.id}`} checked={fromSheet} disabled={!charts.length} onChange={() => set({ chartId: charts[0]?.id ?? '', ref: '' })} /> A chart on a sheet</label>
            <label className="nb-radio"><input type="radio" name={`src-${block.id}`} checked={!fromSheet} onChange={() => set({ chartId: '' })} /> A new chart of a range</label>
          </fieldset>
          {fromSheet
            ? <Field label="Chart on a sheet">{(id) => (
              <select id={id} className="nb-input nb-select" value={draft.chartId} onChange={(e) => set({ chartId: e.target.value })}>
                {!charts.some((c) => c.id === draft.chartId) && <option value={draft.chartId}>{draft.chartId ? 'A chart that no longer exists' : 'Choose…'}</option>}
                {charts.map((c) => <option key={c.id} value={c.id}>{c.label}</option>)}
              </select>
            )}</Field>
            : (
              <>
                <Field label="Range">{(id) => (
                  <span className="nb-row">
                    <input id={id} className="nb-input nb-input--mono" value={draft.ref} placeholder="Sheet1!A1:C10" spellCheck={false} onChange={(e) => set({ ref: e.target.value })} />
                    <button type="button" className="nb-button" onClick={() => pick((ref) => set({ chartId: '', ref }))}>Pick range…</button>
                  </span>
                )}</Field>
                <Field label="Chart type">{(id) => (
                  <select id={id} className="nb-input nb-select" value={draft.chartType} onChange={(e) => set({ chartType: e.target.value as typeof draft.chartType })}>
                    {NOTEBOOK_CHART_TYPES.map((t) => <option key={t} value={t}>{CHART_LABELS[t]}</option>)}
                  </select>
                )}</Field>
              </>
            )}
          <Field label="Caption">{(id) => <input id={id} className="nb-input" value={draft.title} onChange={(e) => set({ title: e.target.value })} />}</Field>
          <Field label="Height (pixels)">{(id) => <input id={id} type="number" min={120} max={1200} step={20} className="nb-input nb-input--short" value={draft.height} onChange={(e) => set({ height: Number(e.target.value) || 320 })} />}</Field>
        </>
      )
      break
    }
    case 'pivot':
    case 'query': {
      const list = draft.type === 'pivot' ? controller.pivots() : controller.queries()
      const value = draft.type === 'pivot' ? draft.pivotId : draft.queryId
      const key = draft.type === 'pivot' ? 'pivotId' : 'queryId'
      fields = (
        <>
          <Field label={draft.type === 'pivot' ? 'PivotTable' : 'Query'} hint={list.length ? undefined : draft.type === 'pivot' ? 'This workbook has no pivot tables yet (Insert › PivotTable).' : 'This workbook has no queries yet (Data › Get & Transform Data).'}>{(id) => (
            <select id={id} className="nb-input nb-select" value={value} onChange={(e) => set({ [key]: e.target.value } as Partial<Block>)}>
              <option value="">Choose…</option>
              {list.map((item) => <option key={item.id} value={item.id}>{item.name}</option>)}
            </select>
          )}</Field>
          <Field label="Title">{(id) => <input id={id} className="nb-input" value={draft.title} onChange={(e) => set({ title: e.target.value })} />}</Field>
          <Field label="Rows shown before Show more">{(id) => <input id={id} type="number" min={1} max={1000} className="nb-input nb-input--short" value={draft.maxRows} onChange={(e) => set({ maxRows: Number(e.target.value) || 1 })} />}</Field>
        </>
      )
      break
    }
    case 'divider':
      break
  }

  return (
    <div className="nb-editor" ref={first} onKeyDown={onKeyDown} role="group" aria-label={`Editing ${BLOCK_LABELS[block.type].toLowerCase()} block`}>
      {fields}
      <div className="nb-editor__actions">
        <button type="button" className="nb-button nb-button--primary" onClick={commit}>Done</button>
        <button type="button" className="nb-button" onClick={cancel}>Cancel</button>
        <span className="nb-field__hint">Esc or Ctrl+Enter saves.</span>
      </div>
    </div>
  )
}

function TextEditor({ controller, draft, set }: { controller: NotebookController; draft: Extract<Block, { type: 'text' | 'callout' }>; set: (patch: Partial<Block>) => void }) {
  const [ask, setAsk] = useState('')
  const [proposal, setProposal] = useState<string | null>(null)
  const [busy, setBusy] = useState(false)
  const [problem, setProblem] = useState<string | null>(null)
  const aiOn = useAiEnabled()
  const runDraft = async () => {
    if (!ask.trim()) return
    setBusy(true)
    setProblem(null)
    try {
      setProposal(await controller.draft(ask, draft.text))
    } catch (error) {
      setProblem(error instanceof Error ? error.message : String(error))
    } finally {
      setBusy(false)
    }
  }
  return (
    <>
      {draft.type === 'callout' && (
        <Field label="Kind">{(id) => (
          <select id={id} className="nb-input nb-select" value={draft.tone} onChange={(e) => set({ tone: e.target.value as 'info' | 'warning' })}>
            <option value="info">Info</option>
            <option value="warning">Warning</option>
          </select>
        )}</Field>
      )}
      <div className="nb-split">
        <Field label="Markdown" hint="# Heading, **bold**, *italic*, - lists, | tables |, [links](https://…), {{=A1*2}} or {{Revenue}} for live values, {{=B9 | 0.0%}} with a format">
          {(id) => <textarea id={id} className="nb-input nb-textarea" value={draft.text} spellCheck onChange={(e) => set({ text: e.target.value })} rows={Math.min(20, Math.max(5, draft.text.split('\n').length + 1))} />}
        </Field>
        <div className="nb-preview" aria-label="Preview">
          <div className="nb-preview__label" aria-hidden="true">Preview</div>
          <NotebookMarkdown text={draft.text} />
        </div>
      </div>
      {aiOn && (
        <div className="nb-ai">
          <Field label="Ask Claude to draft" hint="Claude proposes text; nothing changes until you choose Use this text.">{(id) => (
            <span className="nb-row">
              <input id={id} className="nb-input" value={ask} placeholder="A short summary of the quarter's revenue" onChange={(e) => setAsk(e.target.value)} onKeyDown={(e) => { if (e.key === 'Enter') { e.preventDefault(); void runDraft() } }} />
              <button type="button" className="nb-button" disabled={busy || !ask.trim()} onClick={() => void runDraft()}>{busy ? 'Drafting…' : 'Draft'}</button>
            </span>
          )}</Field>
          {problem && <p className="nb-error" role="alert">{problem}</p>}
          {proposal !== null && (
            <div className="nb-proposal" role="group" aria-label="Claude's proposal">
              <NotebookMarkdown text={proposal} />
              <div className="nb-row">
                <button type="button" className="nb-button nb-button--primary" onClick={() => { set({ text: proposal }); setProposal(null) }}>Use this text</button>
                <button type="button" className="nb-button" onClick={() => { set({ text: `${draft.text}${draft.text.trim() ? '\n\n' : ''}${proposal}` }); setProposal(null) }}>Add below</button>
                <button type="button" className="nb-button" onClick={() => setProposal(null)}>Discard</button>
              </div>
            </div>
          )}
        </div>
      )}
    </>
  )
}

function useAiEnabled(): boolean {
  return useSyncExternalStore(subscribeUiSettings, () => getUiSettings().aiButton)
}

export type { BlockType }
