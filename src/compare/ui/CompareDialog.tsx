/**
 * Review > Compare Workbooks: pick the two sides, then read the result as a
 * summary per sheet, a filterable list, and two read-only grids side by side
 * that scroll together (rows inserted on one side leave a gap on the other).
 */
import { useEffect, useMemo, useRef, useState } from 'react'
import { useEscapeToClose } from '../../app/use-escape'
import { columnName } from '../../io/a1'
import { cellContent, displayContent, type Snapshot } from '../../workbook/diff'
import { type CompareResult, DIFFERENCE_KINDS, type Difference, type DifferenceKind, KIND_LABEL } from '../compare'
import { alignedLines, highlights, type Line, markOf } from '../grid'
import type { CompareController, SideChoice } from '../runtime'

const ROW_HEIGHT = 22
const COLUMN_WIDTH = 96
const HEADER_WIDTH = 46

function SidePicker({ controller, side, label }: { controller: CompareController; side: 'before' | 'after'; label: string }) {
  const state = controller.state
  const chosen = state[side]
  const [versions, setVersions] = useState<Array<{ id: string; savedAt: number; kind: string }>>([])
  useEffect(() => {
    void controller.versions().then(setVersions)
  }, [controller])
  const pick = (choice: SideChoice) => void controller.choose(side, choice)
  return (
    <div className="cmp-side">
      <div className="cmp-side__title">{label}</div>
      <div className="cmp-side__value" title={chosen?.label ?? ''}>{chosen?.label ?? 'Not chosen'}</div>
      <div className="cmp-side__buttons">
        <button type="button" onClick={() => pick({ kind: 'open' })}>Open workbook</button>
        <button type="button" onClick={() => pick({ kind: 'file' })}>File…</button>
        <select
          value=""
          aria-label={`${label}: saved version`}
          disabled={!versions.length}
          onChange={(event) => event.target.value && pick({ kind: 'version', id: event.target.value })}
        >
          <option value="">{versions.length ? 'Saved version…' : 'No saved versions'}</option>
          {versions.map((v) => <option key={v.id} value={v.id}>{new Date(v.savedAt).toLocaleString()} ({v.kind})</option>)}
        </select>
      </div>
    </div>
  )
}

function Summary({ result, onSheet }: { result: CompareResult; onSheet: (name: string) => void }) {
  const kinds = DIFFERENCE_KINDS.filter(({ kind }) => result.counts[kind])
  return (
    <div className="cmp-summary">
      <table>
        <thead>
          <tr><th>Sheet</th><th>Status</th><th>Total</th>{kinds.map(({ kind, label }) => <th key={kind}>{label}</th>)}</tr>
        </thead>
        <tbody>
          {result.sheets.map((sheet) => (
            <tr key={`${sheet.name}-${sheet.previousSheetId ?? ''}`} className={sheet.total ? '' : 'cmp-muted'}>
              <td><button type="button" className="cmp-link" onClick={() => onSheet(sheet.name)}>{sheet.name}</button>{sheet.previousName ? <span className="cmp-muted"> (was {sheet.previousName})</span> : null}</td>
              <td>{sheet.status}</td>
              <td>{sheet.total}</td>
              {kinds.map(({ kind }) => <td key={kind}>{sheet.counts[kind] ?? ''}</td>)}
            </tr>
          ))}
        </tbody>
      </table>
    </div>
  )
}

type CellReader = (row: number, column: number) => { text: string; formula: string | null } | null

function readerOf(snapshot: Snapshot | undefined, sheetId: string | undefined): CellReader {
  const data = sheetId ? snapshot?.sheets?.[sheetId]?.cellData : undefined
  return (row, column) => {
    const content = cellContent(data?.[row]?.[column])
    return content ? { text: displayContent(content, true), formula: content.formula } : null
  }
}

function extent(snapshot: Snapshot | undefined, sheetId: string | undefined): { rows: number; columns: number } {
  let rows = 0
  let columns = 0
  for (const [r, line] of Object.entries((sheetId && snapshot?.sheets?.[sheetId]?.cellData) || {})) {
    if (!line) continue
    rows = Math.max(rows, Number(r) + 1)
    for (const c of Object.keys(line)) columns = Math.max(columns, Number(c) + 1)
  }
  return { rows, columns }
}

interface GridProps {
  title: string
  rows: Line[]
  columns: Line[]
  side: 'old' | 'new'
  read: CellReader
  marks: Map<string, DifferenceKind>
  selected: { row: number; column: number } | null
  scroll: { top: number; left: number }
  onScroll: (top: number, left: number) => void
  paneRef: (el: HTMLDivElement | null) => void
}

function Grid({ title, rows, columns, side, read, marks, selected, scroll, onScroll, paneRef }: GridProps) {
  const [size, setSize] = useState({ width: 400, height: 300 })
  const box = useRef<HTMLDivElement | null>(null)
  useEffect(() => {
    const el = box.current
    if (!el || typeof ResizeObserver === 'undefined') return
    const observer = new ResizeObserver(() => setSize({ width: el.clientWidth, height: el.clientHeight }))
    observer.observe(el)
    return () => observer.disconnect()
  }, [])
  const firstRow = Math.max(0, Math.floor(scroll.top / ROW_HEIGHT) - 2)
  const lastRow = Math.min(rows.length, firstRow + Math.ceil(size.height / ROW_HEIGHT) + 4)
  const firstColumn = Math.max(0, Math.floor(scroll.left / COLUMN_WIDTH) - 1)
  const lastColumn = Math.min(columns.length, firstColumn + Math.ceil(size.width / COLUMN_WIDTH) + 3)
  const cells: React.ReactNode[] = []
  for (let i = firstRow; i < lastRow; i++) {
    const line = rows[i]
    const r = line[side]
    const top = i * ROW_HEIGHT + ROW_HEIGHT
    cells.push(<div key={`h${i}`} className={`cmp-grid__rowhead${r < 0 ? ' cmp-gap' : ''}`} style={{ top, left: scroll.left, height: ROW_HEIGHT, width: HEADER_WIDTH }}>{r >= 0 ? r + 1 : ''}</div>)
    for (let k = firstColumn; k < lastColumn; k++) {
      const c = columns[k][side]
      const left = HEADER_WIDTH + k * COLUMN_WIDTH
      if (r < 0 || c < 0) {
        cells.push(<div key={`${i}-${k}`} className="cmp-cell cmp-gap" style={{ top, left, width: COLUMN_WIDTH, height: ROW_HEIGHT }} />)
        continue
      }
      const cell = read(r, c)
      const kind = markOf(marks, r, c)
      const isSelected = selected && selected.row === r && selected.column === c
      cells.push(
        <div
          key={`${i}-${k}`}
          className={`cmp-cell${kind ? ` cmp-k-${kind}` : ''}${isSelected ? ' cmp-cell--selected' : ''}`}
          style={{ top, left, width: COLUMN_WIDTH, height: ROW_HEIGHT }}
          title={cell?.formula ?? cell?.text ?? ''}
        >
          {cell?.text ?? ''}
        </div>,
      )
    }
  }
  for (let k = firstColumn; k < lastColumn; k++) {
    const c = columns[k][side]
    cells.push(<div key={`c${k}`} className={`cmp-grid__colhead${c < 0 ? ' cmp-gap' : ''}`} style={{ top: scroll.top, left: HEADER_WIDTH + k * COLUMN_WIDTH, width: COLUMN_WIDTH, height: ROW_HEIGHT }}>{c >= 0 ? columnName(c) : ''}</div>)
  }
  return (
    <div className="cmp-grid">
      <div className="cmp-grid__title">{title}</div>
      <div
        className="cmp-grid__pane"
        ref={(el) => {
          box.current = el
          paneRef(el)
        }}
        onScroll={(event) => onScroll(event.currentTarget.scrollTop, event.currentTarget.scrollLeft)}
      >
        <div style={{ position: 'relative', height: (rows.length + 1) * ROW_HEIGHT, width: HEADER_WIDTH + columns.length * COLUMN_WIDTH }}>{cells}</div>
      </div>
    </div>
  )
}

function SideBySide({ controller, result, sheetName, selected }: { controller: CompareController; result: CompareResult; sheetName: string; selected: Difference | null }) {
  const sheet = result.sheets.find((s) => s.name === sheetName) ?? result.sheets[0]
  const before = controller.state.before?.snapshot
  const after = controller.state.after?.snapshot
  const oldId = sheet?.previousSheetId
  const newId = sheet?.sheetId
  const layout = useMemo(() => {
    const o = extent(before, oldId)
    const n = extent(after, newId)
    const rows = alignedLines(newId && oldId ? sheet.rowMap : undefined, o.rows, n.rows)
    const columns = alignedLines(newId && oldId ? sheet.columnMap : undefined, o.columns, n.columns)
    // A little room past the data, like a sheet.
    for (let i = 0; i < 5; i++) rows.push({ old: o.rows + i, new: n.rows + i })
    for (let i = 0; i < 2; i++) columns.push({ old: o.columns + i, new: n.columns + i })
    return { rows, columns, marks: sheet ? highlights(result, sheet) : { old: new Map(), new: new Map() } }
  }, [before, after, oldId, newId, sheet, result])
  const [scroll, setScroll] = useState({ top: 0, left: 0 })
  const panes = useRef<Array<HTMLDivElement | null>>([null, null])
  const sync = (top: number, left: number) => {
    for (const pane of panes.current) {
      if (pane && (pane.scrollTop !== top || pane.scrollLeft !== left)) {
        pane.scrollTop = top
        pane.scrollLeft = left
      }
    }
    setScroll({ top, left })
  }
  // Jump both grids to the selected difference.
  useEffect(() => {
    if (!selected || selected.sheet !== sheet?.name) return
    const lineOf = (lines: Line[], side: 'old' | 'new', index: number | undefined) => (index === undefined ? -1 : lines.findIndex((line) => line[side] === index))
    let rowLine = lineOf(layout.rows, 'new', selected.row)
    if (rowLine < 0) rowLine = lineOf(layout.rows, 'old', selected.beforeRow ?? selected.row)
    let columnLine = lineOf(layout.columns, 'new', selected.column)
    if (columnLine < 0) columnLine = lineOf(layout.columns, 'old', selected.beforeColumn ?? selected.column)
    sync(Math.max(0, rowLine - 4) * ROW_HEIGHT, Math.max(0, columnLine - 2) * COLUMN_WIDTH)
  }, [selected, layout, sheet])
  if (!sheet) return null
  const at = (side: 'old' | 'new') => {
    if (!selected || selected.sheet !== sheet.name) return null
    if (side === 'new') return selected.row !== undefined && selected.column !== undefined ? { row: selected.row, column: selected.column } : null
    const row = selected.beforeRow ?? selected.row
    const column = selected.beforeColumn ?? selected.column
    return row !== undefined && column !== undefined ? { row, column } : null
  }
  return (
    <div className="cmp-sidebyside">
      <Grid title={`${controller.state.before?.label ?? ''}${sheet.previousName ? ` · ${sheet.previousName}` : ''}`} rows={layout.rows} columns={layout.columns} side="old" read={readerOf(before, oldId)} marks={layout.marks.old} selected={at('old')} scroll={scroll} onScroll={sync} paneRef={(el) => { panes.current[0] = el }} />
      <Grid title={`${controller.state.after?.label ?? ''} · ${sheet.name}`} rows={layout.rows} columns={layout.columns} side="new" read={readerOf(after, newId)} marks={layout.marks.new} selected={at('new')} scroll={scroll} onScroll={sync} paneRef={(el) => { panes.current[1] = el }} />
    </div>
  )
}

const LIST_LIMIT = 2000

export function CompareDialog({ controller }: { controller: CompareController }) {
  const { state } = controller
  const result = state.result
  const [kinds, setKinds] = useState<Set<DifferenceKind>>(new Set())
  const [query, setQuery] = useState('')
  const [sheetName, setSheetName] = useState<string>('')
  const [selected, setSelected] = useState<Difference | null>(null)
  const [view, setView] = useState<'list' | 'grid'>('list')
  const currentSheet = sheetName || result?.sheets.find((s) => s.total)?.name || result?.sheets[0]?.name || ''
  const filtered = useMemo(() => {
    if (!result) return []
    const text = query.trim().toLowerCase()
    return result.differences.filter((d) =>
      (!kinds.size || kinds.has(d.kind))
      && (!text || `${d.sheet} ${d.address ?? ''} ${d.before} ${d.after} ${d.detail ?? ''}`.toLowerCase().includes(text)))
  }, [result, kinds, query])
  const toggle = (kind: DifferenceKind) => setKinds((current) => {
    const next = new Set(current)
    if (next.has(kind)) next.delete(kind)
    else next.add(kind)
    return next
  })
  useEscapeToClose(() => controller.close())
  const choose = (d: Difference) => {
    setSelected(d)
    if (d.sheet) setSheetName(d.sheet)
  }
  return (
    <div className="cmp-overlay" role="presentation" onMouseDown={(event) => event.target === event.currentTarget && controller.close()}>
      <div className="cmp-dialog" role="dialog" aria-modal="true" aria-label="Compare Workbooks">
        <div className="cmp-head">
          <span>Compare Workbooks</span>
          <button type="button" onClick={() => controller.close()} aria-label="Close">×</button>
        </div>
        <div className="cmp-sources">
          <SidePicker controller={controller} side="before" label="Original" />
          <button type="button" className="cmp-swap" onClick={() => controller.swap()} title="Swap sides">⇄</button>
          <SidePicker controller={controller} side="after" label="Changed" />
          <div className="cmp-actions">
            <button type="button" className="cmp-primary" disabled={!state.before || !state.after || state.busy} onClick={() => void controller.run()}>{state.busy ? 'Comparing…' : 'Compare'}</button>
            <button type="button" disabled={!result} onClick={() => void controller.exportReport('xlsx')}>Export .xlsx</button>
            <button type="button" disabled={!result} onClick={() => void controller.exportReport('csv')}>Export .csv</button>
          </div>
        </div>
        {state.error ? <div className="cmp-error">{state.error}</div> : null}
        {result ? (
          <div className="cmp-body">
            <div className="cmp-status">
              {result.identical ? 'No differences.' : `${result.total.toLocaleString()} difference${result.total === 1 ? '' : 's'}`}
              {result.truncated ? ' (cell list cut; counts are exact)' : ''}
              <span className="cmp-muted"> · {Math.round(result.elapsedMs)} ms</span>
              <span className="cmp-tabs">
                <button type="button" className={view === 'list' ? 'cmp-tab--on' : ''} onClick={() => setView('list')}>List</button>
                <button type="button" className={view === 'grid' ? 'cmp-tab--on' : ''} onClick={() => setView('grid')}>Side by side</button>
              </span>
            </div>
            <Summary result={result} onSheet={(name) => { setSheetName(name); setView('grid') }} />
            <div className="cmp-filters">
              {DIFFERENCE_KINDS.filter(({ kind }) => result.counts[kind]).map(({ kind, label }) => (
                <button key={kind} type="button" className={`cmp-chip cmp-k-${kind}${kinds.has(kind) ? ' cmp-chip--on' : ''}`} onClick={() => toggle(kind)}>
                  {label} {result.counts[kind]}
                </button>
              ))}
              <input type="search" placeholder="Filter…" value={query} onChange={(event) => setQuery(event.target.value)} aria-label="Filter differences" />
            </div>
            <div className={`cmp-main cmp-main--${view}`}>
              <div className="cmp-list">
                <table>
                  <thead><tr><th>Sheet</th><th>Cell</th><th>Kind</th><th>Before</th><th>After</th></tr></thead>
                  <tbody>
                    {filtered.slice(0, LIST_LIMIT).map((d) => (
                      <tr key={d.id} className={selected?.id === d.id ? 'cmp-row--selected' : ''} onClick={() => choose(d)} onDoubleClick={() => controller.reveal(d)}>
                        <td>{d.sheet}</td>
                        <td>{d.address ?? ''}{d.beforeAddress && d.beforeAddress !== d.address ? <span className="cmp-muted"> ← {d.beforeAddress}</span> : null}</td>
                        <td><span className={`cmp-dot cmp-k-${d.kind}`} />{KIND_LABEL[d.kind]}</td>
                        <td title={d.before}>{d.before}</td>
                        <td title={d.after}>{d.after}{d.detail ? <span className="cmp-muted"> ({d.detail})</span> : null}</td>
                      </tr>
                    ))}
                  </tbody>
                </table>
                {filtered.length > LIST_LIMIT ? <div className="cmp-muted">Showing the first {LIST_LIMIT.toLocaleString()} of {filtered.length.toLocaleString()}; export the report for all of them.</div> : null}
              </div>
              {view === 'grid' && currentSheet ? (
                <div className="cmp-gridwrap">
                  <select value={currentSheet} onChange={(event) => setSheetName(event.target.value)} aria-label="Sheet">
                    {result.sheets.map((s) => <option key={`${s.name}-${s.previousSheetId ?? ''}`} value={s.name}>{s.name} ({s.total})</option>)}
                  </select>
                  <SideBySide controller={controller} result={result} sheetName={currentSheet} selected={selected} />
                </div>
              ) : null}
            </div>
          </div>
        ) : (
          <div className="cmp-body cmp-muted cmp-empty">Choose the two workbooks, then Compare. Inserted and deleted rows and columns are lined up by content.</div>
        )}
      </div>
    </div>
  )
}
