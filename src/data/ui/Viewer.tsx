/**
 * The table viewer: a window over the grid that shows a data table (or a query's
 * result, or the rows behind a pivot value) without putting it in cells.
 *
 * Rows and columns are virtualised: only what is on screen exists in the DOM, and
 * only the pages of rows that are on screen are asked from the database. The
 * vertical position is kept as a number rather than a native scroll offset,
 * because five million rows are taller than any browser lets an element be; the
 * scrollbar at the side is a native one over a shorter stand-in, mapped in proportion.
 */
import { type KeyboardEvent, useCallback, useEffect, useMemo, useRef, useState } from 'react'
import type { DataController } from '../controller'
import { cleanDbMessage } from '../controller'
import { useController } from '../current'
import { type CellScalar, type Column, type ColumnKind, type Filter, formatCount, isoDate, isoDateTime } from '../model'
import type { ColumnStats, ViewSpec } from '../viewer/queries'
import { PAGE_SIZE, type ViewerSource, ViewSession } from '../viewer/session'
import { FilterEditor } from './FilterEditor'

const ROW_HEIGHT = 26
const COLUMN_WIDTH = 168
const GUTTER = 72
/** Tallest stand-in the scrollbar scrolls over; safely below every browser's element height limit. */
const MAX_BAR = 4_000_000

/** The last query typed in the box, kept while the viewer switches to its result and back. */
let lastQuery = ''

export function display(value: CellScalar, kind: ColumnKind): string {
  if (value === null) return ''
  if (kind === 'date' && typeof value === 'number') return isoDate(value)
  if (kind === 'datetime' && typeof value === 'number') return isoDateTime(value)
  if (typeof value === 'number') return Number.isInteger(value) ? String(value) : String(Number(value.toPrecision(15)))
  if (typeof value === 'boolean') return value ? 'TRUE' : 'FALSE'
  return value
}

export function ViewerHost() {
  const controller = useController()
  const source = controller?.getViewer() ?? null
  if (!controller || !source) return null
  // A new source is a new viewer: its session, scroll position and filters start afresh.
  return <Viewer key={`${source.title}|${source.relation.text}`} controller={controller} source={source} />
}

function download(bytes: Uint8Array, name: string): void {
  const url = URL.createObjectURL(new Blob([bytes as unknown as BlobPart], { type: 'text/csv' }))
  const link = document.createElement('a')
  link.href = url
  link.download = name
  link.click()
  setTimeout(() => URL.revokeObjectURL(url), 10_000)
}

function Viewer({ controller, source }: { controller: DataController; source: ViewerSource }) {
  const [session, setSession] = useState<ViewSession | null>(null)
  const [spec, setSpec] = useState<ViewSpec>({ sort: null, filters: [], search: '' })
  const [rowCount, setRowCount] = useState(source.totalRows)
  const [working, setWorking] = useState(false)
  const [error, setError] = useState<string | null>(null)
  const [top, setTop] = useState(0)
  const [left, setLeft] = useState(0)
  const [size, setSize] = useState({ width: 800, height: 400 })
  const [, setTick] = useState(0)
  const [menu, setMenu] = useState<string | null>(null)
  const [searchText, setSearchText] = useState('')
  const [sqlOpen, setSqlOpen] = useState(source.title === 'Query result')
  const [query, setQuery] = useState(() => lastQuery || `select * from "${source.title.replace(/"/g, '""')}" limit 100`)
  const [queryError, setQueryError] = useState<string | null>(null)
  const [busy, setBusy] = useState<string | null>(null)

  const scrollRef = useRef<HTMLDivElement>(null)
  const barRef = useRef<HTMLDivElement>(null)
  const bodyRef = useRef<HTMLDivElement>(null)
  const expectedBar = useRef(-1)
  const { columns } = source

  // ---- session
  useEffect(() => {
    let live = true
    let created: ViewSession | null = null
    controller.createSession(source).then((next) => {
      created = next
      if (live) setSession(next)
      else void next.dispose()
    }, (reason: unknown) => live && setError(cleanDbMessage(reason)))
    return () => {
      live = false
      void created?.dispose()
    }
  }, [controller, source])

  // ---- apply sort / filter / search
  useEffect(() => {
    if (!session) return
    let live = true
    setWorking(true)
    setError(null)
    session.setView(spec).then((count) => {
      if (!live) return
      setRowCount(count)
      setTop(0)
      setWorking(false)
    }, (reason: unknown) => {
      if (!live) return
      setError(cleanDbMessage(reason))
      setWorking(false)
    })
    return () => {
      live = false
    }
  }, [session, spec])

  useEffect(() => {
    const timer = setTimeout(() => setSpec((current) => (current.search === searchText ? current : { ...current, search: searchText })), 300)
    return () => clearTimeout(timer)
  }, [searchText])

  // ---- geometry
  useEffect(() => {
    const body = bodyRef.current
    const scroller = scrollRef.current
    if (!body || !scroller) return
    // Width of the window onto the columns, height of the window onto the rows.
    const measure = () => setSize({ width: scroller.clientWidth, height: body.clientHeight })
    const observer = new ResizeObserver(measure)
    observer.observe(body)
    observer.observe(scroller)
    measure()
    return () => observer.disconnect()
  }, [])

  const total = rowCount * ROW_HEIGHT
  const maxTop = Math.max(0, total - size.height)
  const barHeight = Math.min(total, MAX_BAR)
  const clampTop = useCallback((value: number) => Math.max(0, Math.min(maxTop, value)), [maxTop])

  // Keep the stand-in scrollbar where the virtual position is.
  useEffect(() => {
    const bar = barRef.current
    if (!bar) return
    const range = barHeight - size.height
    const wanted = maxTop > 0 && range > 0 ? Math.round((top / maxTop) * range) : 0
    if (Math.abs(bar.scrollTop - wanted) > 1) {
      expectedBar.current = wanted
      bar.scrollTop = wanted
    }
  }, [top, maxTop, barHeight, size.height])

  const onBarScroll = () => {
    const bar = barRef.current
    if (!bar) return
    // Scroll events caused by the effect above are echoes, not the user.
    if (Math.abs(bar.scrollTop - expectedBar.current) <= 1) {
      expectedBar.current = -1
      return
    }
    const range = barHeight - size.height
    setTop(range > 0 ? clampTop((bar.scrollTop / range) * maxTop) : 0)
  }

  // Wheel: vertical moves the virtual position, horizontal is left to the native scroller.
  useEffect(() => {
    const element = scrollRef.current
    if (!element) return
    const onWheel = (event: WheelEvent) => {
      if (Math.abs(event.deltaY) <= Math.abs(event.deltaX) && !event.shiftKey) return
      event.preventDefault()
      const step = event.deltaMode === 1 ? event.deltaY * ROW_HEIGHT : event.deltaMode === 2 ? event.deltaY * size.height : event.deltaY
      setTop((current) => clampTop(current + step))
    }
    element.addEventListener('wheel', onWheel, { passive: false })
    return () => element.removeEventListener('wheel', onWheel)
  }, [clampTop, size.height])

  // ---- rows on screen
  const firstRow = Math.floor(top / ROW_HEIGHT)
  const visibleRows = Math.min(rowCount - firstRow, Math.ceil(size.height / ROW_HEIGHT) + 1)
  const firstPage = Math.floor(firstRow / PAGE_SIZE)
  const lastPage = Math.floor(Math.max(firstRow, firstRow + visibleRows - 1) / PAGE_SIZE)

  // Ask for the pages in view once the position has settled, so dragging the scrollbar
  // across millions of rows does not queue a query for every page on the way.
  useEffect(() => {
    if (!session || working || rowCount === 0) return
    const timer = setTimeout(() => {
      for (let page = firstPage; page <= lastPage; page++) {
        if (session.peek(page)) continue
        session.load(page).then((rows) => rows && setTick((tick) => tick + 1), (reason: unknown) => setError(cleanDbMessage(reason)))
      }
    }, 40)
    return () => clearTimeout(timer)
  }, [session, working, rowCount, firstPage, lastPage])

  const firstColumn = Math.max(0, Math.floor(left / COLUMN_WIDTH) - 1)
  const lastColumn = Math.min(columns.length - 1, Math.ceil((left + size.width) / COLUMN_WIDTH) + 1)
  const shownColumns = useMemo(() => {
    const list: number[] = []
    for (let c = firstColumn; c <= lastColumn; c++) list.push(c)
    return list
  }, [firstColumn, lastColumn])
  const width = GUTTER + columns.length * COLUMN_WIDTH

  // ---- actions
  const sortBy = (column: string, descending?: boolean) => {
    setSpec((current) => {
      if (descending !== undefined) return { ...current, sort: { column, descending } }
      if (current.sort?.column !== column) return { ...current, sort: { column, descending: false } }
      return { ...current, sort: current.sort.descending ? null : { column, descending: true } }
    })
  }
  const setFilter = (column: string, filter: Filter | null) => {
    setSpec((current) => ({ ...current, filters: [...current.filters.filter((entry) => entry.column !== column), ...(filter ? [filter] : [])] }))
  }

  const runQuery = async () => {
    setQueryError(null)
    setBusy('Running the query…')
    lastQuery = query
    try {
      controller.openViewer(await controller.queryToViewer(source.unitId, query))
    } catch (reason) {
      setQueryError(cleanDbMessage(reason))
    } finally {
      setBusy(null)
    }
  }

  const exportCsv = async () => {
    if (!session) return
    setBusy('Writing the CSV file…')
    try {
      download(await controller.exportCsv(source.unitId, session.rowsSql()), `${source.title.replace(/[\\/:*?"<>|]+/g, ' ').trim() || 'data'}.csv`)
    } catch (reason) {
      setError(cleanDbMessage(reason))
    } finally {
      setBusy(null)
    }
  }

  const copyToSheet = async () => {
    if (!session) return
    setBusy('Copying to a sheet…')
    try {
      if (await controller.copyToSheet(source.unitId, session.rowsSql(), columns, rowCount, source.title)) controller.closeViewer()
    } catch (reason) {
      setError(cleanDbMessage(reason))
    } finally {
      setBusy(null)
    }
  }

  const onKeyDown = (event: KeyboardEvent) => {
    // Keys typed here are for the viewer, never for the grid behind it.
    event.stopPropagation()
    if (event.key === 'Escape') {
      if (menu) setMenu(null)
      else controller.closeViewer()
      return
    }
    const target = event.target as HTMLElement
    if (target.tagName === 'INPUT' || target.tagName === 'TEXTAREA' || target.tagName === 'SELECT') return
    const page = Math.max(ROW_HEIGHT, size.height - ROW_HEIGHT)
    const moves: Record<string, number> = { ArrowDown: ROW_HEIGHT, ArrowUp: -ROW_HEIGHT, PageDown: page, PageUp: -page, Home: -Infinity, End: Infinity }
    if (event.key in moves) {
      event.preventDefault()
      setTop((current) => clampTop(moves[event.key] === Infinity ? maxTop : moves[event.key] === -Infinity ? 0 : current + moves[event.key]))
    }
  }

  const filtered = spec.filters.length > 0 || !!spec.search.trim() || source.baseFilters.length > 0
  const offset = top - firstRow * ROW_HEIGHT

  return (
    <div className="sd-viewer" role="dialog" aria-label={source.title} onKeyDown={onKeyDown} onPointerDown={(event) => event.stopPropagation()}>
      <header className="sd-viewer__bar">
        <div className="sd-viewer__title">
          <strong>{source.title}</strong>
          <span data-testid="viewer-count">
            {working ? 'Working…' : `${formatCount(rowCount)} row${rowCount === 1 ? '' : 's'}${filtered ? ` of ${formatCount(source.totalRows)}` : ''}, ${columns.length} column${columns.length === 1 ? '' : 's'}`}
          </span>
        </div>
        <input className="sd-input sd-viewer__search" type="search" aria-label="Search all columns" placeholder="Search all columns" value={searchText} onChange={(event) => setSearchText(event.target.value)} />
        <button type="button" className="sd-button" aria-pressed={sqlOpen} onClick={() => setSqlOpen((open) => !open)}>SQL</button>
        <button type="button" className="sd-button" onClick={() => void exportCsv()} disabled={!session || !!busy}>Export CSV</button>
        <button type="button" className="sd-button" onClick={() => void copyToSheet()} disabled={!session || !!busy}>Copy to sheet</button>
        <button type="button" className="sd-button sd-button--primary" onClick={() => controller.closeViewer()}>Close</button>
      </header>

      {source.note && <p className="sd-viewer__note">{source.note}</p>}

      {sqlOpen && (
        <div className="sd-viewer__sql">
          <textarea
            className="sd-input"
            rows={3}
            spellCheck={false}
            aria-label="SQL query"
            value={query}
            onChange={(event) => setQuery(event.target.value)}
            onKeyDown={(event) => {
              if (event.key === 'Enter' && (event.metaKey || event.ctrlKey)) void runQuery()
            }}
          />
          <div className="sd-viewer__sqlbar">
            <button type="button" className="sd-button sd-button--primary" onClick={() => void runQuery()} disabled={!!busy}>Run</button>
            <span className="sd-note">A single SELECT over the workbook's data tables, by name. Ctrl/Cmd+Enter runs it.</span>
          </div>
          {queryError && <p className="sd-note sd-note--error" role="alert">{queryError}</p>}
        </div>
      )}

      {(spec.filters.length > 0 || spec.sort) && (
        <div className="sd-viewer__chips">
          {spec.sort && <button type="button" className="sd-chip" onClick={() => setSpec((current) => ({ ...current, sort: null }))}>Sorted by {spec.sort.column} {spec.sort.descending ? '↓' : '↑'} ×</button>}
          {spec.filters.map((filter) => (
            <button key={filter.column} type="button" className="sd-chip" onClick={() => setFilter(filter.column, null)}>Filter: {filter.column} ×</button>
          ))}
        </div>
      )}
      {error && <p className="sd-note sd-note--error" role="alert">{error}</p>}
      {busy && <p className="sd-note">{busy}</p>}

      <div className="sd-viewer__grid">
        <div className="sd-viewer__scroll" ref={scrollRef} onScroll={(event) => setLeft(event.currentTarget.scrollLeft)} tabIndex={0}>
          <div style={{ width, minWidth: '100%' }}>
            <div className="sd-viewer__head" style={{ height: ROW_HEIGHT + 4 }}>
              <div className="sd-viewer__corner" style={{ width: GUTTER, left }}>#</div>
              {shownColumns.map((c) => {
                const column = columns[c]
                const sorted = spec.sort?.column === column.name ? (spec.sort.descending ? ' ↓' : ' ↑') : ''
                const hasFilter = spec.filters.some((filter) => filter.column === column.name)
                return (
                  <div key={column.name} className="sd-viewer__th" style={{ left: GUTTER + c * COLUMN_WIDTH, width: COLUMN_WIDTH }}>
                    <button type="button" className="sd-viewer__sort" title={`${column.name} (${column.type}): click to sort`} onClick={() => sortBy(column.name)}>
                      <span className={`sd-type sd-type--${column.kind}`}>{kindGlyph(column.kind)}</span>
                      {column.name}{sorted}
                    </button>
                    <button type="button" className={`sd-viewer__menu${hasFilter ? ' is-on' : ''}`} aria-label={`Filter and statistics for ${column.name}`} onClick={() => setMenu(menu === column.name ? null : column.name)}>▾</button>
                  </div>
                )
              })}
            </div>
            <div className="sd-viewer__rows" ref={bodyRef}>
              {Array.from({ length: Math.max(0, visibleRows) }, (_, i) => {
                const index = firstRow + i
                const row = session?.peek(Math.floor(index / PAGE_SIZE))?.[index % PAGE_SIZE]
                return (
                  <div key={index} className={`sd-viewer__tr${index % 2 ? ' is-odd' : ''}`} style={{ top: i * ROW_HEIGHT - offset, height: ROW_HEIGHT, width }}>
                    <div className="sd-viewer__gutter" style={{ width: GUTTER, left }}>{(index + 1).toLocaleString('en-US')}</div>
                    {shownColumns.map((c) => {
                      const kind = columns[c].kind
                      const value = row ? row[c] : undefined
                      return (
                        <div key={c} className={`sd-viewer__td${kind === 'number' ? ' is-number' : ''}${value === null ? ' is-null' : ''}`} style={{ left: GUTTER + c * COLUMN_WIDTH, width: COLUMN_WIDTH }}>
                          {value === undefined ? '' : value === null ? 'null' : display(value, kind)}
                        </div>
                      )
                    })}
                  </div>
                )
              })}
              {!working && rowCount === 0 && <p className="sd-viewer__empty">No rows.</p>}
            </div>
          </div>
        </div>
        <div className="sd-viewer__vbar" ref={barRef} onScroll={onBarScroll} style={{ marginTop: ROW_HEIGHT + 4 }}>
          <div style={{ height: barHeight }} />
        </div>
        {menu && session && (
          <ColumnMenu
            key={menu}
            column={columns.find((column) => column.name === menu)!}
            left={Math.max(8, Math.min(size.width - 300, GUTTER + columns.findIndex((column) => column.name === menu) * COLUMN_WIDTH - left))}
            session={session}
            spec={spec}
            sortBy={sortBy}
            setFilter={setFilter}
            close={() => setMenu(null)}
          />
        )}
      </div>
    </div>
  )
}

function kindGlyph(kind: ColumnKind): string {
  return kind === 'number' ? '#' : kind === 'date' || kind === 'datetime' ? '◷' : kind === 'boolean' ? '✓' : 'A'
}

interface MenuProps {
  column: Column
  left: number
  session: ViewSession
  spec: ViewSpec
  sortBy(column: string, descending?: boolean): void
  setFilter(column: string, filter: Filter | null): void
  close(): void
}

function ColumnMenu({ column, left, session, spec, sortBy, setFilter, close }: MenuProps) {
  const [stats, setStats] = useState<ColumnStats | null>(null)
  const [failed, setFailed] = useState<string | null>(null)
  // Statistics describe the rows in view, so they are read again when the filters change.
  useEffect(() => {
    let live = true
    setStats(null)
    session.stats(column.name, spec).then((result) => live && setStats(result), (reason: unknown) => live && setFailed(cleanDbMessage(reason)))
    return () => {
      live = false
    }
  }, [session, column.name, spec])
  const loadDistinct = useCallback(() => session.distinct(column.name), [session, column.name])
  const number = (value: number | null) => (value === null ? '–' : Number(value.toPrecision(10)).toLocaleString('en-US', { maximumFractionDigits: 6 }))

  return (
    <div className="sd-colmenu" style={{ left }} role="menu">
      <div className="sd-colmenu__head">
        <strong>{column.name}</strong>
        <span className="sd-note">{column.type}</span>
        <button type="button" className="sd-link" onClick={close}>Close</button>
      </div>
      <div className="sd-filter__row">
        <button type="button" className="sd-button" onClick={() => sortBy(column.name, false)}>Sort ascending</button>
        <button type="button" className="sd-button" onClick={() => sortBy(column.name, true)}>Sort descending</button>
      </div>
      <h4>Filter</h4>
      <FilterEditor
        column={column}
        filter={spec.filters.find((filter) => filter.column === column.name) ?? null}
        onChange={(filter) => setFilter(column.name, filter)}
        loadDistinct={loadDistinct}
      />
      <h4>Statistics (rows in view)</h4>
      {failed ? <p className="sd-note sd-note--error">{failed}</p> : !stats ? <p className="sd-note">Calculating…</p> : (
        <dl className="sd-stats" data-testid="column-stats">
          <dt>Count</dt><dd>{formatCount(stats.count)}</dd>
          <dt>Distinct</dt><dd>{formatCount(stats.distinct)}</dd>
          <dt>Nulls</dt><dd>{formatCount(stats.nulls)}</dd>
          <dt>Min</dt><dd>{stats.min ?? '–'}</dd>
          <dt>Max</dt><dd>{stats.max ?? '–'}</dd>
          {column.kind === 'number' && <><dt>Mean</dt><dd>{number(stats.mean)}</dd></>}
        </dl>
      )}
    </div>
  )
}
