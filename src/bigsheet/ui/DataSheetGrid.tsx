/**
 * The grid of a data sheet, drawn over the sheet canvas while the data sheet is
 * the active tab. It looks like the Univer grid (column letters, row numbers,
 * gridlines, selection) but only the rows on screen exist, fetched from the
 * database page by page by key, so ten million rows scroll like a thousand.
 *
 * Row 1 holds the field names (frozen, with sort and filter menus, like an
 * AutoFilter header); row 2 is the first row of the table in the current view.
 * The vertical position is a number rather than a native scroll offset (millions
 * of rows are taller than any element may be); the scrollbar is a native one over
 * a shorter stand-in, mapped in proportion.
 */
import { type KeyboardEvent as ReactKeyboardEvent, type PointerEvent as ReactPointerEvent, useCallback, useEffect, useMemo, useRef, useState } from 'react'
import { cleanDbMessage } from '../../data/controller'
import { type CellScalar, type Column, type ColumnKind, type Filter, formatCount, isoDate, isoDateTime } from '../../data/model'
import { FilterEditor } from '../../data/ui/FilterEditor'
import { FUNCTION_NAMES } from '../../query/expr'
import type { ActiveDataSheet, BigSheetController } from '../controller'
import { columnLetters, DEFAULT_WIDTH, type DataSheetView, MIN_WIDTH, type SortKey } from '../model'
import { AGGREGATE_LABELS, type SelectionStats, type SummaryAggregate } from '../queries'
import { PAGE_ROWS, type SheetSession } from '../session'

const ROW_H = 22
const LETTER_H = 22
const FIELD_H = 26
const TOOLBAR_H = 34
const STATUS_H = 24
const MAX_BAR = 4_000_000

interface Cell {
  r: number
  c: number
}
interface Selection {
  anchor: Cell
  focus: Cell
}

export function display(value: CellScalar | undefined, kind: ColumnKind): string {
  if (value === undefined || value === null) return ''
  if (kind === 'date' && typeof value === 'number') return isoDate(value)
  if (kind === 'datetime' && typeof value === 'number') return isoDateTime(value)
  if (typeof value === 'number') return Number.isInteger(value) ? value.toLocaleString('en-US', { useGrouping: false }) : String(Number(value.toPrecision(15)))
  if (typeof value === 'boolean') return value ? 'TRUE' : 'FALSE'
  return value
}

const number = (value: number | null) => (value === null ? '–' : Number(value.toPrecision(12)).toLocaleString('en-US', { maximumFractionDigits: 6 }))

function download(bytes: Uint8Array, name: string, type: string): void {
  const url = URL.createObjectURL(new Blob([bytes as unknown as BlobPart], { type }))
  const link = document.createElement('a')
  link.href = url
  link.download = name
  link.click()
  setTimeout(() => URL.revokeObjectURL(url), 10_000)
}

type Dialog = 'sort' | 'computed' | 'summary' | null

export function DataSheetGrid({ controller, active }: { controller: BigSheetController; active: ActiveDataSheet }) {
  const { unitId, sheetId, def, table } = active
  const view = def.view
  const [session, setSession] = useState<SheetSession | null>(null)
  const [rowCount, setRowCount] = useState(table.rowCount)
  const [working, setWorking] = useState(false)
  const [error, setError] = useState<string | null>(null)
  const [top, setTop] = useState(0)
  const [left, setLeft] = useState(0)
  const [size, setSize] = useState({ width: 800, height: 400 })
  const [, setTick] = useState(0)
  const [selection, setSelection] = useState<Selection>({ anchor: { r: 0, c: 0 }, focus: { r: 0, c: 0 } })
  const [menu, setMenu] = useState<string | null>(null)
  const [dialog, setDialog] = useState<Dialog>(null)
  const [searchText, setSearchText] = useState(view.search)
  const [gotoText, setGotoText] = useState('')
  const [stats, setStats] = useState<SelectionStats | null>(null)
  const [busy, setBusy] = useState<string | null>(null)
  const [dragWidth, setDragWidth] = useState<{ name: string; width: number } | null>(null)
  const [columns, setColumns] = useState<Column[]>(table.columns)

  const rootRef = useRef<HTMLDivElement>(null)
  /** Keys go to the grid again once a menu or dialog closes (otherwise focus falls to the page). */
  const refocus = () => requestAnimationFrame(() => {
    const root = rootRef.current
    if (root && !root.contains(document.activeElement)) root.focus()
  })
  const closeMenu = () => {
    setMenu(null)
    refocus()
  }
  const closeDialog = () => {
    setDialog(null)
    refocus()
  }
  // The grid takes the keyboard when its sheet is shown.
  useEffect(() => {
    rootRef.current?.focus({ preventScroll: true })
  }, [sheetId])
  const scrollerRef = useRef<HTMLDivElement>(null)
  const expected = useRef({ top: -1, left: -1 })
  const dragging = useRef(false)

  // ---- session (re-created when the sheet or its table changes)
  useEffect(() => {
    let live = true
    setSession(null)
    setError(null)
    controller.session(unitId, sheetId).then((next) => {
      if (!live) return
      setSession(next)
      setColumns(next.columns())
    }, (reason: unknown) => live && setError(cleanDbMessage(reason)))
    return () => {
      live = false
    }
  }, [controller, unitId, sheetId, table])

  // ---- apply the saved view (also after undo, redo and collaborators' changes)
  const viewKey = JSON.stringify([view.sort, view.filters, view.search])
  useEffect(() => {
    if (!session) return
    let live = true
    setWorking(true)
    setError(null)
    const started = performance.now()
    session.setView(view).then((count) => {
      if (!live) return
      setColumns(session.columns())
      setRowCount(count)
      setWorking(false)
      // A new sort or filter starts at the top, with the selection kept inside the rows in view.
      setTop(0)
      setSelection((current) => {
        const clamp = (cell: Cell) => ({ r: Math.max(0, Math.min(Math.max(0, count - 1), cell.r)), c: cell.c })
        return { anchor: clamp(current.anchor), focus: clamp(current.focus) }
      })
      ;(window as unknown as { __bigsheetLastView?: number }).__bigsheetLastView = performance.now() - started
    }, (reason: unknown) => {
      if (!live) return
      setError(cleanDbMessage(reason))
      setWorking(false)
    })
    return () => {
      live = false
    }
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [session, viewKey, session?.source])

  useEffect(() => setSearchText(view.search), [view.search])
  useEffect(() => {
    if (searchText === view.search) return
    const timer = setTimeout(() => controller.setView(unitId, sheetId, { search: searchText }, false), 300)
    return () => clearTimeout(timer)
  }, [searchText, view.search, controller, unitId, sheetId])

  // ---- geometry
  useEffect(() => {
    const scroller = scrollerRef.current
    if (!scroller) return
    const measure = () => setSize({ width: scroller.clientWidth, height: scroller.clientHeight })
    const observer = new ResizeObserver(measure)
    observer.observe(scroller)
    measure()
    return () => observer.disconnect()
  }, [])

  const widthOf = useCallback((column: Column) => (dragWidth?.name === column.name ? dragWidth.width : view.widths[column.name] ?? DEFAULT_WIDTH), [dragWidth, view.widths])
  const edges = useMemo(() => {
    const out = [0]
    for (const column of columns) out.push(out[out.length - 1] + widthOf(column))
    return out
  }, [columns, widthOf])
  const totalWidth = edges[edges.length - 1]
  const gutter = Math.max(44, 14 + 7.5 * String(rowCount + 1).length)
  const total = rowCount * ROW_H
  const maxTop = Math.max(0, total - size.height)
  const maxLeft = Math.max(0, totalWidth - size.width)
  const barHeight = Math.min(total, MAX_BAR)
  const clampTop = useCallback((value: number) => Math.max(0, Math.min(maxTop, value)), [maxTop])
  const clampLeft = useCallback((value: number) => Math.max(0, Math.min(maxLeft, value)), [maxLeft])

  // The stand-in scrollbars follow the virtual position.
  useEffect(() => {
    const scroller = scrollerRef.current
    if (!scroller) return
    const range = barHeight - size.height
    const wantedTop = maxTop > 0 && range > 0 ? Math.round((top / maxTop) * range) : 0
    if (Math.abs(scroller.scrollTop - wantedTop) > 1) {
      expected.current.top = wantedTop
      scroller.scrollTop = wantedTop
    }
    if (Math.abs(scroller.scrollLeft - left) > 1) {
      expected.current.left = Math.round(left)
      scroller.scrollLeft = left
    }
  }, [top, left, maxTop, barHeight, size.height])

  const onScroll = () => {
    const scroller = scrollerRef.current
    if (!scroller) return
    if (Math.abs(scroller.scrollTop - expected.current.top) > 1) {
      const range = barHeight - size.height
      setTop(range > 0 ? clampTop((scroller.scrollTop / range) * maxTop) : 0)
    }
    expected.current.top = -1
    if (Math.abs(scroller.scrollLeft - expected.current.left) > 1) setLeft(clampLeft(scroller.scrollLeft))
    expected.current.left = -1
  }

  useEffect(() => {
    const root = rootRef.current
    if (!root) return
    const onWheel = (event: WheelEvent) => {
      const target = event.target as HTMLElement
      if (target.closest('.bs-popup, .bs-dialog')) return
      event.preventDefault()
      const scale = event.deltaMode === 1 ? ROW_H : event.deltaMode === 2 ? size.height : 1
      const dx = event.shiftKey && !event.deltaX ? event.deltaY : event.deltaX
      const dy = event.shiftKey && !event.deltaX ? 0 : event.deltaY
      if (dy) setTop((current) => clampTop(current + dy * scale))
      if (dx) setLeft((current) => clampLeft(current + dx * scale))
    }
    root.addEventListener('wheel', onWheel, { passive: false })
    return () => root.removeEventListener('wheel', onWheel)
  }, [clampTop, clampLeft, size.height])

  // ---- rows on screen
  const firstRow = Math.floor(top / ROW_H)
  const visibleRows = Math.max(0, Math.min(rowCount - firstRow, Math.ceil(size.height / ROW_H) + 1))
  const offset = top - firstRow * ROW_H
  const firstPage = Math.floor(firstRow / PAGE_ROWS)
  const lastPage = Math.floor(Math.max(firstRow, firstRow + visibleRows - 1) / PAGE_ROWS)

  useEffect(() => {
    if (!session || working || rowCount === 0) return
    const missing: number[] = []
    for (let page = firstPage; page <= lastPage; page++) if (!session.hasPage(page)) missing.push(page)
    if (!missing.length) return
    // While the scrollbar is dragged far, wait for the position to settle; nearby pages load at once.
    const timer = setTimeout(() => {
      const started = performance.now()
      for (const page of missing) {
        session.load(page).then((rows) => {
          if (!rows) return
          ;(window as unknown as { __bigsheetLastPage?: number }).__bigsheetLastPage = performance.now() - started
          setTick((tick) => tick + 1)
        }, (reason: unknown) => setError(cleanDbMessage(reason)))
      }
    }, dragging.current ? 60 : 0)
    return () => clearTimeout(timer)
  }, [session, working, rowCount, firstPage, lastPage])

  // Next page ahead of time.
  useEffect(() => {
    if (!session || working) return
    const next = lastPage + 1
    if (next * PAGE_ROWS < rowCount && !session.hasPage(next)) {
      const timer = setTimeout(() => void session.load(next).catch(() => {}), 150)
      return () => clearTimeout(timer)
    }
  }, [session, working, lastPage, rowCount])

  const firstColumn = Math.max(0, upperBound(edges, left) - 1)
  let lastColumn = firstColumn
  while (lastColumn < columns.length - 1 && edges[lastColumn + 1] < left + size.width) lastColumn++

  // ---- selection
  const sel = {
    r0: Math.min(selection.anchor.r, selection.focus.r),
    r1: Math.max(selection.anchor.r, selection.focus.r),
    c0: Math.min(selection.anchor.c, selection.focus.c),
    c1: Math.max(selection.anchor.c, selection.focus.c),
  }
  const inSel = (r: number, c: number) => r >= sel.r0 && r <= sel.r1 && c >= sel.c0 && c <= sel.c1
  const wholeColumns = sel.r0 === 0 && sel.r1 >= rowCount - 1

  const clampCell = (cell: Cell): Cell => ({ r: Math.max(0, Math.min(rowCount - 1, cell.r)), c: Math.max(0, Math.min(columns.length - 1, cell.c)) })
  const ensureVisible = useCallback((cell: Cell) => {
    const y = cell.r * ROW_H
    setTop((current) => (y < current ? clampTop(y) : y + ROW_H > current + size.height ? clampTop(y + ROW_H - size.height) : current))
    const x0 = edges[cell.c] ?? 0
    const x1 = edges[cell.c + 1] ?? x0
    setLeft((current) => (x0 < current ? clampLeft(x0) : x1 > current + size.width ? clampLeft(x1 - size.width) : current))
  }, [clampTop, clampLeft, edges, size.height, size.width])

  const select = (next: Selection, scroll = true) => {
    const value = { anchor: clampCell(next.anchor), focus: clampCell(next.focus) }
    setSelection(value)
    if (scroll) ensureVisible(value.focus)
  }

  // Statistics of the selection, from the database.
  const selKey = `${sel.r0}:${sel.r1}:${sel.c0}:${sel.c1}`
  useEffect(() => {
    setStats(null)
    if (!session || working || (sel.r0 === sel.r1 && sel.c0 === sel.c1) || rowCount === 0) return
    let live = true
    const timer = setTimeout(() => {
      const names = columns.slice(sel.c0, sel.c1 + 1).map((column) => column.name)
      session.stats(sel.r0, Math.min(sel.r1, rowCount - 1), names).then((result) => live && setStats(result), () => {})
    }, 150)
    return () => {
      live = false
      clearTimeout(timer)
    }
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [session, working, selKey, rowCount, columns])

  // ---- view changes
  const setView = (change: Partial<DataSheetView>) => controller.setView(unitId, sheetId, change)
  const sortBy = (column: string, descending: boolean, add = false) => {
    const rest = add ? view.sort.filter((key) => key.column !== column) : []
    setView({ sort: [...rest, { column, descending }] })
  }
  const setFilter = (column: string, filter: Filter | null) => setView({ filters: [...view.filters.filter((entry) => entry.column !== column), ...(filter ? [filter] : [])] })

  // ---- actions
  const act = async (label: string, run: () => Promise<unknown>) => {
    setBusy(label)
    try {
      await run()
    } catch (reason) {
      setError(cleanDbMessage(reason))
    } finally {
      setBusy(null)
    }
  }
  const copy = () => act('Copying…', async () => {
    const names = columns.slice(sel.c0, sel.c1 + 1).map((column) => column.name)
    const text = await controller.copyRows(unitId, sheetId, sel.r0, sel.r1 - sel.r0 + 1, names, wholeColumns)
    await navigator.clipboard.writeText(text)
    controller.notify(`Copied ${formatCount(sel.r1 - sel.r0 + 1)} row${sel.r1 === sel.r0 ? '' : 's'}.`, 'success')
  })
  const extract = () => act('Extracting…', async () => {
    const all = sel.r0 === sel.r1 || wholeColumns
    await controller.extract(unitId, sheetId, all ? 0 : sel.r0, all ? rowCount : sel.r1 - sel.r0 + 1)
  })
  const exportParquet = () => act('Writing Parquet…', async () => {
    download(await controller.exportParquet(unitId, sheetId), `${active.name.replace(/[\\/:*?"<>|]+/g, ' ').trim() || 'data'}.parquet`, 'application/vnd.apache.parquet')
  })
  const goTo = () => {
    const row = Math.round(Number(gotoText.replace(/[, _]/g, '')))
    if (!Number.isFinite(row) || row < 1) return
    const r = Math.max(0, Math.min(rowCount - 1, row - 2))
    select({ anchor: { r, c: selection.focus.c }, focus: { r, c: selection.focus.c } })
    setTop(clampTop(r * ROW_H - size.height / 3))
    rootRef.current?.focus()
  }

  // ---- keyboard
  const onKeyDown = (event: ReactKeyboardEvent) => {
    const target = event.target as HTMLElement
    const typing = target.tagName === 'INPUT' || target.tagName === 'TEXTAREA' || target.tagName === 'SELECT'
    const mod = event.metaKey || event.ctrlKey
    // Undo and redo go to the workbook (view changes are undoable); other keys stay here.
    if (mod && !typing && (event.key === 'z' || event.key === 'y' || event.key === 'Z')) {
      event.preventDefault()
      event.stopPropagation()
      if (event.key === 'y' || event.shiftKey) controller.data.redo()
      else controller.data.undo()
      return
    }
    event.stopPropagation()
    if (event.key === 'Escape') {
      setMenu(null)
      setDialog(null)
      refocus()
      return
    }
    if (typing) return
    const page = Math.max(1, Math.floor(size.height / ROW_H) - 1)
    const { focus, anchor } = selection
    let next: Cell | null = null
    switch (event.key) {
      case 'ArrowDown': next = { r: mod ? rowCount - 1 : focus.r + 1, c: focus.c }; break
      case 'ArrowUp': next = { r: mod ? 0 : focus.r - 1, c: focus.c }; break
      case 'ArrowRight': next = { r: focus.r, c: mod ? columns.length - 1 : focus.c + 1 }; break
      case 'ArrowLeft': next = { r: focus.r, c: mod ? 0 : focus.c - 1 }; break
      case 'PageDown': next = { r: focus.r + page, c: focus.c }; break
      case 'PageUp': next = { r: focus.r - page, c: focus.c }; break
      case 'Home': next = mod ? { r: 0, c: 0 } : { r: focus.r, c: 0 }; break
      case 'End': next = mod ? { r: rowCount - 1, c: columns.length - 1 } : { r: focus.r, c: columns.length - 1 }; break
      case 'Enter': next = { r: focus.r + (event.shiftKey ? -1 : 1), c: focus.c }; break
      case 'Tab': next = { r: focus.r, c: focus.c + (event.shiftKey ? -1 : 1) }; break
      default: break
    }
    if (next) {
      event.preventDefault()
      const extend = event.shiftKey && event.key !== 'Enter' && event.key !== 'Tab'
      select({ anchor: extend ? anchor : next, focus: next })
      return
    }
    if (mod && event.key.toLowerCase() === 'a') {
      event.preventDefault()
      select({ anchor: { r: 0, c: 0 }, focus: { r: rowCount - 1, c: columns.length - 1 } }, false)
    } else if (mod && event.key.toLowerCase() === 'c') {
      event.preventDefault()
      void copy()
    } else if (mod && event.key.toLowerCase() === 'f') {
      event.preventDefault()
      rootRef.current?.querySelector<HTMLInputElement>('.bs-search')?.focus()
    } else if (mod && event.key.toLowerCase() === 'g') {
      event.preventDefault()
      rootRef.current?.querySelector<HTMLInputElement>('.bs-goto')?.focus()
    }
  }

  // ---- mouse
  const cellAt = (event: { clientX: number; clientY: number }): Cell | null => {
    const scroller = scrollerRef.current
    if (!scroller) return null
    const rect = scroller.getBoundingClientRect()
    const x = event.clientX - rect.left + left
    const y = event.clientY - rect.top + top
    return clampCell({ r: Math.floor(y / ROW_H), c: Math.max(0, upperBound(edges, x) - 1) })
  }
  const onBodyDown = (event: ReactPointerEvent) => {
    if (event.button !== 0) return
    const cell = cellAt(event)
    if (!cell) return
    rootRef.current?.focus()
    setMenu(null)
    select({ anchor: event.shiftKey ? selection.anchor : cell, focus: cell }, false)
    dragging.current = true
    ;(event.currentTarget as HTMLElement).setPointerCapture(event.pointerId)
  }
  const onBodyMove = (event: ReactPointerEvent) => {
    if (!dragging.current) return
    const cell = cellAt(event)
    if (cell) setSelection((current) => ({ anchor: current.anchor, focus: cell }))
  }
  const onBodyUp = () => {
    dragging.current = false
  }
  const selectColumn = (c: number, extend: boolean) => {
    rootRef.current?.focus()
    // The active cell stays at the top, as in Excel.
    select({ anchor: { r: rowCount - 1, c: extend ? selection.anchor.c : c }, focus: { r: 0, c } }, false)
  }
  const selectRow = (r: number, extend: boolean) => {
    rootRef.current?.focus()
    select({ anchor: { r: extend ? selection.anchor.r : r, c: columns.length - 1 }, focus: { r, c: 0 } }, false)
  }

  const startResize = (event: ReactPointerEvent, column: Column) => {
    event.preventDefault()
    event.stopPropagation()
    const startX = event.clientX
    const startWidth = widthOf(column)
    let width = startWidth
    const move = (e: PointerEvent) => {
      width = Math.max(MIN_WIDTH, Math.round(startWidth + e.clientX - startX))
      setDragWidth({ name: column.name, width })
    }
    const up = () => {
      window.removeEventListener('pointermove', move)
      window.removeEventListener('pointerup', up)
      setDragWidth(null)
      if (width !== startWidth) setView({ widths: { ...view.widths, [column.name]: width } })
    }
    window.addEventListener('pointermove', move)
    window.addEventListener('pointerup', up)
  }

  // ---- render
  const filtered = view.filters.length > 0 || !!view.search.trim()
  const shownColumns: number[] = []
  for (let c = firstColumn; c <= lastColumn && c < columns.length; c++) shownColumns.push(c)
  const sortIndex = (name: string) => view.sort.findIndex((key) => key.column === name)
  const menuColumn = menu ? columns.find((column) => column.name === menu) ?? null : null
  const menuIndex = menuColumn ? columns.indexOf(menuColumn) : -1
  const multiCell = sel.r0 !== sel.r1 || sel.c0 !== sel.c1

  return (
    <div
      className="bs-root"
      ref={rootRef}
      tabIndex={0}
      role="grid"
      aria-label={`Data sheet ${active.name}`}
      aria-rowcount={rowCount + 1}
      aria-colcount={columns.length}
      data-testid="bigsheet-grid"
      onKeyDown={onKeyDown}
    >
      <div className="bs-toolbar" style={{ height: TOOLBAR_H }}>
        <span className="bs-title" title={`Data table "${table.name}"`}>
          <strong>{table.name}</strong>
          <span data-testid="bigsheet-count">{working ? 'Working…' : `${formatCount(rowCount)}${filtered ? ` of ${formatCount(table.rowCount)}` : ''} rows`}</span>
        </span>
        <input className="bs-input bs-search" type="search" placeholder="Search" aria-label="Search all columns" value={searchText} onChange={(event) => setSearchText(event.target.value)} />
        <form className="bs-gotoform" onSubmit={(event) => { event.preventDefault(); goTo() }}>
          <input className="bs-input bs-goto" placeholder="Go to row" aria-label="Go to row" value={gotoText} onChange={(event) => setGotoText(event.target.value)} />
        </form>
        <button type="button" className="bs-button" onClick={() => setDialog(dialog === 'sort' ? null : 'sort')} aria-pressed={dialog === 'sort'}>Sort…</button>
        {(filtered || view.sort.length > 0) && <button type="button" className="bs-button" onClick={() => { setSearchText(''); setView({ filters: [], sort: [], search: '' }) }}>Clear sort &amp; filters</button>}
        <button type="button" className="bs-button" onClick={() => setDialog(dialog === 'computed' ? null : 'computed')}>Computed column…</button>
        <button type="button" className="bs-button" onClick={() => setDialog(dialog === 'summary' ? null : 'summary')}>Summarize…</button>
        <button type="button" className="bs-button" disabled={!!busy || !session} title="Selected rows (or every row in view) to a new normal sheet" onClick={() => void extract()}>Extract to sheet</button>
        <button type="button" className="bs-button" disabled={!!busy || !session} title="Copy the selected cells (Ctrl/Cmd+C)" onClick={() => void copy()}>Copy</button>
        <button type="button" className="bs-button" disabled={!!busy} title="Every row of the table as a Parquet file" onClick={() => void exportParquet()}>Export Parquet</button>
      </div>
      {(error || busy) && <div className={`bs-message${error ? ' is-error' : ''}`} role={error ? 'alert' : 'status'}>{error ?? busy}{error && <button type="button" className="bs-link" onClick={() => setError(null)}>Dismiss</button>}</div>}

      <div className="bs-grid" style={{ top: TOOLBAR_H + (error || busy ? 24 : 0), bottom: STATUS_H }}>
        {/* corner and column letters */}
        <div className="bs-corner" style={{ width: gutter, height: LETTER_H + FIELD_H }} onClick={() => select({ anchor: { r: 0, c: 0 }, focus: { r: rowCount - 1, c: columns.length - 1 } }, false)}>
          <span className="bs-corner__row1" style={{ top: LETTER_H, height: FIELD_H }}>1</span>
        </div>
        <div className="bs-letters" style={{ left: gutter, height: LETTER_H }}>
          {shownColumns.map((c) => (
            <div key={c} className={`bs-letter${c >= sel.c0 && c <= sel.c1 ? ' is-sel' : ''}`} style={{ left: edges[c] - left, width: widthOf(columns[c]) }} onClick={(event) => selectColumn(c, event.shiftKey)}>
              {columnLetters(c)}
              <span className="bs-resize" onPointerDown={(event) => startResize(event, columns[c])} onClick={(event) => event.stopPropagation()} />
            </div>
          ))}
        </div>
        <div className="bs-fields" style={{ left: gutter, top: LETTER_H, height: FIELD_H }}>
          {shownColumns.map((c) => {
            const column = columns[c]
            const at = sortIndex(column.name)
            const key = at >= 0 ? view.sort[at] : null
            const hasFilter = view.filters.some((filter) => filter.column === column.name)
            const calc = c >= table.columns.length
            return (
              <div key={c} className={`bs-field${calc ? ' is-calc' : ''}`} style={{ left: edges[c] - left, width: widthOf(column) }} title={`${column.name} (${column.type})${calc ? ', computed' : ''}`}>
                <span className="bs-field__name">{column.name}</span>
                {key && <span className="bs-field__sort">{key.descending ? '↓' : '↑'}{view.sort.length > 1 ? at + 1 : ''}</span>}
                <button type="button" className={`bs-field__menu${hasFilter ? ' is-on' : ''}`} aria-label={`Sort and filter ${column.name}`} onClick={() => setMenu(menu === column.name ? null : column.name)}>{hasFilter ? '⏷' : '▾'}</button>
              </div>
            )
          })}
        </div>

        {/* row numbers */}
        <div className="bs-gutter" style={{ width: gutter, top: LETTER_H + FIELD_H }}>
          {Array.from({ length: visibleRows }, (_, i) => {
            const r = firstRow + i
            return (
              <div key={r} className={`bs-rownum${r >= sel.r0 && r <= sel.r1 ? ' is-sel' : ''}`} style={{ top: i * ROW_H - offset, height: ROW_H }} onClick={(event) => selectRow(r, event.shiftKey)}>
                {(r + 2).toLocaleString('en-US')}
              </div>
            )
          })}
        </div>

        {/* cells */}
        <div className="bs-body" style={{ left: gutter, top: LETTER_H + FIELD_H }}>
          <div className="bs-scroller" ref={scrollerRef} onScroll={onScroll} onPointerDown={() => { dragging.current = true }} onPointerUp={() => { dragging.current = false }}>
            <div style={{ width: totalWidth, height: barHeight }} />
          </div>
          <div className="bs-cells" style={{ width: size.width, height: size.height }} onPointerDown={onBodyDown} onPointerMove={onBodyMove} onPointerUp={onBodyUp} onDoubleClick={() => rootRef.current?.focus()}>
            {Array.from({ length: visibleRows }, (_, i) => {
              const r = firstRow + i
              const row = session?.peek(r)
              return (
                <div key={r} className="bs-row" style={{ top: i * ROW_H - offset, height: ROW_H }} aria-rowindex={r + 2}>
                  {shownColumns.map((c) => {
                    const kind = columns[c].kind
                    const value = row?.values[c]
                    const right = kind === 'number' || kind === 'date' || kind === 'datetime'
                    return (
                      <div
                        key={c}
                        className={`bs-cell${right ? ' is-num' : ''}${kind === 'boolean' ? ' is-bool' : ''}${inSel(r, c) && multiCell ? ' is-sel' : ''}${!row ? ' is-loading' : ''}`}
                        style={{ left: edges[c] - left, width: widthOf(columns[c]) }}
                      >
                        {row ? display(value, kind) : ''}
                      </div>
                    )
                  })}
                </div>
              )
            })}
            {rowCount > 0 && selection.focus.r >= firstRow && selection.focus.r <= firstRow + visibleRows && (
              <div className="bs-active" style={{ top: (selection.focus.r - firstRow) * ROW_H - offset, left: (edges[selection.focus.c] ?? 0) - left, width: widthOf(columns[selection.focus.c] ?? columns[0]), height: ROW_H }} />
            )}
            {!working && rowCount === 0 && <p className="bs-empty">{filtered ? 'No rows match the filters.' : 'No rows.'}</p>}
          </div>
        </div>

        {menuColumn && session && (
          <ColumnMenu
            key={menuColumn.name}
            column={menuColumn}
            left={Math.max(4, Math.min(size.width + gutter - 300, gutter + edges[menuIndex] - left))}
            top={LETTER_H + FIELD_H}
            session={session}
            view={view}
            sortBy={sortBy}
            clearSort={() => setView({ sort: view.sort.filter((key) => key.column !== menuColumn.name) })}
            setFilter={setFilter}
            removable={menuIndex >= table.columns.length}
            remove={() => {
              const calc = controller.data.store.calculatedColumns(unitId, table.id).find((column) => column.name === menuColumn.name)
              if (calc) controller.data.model.removeCalculatedColumn(calc.id)
              closeMenu()
            }}
            close={closeMenu}
          />
        )}
        {dialog === 'sort' && <SortDialog columns={columns} sort={view.sort} apply={(sort) => { setView({ sort }); closeDialog() }} close={closeDialog} />}
        {dialog === 'computed' && <ComputedDialog controller={controller} tableId={table.id} columns={columns} close={closeDialog} />}
        {dialog === 'summary' && <SummaryDialog controller={controller} unitId={unitId} sheetId={sheetId} columns={columns} filtered={filtered} close={closeDialog} />}
      </div>

      <div className="bs-status" style={{ height: STATUS_H }} data-testid="bigsheet-status">
        <span>{columnLetters(sel.c0)}{sel.r0 + 2}{multiCell ? `:${columnLetters(sel.c1)}${sel.r1 + 2}` : ''}</span>
        {multiCell && (stats
          ? <span className="bs-stats">
            {stats.numbers > 0 && <>Average: {number(stats.sum / stats.numbers)}</>}
            <span>Count: {formatCount(stats.count)}</span>
            {stats.numbers > 0 && <>
              <span>Sum: {number(stats.sum)}</span>
              <span>Min: {number(stats.min)}</span>
              <span>Max: {number(stats.max)}</span>
            </>}
          </span>
          : <span className="bs-stats">Calculating…</span>)}
        <span className="bs-status__hint">Data sheet: {formatCount(table.rowCount)} rows in the database. Formulas elsewhere can use =SUM({quoteName(active.name)}!{columnLetters(0)}:{columnLetters(0)}), COUNTIFS, XLOOKUP…</span>
      </div>
    </div>
  )
}

function quoteName(name: string): string {
  return /^[A-Za-z_][A-Za-z0-9_.]*$/.test(name) ? name : `'${name.replace(/'/g, "''")}'`
}

/** Index of the first edge greater than `x`. */
function upperBound(edges: number[], x: number): number {
  let lo = 0
  let hi = edges.length
  while (lo < hi) {
    const mid = (lo + hi) >> 1
    if (edges[mid] > x) hi = mid
    else lo = mid + 1
  }
  return lo
}

// ---------------------------------------------------------------- menus

interface MenuProps {
  column: Column
  left: number
  top: number
  session: SheetSession
  view: DataSheetView
  sortBy(column: string, descending: boolean, add?: boolean): void
  clearSort(): void
  setFilter(column: string, filter: Filter | null): void
  removable: boolean
  remove(): void
  close(): void
}

function ColumnMenu({ column, left, top, session, view, sortBy, clearSort, setFilter, removable, remove, close }: MenuProps) {
  const loadDistinct = useCallback(() => session.distinct(column.name), [session, column.name])
  const sorted = view.sort.some((key) => key.column === column.name)
  return (
    <div className="bs-popup" style={{ left, top }} role="menu" onKeyDown={(event) => event.key === 'Escape' && close()}>
      <div className="bs-popup__head">
        <strong>{column.name}</strong>
        <span className="bs-note">{column.type}</span>
        <button type="button" className="bs-link" onClick={close}>Close</button>
      </div>
      <div className="bs-row-buttons">
        <button type="button" className="bs-button" onClick={() => sortBy(column.name, false)}>Sort A → Z</button>
        <button type="button" className="bs-button" onClick={() => sortBy(column.name, true)}>Sort Z → A</button>
      </div>
      <div className="bs-row-buttons">
        {view.sort.length > 0 && !sorted && <button type="button" className="bs-link" onClick={() => sortBy(column.name, false, true)}>Then by this column</button>}
        {sorted && <button type="button" className="bs-link" onClick={clearSort}>Remove from sort</button>}
      </div>
      <h4>Filter</h4>
      <FilterEditor column={column} filter={view.filters.find((filter) => filter.column === column.name) ?? null} onChange={(filter) => setFilter(column.name, filter)} loadDistinct={loadDistinct} />
      {removable && <button type="button" className="bs-link bs-danger" onClick={remove}>Remove this computed column</button>}
    </div>
  )
}

function SortDialog({ columns, sort, apply, close }: { columns: Column[]; sort: SortKey[]; apply(sort: SortKey[]): void; close(): void }) {
  const [keys, setKeys] = useState<SortKey[]>(sort.length ? sort : [{ column: columns[0]?.name ?? '', descending: false }])
  const update = (i: number, change: Partial<SortKey>) => setKeys((current) => current.map((key, j) => (j === i ? { ...key, ...change } : key)))
  return (
    <div className="bs-dialog" role="dialog" aria-label="Sort">
      <h3>Sort</h3>
      <p className="bs-note">Sorting runs in the database; it changes what the sheet shows, not the table, and formulas over the sheet are not affected.</p>
      {keys.map((key, i) => (
        <div key={i} className="bs-form-row">
          <span className="bs-note">{i === 0 ? 'Sort by' : 'Then by'}</span>
          <select className="bs-input" value={key.column} onChange={(event) => update(i, { column: event.target.value })} aria-label={`Sort level ${i + 1} column`}>
            {columns.map((column) => <option key={column.name} value={column.name}>{column.name}</option>)}
          </select>
          <select className="bs-input" value={key.descending ? 'desc' : 'asc'} onChange={(event) => update(i, { descending: event.target.value === 'desc' })} aria-label={`Sort level ${i + 1} order`}>
            <option value="asc">A → Z / smallest first</option>
            <option value="desc">Z → A / largest first</option>
          </select>
          <button type="button" className="bs-link" onClick={() => setKeys((current) => current.filter((_, j) => j !== i))} aria-label="Remove level">Remove</button>
        </div>
      ))}
      <div className="bs-row-buttons">
        <button type="button" className="bs-link" onClick={() => setKeys((current) => [...current, { column: columns.find((column) => !current.some((key) => key.column === column.name))?.name ?? columns[0].name, descending: false }])}>Add level</button>
      </div>
      <div className="bs-dialog__buttons">
        <button type="button" className="bs-button" onClick={close}>Cancel</button>
        <button type="button" className="bs-button bs-button--primary" onClick={() => apply(keys.filter((key, i) => key.column && keys.findIndex((other) => other.column === key.column) === i))}>Sort</button>
      </div>
    </div>
  )
}

function ComputedDialog({ controller, tableId, columns, close }: { controller: BigSheetController; tableId: string; columns: Column[]; close(): void }) {
  const [name, setName] = useState('')
  const [expression, setExpression] = useState('')
  const [problem, setProblem] = useState<string | null>(null)
  const [busy, setBusy] = useState(false)
  const add = async () => {
    setBusy(true)
    const result = await controller.addComputedColumn(tableId, name, expression)
    setBusy(false)
    if (result) setProblem(result)
    else close()
  }
  return (
    <div className="bs-dialog" role="dialog" aria-label="Computed column">
      <h3>Computed column</h3>
      <p className="bs-note">Calculated for every row by the database, like a column of the table. Refer to columns as [Name].</p>
      <label className="bs-form-row">Name <input className="bs-input" value={name} onChange={(event) => setName(event.target.value)} autoFocus /></label>
      <label className="bs-form-col">Expression
        <textarea className="bs-input" rows={3} spellCheck={false} value={expression} placeholder="[amount] * 1.2" onChange={(event) => setExpression(event.target.value)} />
      </label>
      <p className="bs-note">Columns: {columns.map((column) => `[${column.name}]`).join(', ')}</p>
      <details className="bs-note"><summary>Functions</summary>{FUNCTION_NAMES.join(', ')}; if … then … else …, and, or, not, &amp;</details>
      {problem && <p className="bs-note bs-danger" role="alert">{problem}</p>}
      <div className="bs-dialog__buttons">
        <button type="button" className="bs-button" onClick={close}>Cancel</button>
        <button type="button" className="bs-button bs-button--primary" disabled={busy || !name.trim() || !expression.trim()} onClick={() => void add()}>Add column</button>
      </div>
    </div>
  )
}

const AGGREGATES = Object.keys(AGGREGATE_LABELS) as SummaryAggregate[]

function SummaryDialog({ controller, unitId, sheetId, columns, filtered, close }: { controller: BigSheetController; unitId: string; sheetId: string; columns: Column[]; filtered: boolean; close(): void }) {
  const textual = columns.filter((column) => column.kind !== 'number')
  const [groups, setGroups] = useState<string[]>(textual[0] ? [textual[0].name] : [])
  const numeric = columns.find((column) => column.kind === 'number')
  const [values, setValues] = useState<Array<{ column: string; aggregate: SummaryAggregate }>>(numeric ? [{ column: numeric.name, aggregate: 'sum' }] : [{ column: columns[0]?.name ?? '', aggregate: 'count' }])
  const [busy, setBusy] = useState(false)
  const run = async () => {
    setBusy(true)
    try {
      if (await controller.summarize(unitId, sheetId, { groups, values })) close()
    } catch (error) {
      controller.notify(cleanDbMessage(error), 'error')
    } finally {
      setBusy(false)
    }
  }
  return (
    <div className="bs-dialog" role="dialog" aria-label="Summarize">
      <h3>Summarize to a new sheet</h3>
      <p className="bs-note">A group-by over {filtered ? 'the rows that pass the filters' : 'every row'}, written as values to a new normal sheet.</p>
      <div className="bs-form-col">
        <span>Group by</span>
        <div className="bs-checks">
          {columns.map((column) => (
            <label key={column.name}>
              <input type="checkbox" checked={groups.includes(column.name)} onChange={(event) => setGroups((current) => (event.target.checked ? [...current, column.name] : current.filter((name) => name !== column.name)))} />
              {column.name}
            </label>
          ))}
        </div>
      </div>
      <div className="bs-form-col">
        <span>Values</span>
        {values.map((value, i) => (
          <div key={i} className="bs-form-row">
            <select className="bs-input" value={value.aggregate} onChange={(event) => setValues((current) => current.map((v, j) => (j === i ? { ...v, aggregate: event.target.value as SummaryAggregate } : v)))} aria-label="Aggregate">
              {AGGREGATES.map((aggregate) => <option key={aggregate} value={aggregate}>{AGGREGATE_LABELS[aggregate]}</option>)}
            </select>
            <span className="bs-note">of</span>
            <select className="bs-input" value={value.column} onChange={(event) => setValues((current) => current.map((v, j) => (j === i ? { ...v, column: event.target.value } : v)))} aria-label="Column">
              {columns.map((column) => <option key={column.name} value={column.name}>{column.name}</option>)}
            </select>
            <button type="button" className="bs-link" onClick={() => setValues((current) => current.filter((_, j) => j !== i))}>Remove</button>
          </div>
        ))}
        <button type="button" className="bs-link" onClick={() => setValues((current) => [...current, { column: numeric?.name ?? columns[0].name, aggregate: 'sum' }])}>Add value</button>
      </div>
      <div className="bs-dialog__buttons">
        <button type="button" className="bs-button" onClick={close}>Cancel</button>
        <button type="button" className="bs-button bs-button--primary" disabled={busy} onClick={() => void run()}>Create sheet</button>
      </div>
    </div>
  )
}
