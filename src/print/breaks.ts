/**
 * Page breaks on the grid.
 *
 * - Page Break Preview: the printed area framed in blue, everything else
 *   greyed, a "Page N" mark on each page, dashed lines for automatic breaks
 *   and solid ones for manual breaks. A break line can be dragged: dragging
 *   an automatic break makes it a manual one where it is dropped, dragging a
 *   manual break moves it, and dragging either off the printed area removes
 *   it. Each drag is one undoable change.
 * - Normal view, after the sheet was printed or previewed: thin dashed lines
 *   where pages break, as Excel shows them.
 *
 * Drawn as an SVG layer over the sheet canvas (like the audit arrows), placed
 * with Univer's own row and column layout, scroll position, zoom and frozen
 * panes. The layer ignores the mouse; drags are picked up by a capture-phase
 * listener that takes only presses on a break line.
 */
import type { FUniver, IDisposable, Injector } from '@univerjs/presets'
import { CommandType } from '@univerjs/presets'
import { createProjection, type Projection, type ViewMetrics } from '../audit/arrows/geometry'
import { liveMetrics } from './metrics'
import { type CellRange } from './model'
import { type Pagination, paginate } from './paginate'
import type { PrintStore } from './store'

export type BreakView = 'normal' | 'preview'

interface Frame {
  unitId: string
  sheetId: string
  projection: Projection
  zoom: number
  width: number
  height: number
}

interface BreakLine {
  axis: 'row' | 'column'
  /** Index that starts the next page. */
  index: number
  manual: boolean
  area: CellRange
  /** Pixel position of the line and its extent across. */
  at: number
  from: number
  to: number
}

interface Drag {
  line: BreakLine
  /** Index the break would move to. */
  target: number
  pointerId: number
}

const BLUE = '#1f5fbf'
const HIT = 4

/** Mutations after which page breaks may move. */
const LAYOUT = /^sheet\.mutation\.(set-row-|set-col-|set-worksheet-row-|set-worksheet-col-|insert-|remove-|move-|set-frozen|set-range-values|add-worksheet-merge|remove-worksheet-merge|set-style)|^drawing|sheet-drawing|print\.mutation/

export class PageBreakLayer {
  private readonly disposables: IDisposable[] = []
  private readonly svg = document.createElementNS('http://www.w3.org/2000/svg', 'svg')
  private readonly views = new Map<string, BreakView>()
  /** Sheets that were printed or previewed: normal view shows their breaks. */
  private readonly shown = new Set<string>()
  private frameRequest = 0
  private timer = 0
  private disposed = false
  private lastFrame: Frame | null = null
  private lines: BreakLine[] = []
  private drag: Drag | null = null
  private cache: { key: string; version: number; pagination: Pagination } | null = null
  private version = 0
  private readonly listeners = new Set<() => void>()

  constructor(private readonly api: FUniver, private readonly injector: Injector, private readonly store: PrintStore) {
    this.svg.setAttribute('aria-hidden', 'true')
    this.svg.style.cssText = 'position:absolute;z-index:9;overflow:hidden;pointer-events:none'
    const schedule = () => this.schedule()
    const invalidate = () => {
      this.version++
      this.schedule()
    }
    this.disposables.push(
      api.addEvent(api.Event.Scroll, schedule),
      api.addEvent(api.Event.SheetZoomChanged, schedule),
      api.addEvent(api.Event.SheetSkeletonChanged, invalidate),
      api.addEvent(api.Event.ActiveSheetChanged, schedule),
      api.addEvent(api.Event.WorkbookCreated, schedule),
      api.addEvent(api.Event.WorkbookDisposed, ({ unitId }) => {
        this.views.delete(unitId)
        for (const key of [...this.shown]) if (key.startsWith(`${unitId}|`)) this.shown.delete(key)
        schedule()
      }),
      api.addEvent(api.Event.CommandExecuted, (command) => {
        if (command.type === CommandType.MUTATION && LAYOUT.test(command.id)) invalidate()
      }),
      { dispose: store.subscribe(invalidate) },
    )
    window.addEventListener('resize', schedule)
    this.disposables.push({ dispose: () => window.removeEventListener('resize', schedule) })
    const listen = <K extends 'pointerdown' | 'pointermove' | 'pointerup' | 'mousemove' | 'pointercancel'>(type: K, listener: (event: DocumentEventMap[K]) => void) => {
      document.addEventListener(type, listener, true)
      this.disposables.push({ dispose: () => document.removeEventListener(type, listener, true) })
    }
    listen('pointerdown', (event) => this.onDown(event))
    listen('pointermove', (event) => this.onMove(event))
    listen('mousemove', (event) => {
      if (this.drag || this.hitAt(event)) stop(event)
    })
    listen('pointerup', (event) => this.onUp(event))
    listen('pointercancel', () => {
      this.drag = null
      this.schedule()
    })
  }

  // ------------------------------------------------------------------ view state

  view(unitId: string): BreakView {
    return this.views.get(unitId) ?? 'normal'
  }

  setView(unitId: string, view: BreakView): void {
    if (this.view(unitId) === view) return
    if (view === 'normal') this.views.delete(unitId)
    else this.views.set(unitId, view)
    this.emit()
    this.schedule()
  }

  /** After a print or preview, normal view shows where pages break. */
  markShown(unitId: string, sheetId: string): void {
    this.shown.add(`${unitId}|${sheetId}`)
    this.schedule()
  }

  subscribe(listener: () => void): () => void {
    this.listeners.add(listener)
    return () => this.listeners.delete(listener)
  }

  private emit(): void {
    for (const listener of [...this.listeners]) listener()
  }

  /** The active sheet's pages (cached until the sheet or its settings change). */
  pagination(unitId: string, sheetId: string): Pagination | null {
    const workbook = this.api.getWorkbook(unitId)?.getWorkbook()
    const worksheet = workbook?.getSheetBySheetId(sheetId)
    if (!workbook || !worksheet) return null
    const key = `${unitId}|${sheetId}`
    if (this.cache && this.cache.key === key && this.cache.version === this.version) return this.cache.pagination
    const pagination = paginate(liveMetrics(this.injector, worksheet), this.store.settings(unitId, sheetId))
    this.cache = { key, version: this.version, pagination }
    return pagination
  }

  dispose(): void {
    this.disposed = true
    cancelAnimationFrame(this.frameRequest)
    clearTimeout(this.timer)
    this.disposables.forEach((d) => d.dispose())
    this.disposables.length = 0
    this.svg.remove()
    this.listeners.clear()
  }

  schedule(): void {
    if (this.disposed || this.frameRequest) return
    const run = () => {
      cancelAnimationFrame(this.frameRequest)
      clearTimeout(this.timer)
      this.frameRequest = 0
      if (!this.disposed) this.paint()
    }
    this.frameRequest = requestAnimationFrame(run)
    this.timer = window.setTimeout(run, 60)
  }

  /** Paints now (tests and screenshots). */
  flush(): { lines: Array<{ axis: 'row' | 'column'; index: number; manual: boolean }>; pages: number } {
    cancelAnimationFrame(this.frameRequest)
    clearTimeout(this.timer)
    this.frameRequest = 0
    this.paint()
    const frame = this.lastFrame
    const pages = frame ? this.pagination(frame.unitId, frame.sheetId)?.pages.length ?? 0 : 0
    return { lines: this.lines.map(({ axis, index, manual }) => ({ axis, index, manual })), pages }
  }

  /** Where a break line is on screen, for tests that drag it: client coordinates of its middle. */
  locate(axis: 'row' | 'column', index: number): { x: number; y: number } | null {
    const surface = this.surface()
    const line = this.lines.find((l) => l.axis === axis && l.index === index)
    if (!surface || !line) return null
    const rect = surface.canvas.getBoundingClientRect()
    const mid = (line.from + line.to) / 2
    return axis === 'row' ? { x: rect.left + mid, y: rect.top + line.at } : { x: rect.left + line.at, y: rect.top + mid }
  }

  // ------------------------------------------------------------------ painting

  private surface(): { canvas: HTMLElement; box: HTMLElement; host: HTMLElement } | null {
    const fWorkbook = this.api.getActiveWorkbook()
    const canvas = fWorkbook ? document.getElementById(`univer-sheet-main-canvas_${fWorkbook.getId()}`) : null
    const box = canvas?.parentElement ?? null
    const host = box?.parentElement ?? null
    return canvas && box && host ? { canvas, box, host } : null
  }

  private measure(surface: { box: HTMLElement }): Frame | null {
    const fWorkbook = this.api.getActiveWorkbook()
    const fSheet = fWorkbook?.getActiveSheet()
    const skeleton = fSheet?.getSkeleton() as unknown as {
      rowHeaderWidth: number
      columnHeaderHeight: number
      rowHeightAccumulation: number[]
      columnWidthAccumulation: number[]
    } | null | undefined
    if (!fWorkbook || !fSheet || !skeleton?.rowHeightAccumulation || !skeleton.columnWidthAccumulation) return null
    const rows = skeleton.rowHeightAccumulation
    const columns = skeleton.columnWidthAccumulation
    const sheet = fSheet.getSheet()
    const rowCount = Math.min(sheet.getRowCount(), rows.length)
    const columnCount = Math.min(sheet.getColumnCount(), columns.length)
    const zoom = fSheet.getZoom() || 1
    const metrics: ViewMetrics = {
      zoom,
      headerWidth: skeleton.rowHeaderWidth,
      headerHeight: skeleton.columnHeaderHeight,
      rowTop: (row) => skeleton.columnHeaderHeight + (row <= 0 ? 0 : rows[Math.min(row, rowCount) - 1]),
      columnLeft: (column) => skeleton.rowHeaderWidth + (column <= 0 ? 0 : columns[Math.min(column, columnCount) - 1]),
      rowCount,
      columnCount,
      freeze: fSheet.getFreeze(),
      scroll: fSheet.getScrollState(),
      width: surface.box.offsetWidth,
      height: surface.box.offsetHeight,
    }
    return { unitId: fWorkbook.getId(), sheetId: fSheet.getSheetId(), projection: createProjection(metrics), zoom, width: metrics.width, height: metrics.height }
  }

  private paint(): void {
    const surface = this.surface()
    const unitId = this.api.getActiveWorkbook()?.getId()
    const sheetId = this.api.getActiveWorkbook()?.getActiveSheet()?.getSheetId()
    const mode = unitId ? this.view(unitId) : 'normal'
    const wanted = !!unitId && !!sheetId && (mode === 'preview' || this.shown.has(`${unitId}|${sheetId}`))
    const frame = surface && wanted ? this.measure(surface) : null
    this.lastFrame = frame
    if (!surface || !frame) {
      this.svg.remove()
      this.lines = []
      return
    }
    if (this.svg.parentElement !== surface.host) surface.host.appendChild(this.svg)
    const { box } = surface
    this.svg.style.left = `${box.offsetLeft}px`
    this.svg.style.top = `${box.offsetTop}px`
    this.svg.style.width = `${box.offsetWidth}px`
    this.svg.style.height = `${box.offsetHeight}px`
    this.svg.setAttribute('viewBox', `0 0 ${box.offsetWidth} ${box.offsetHeight}`)
    const pagination = this.pagination(frame.unitId, frame.sheetId)
    this.svg.innerHTML = pagination ? this.markup(frame, pagination, mode) : ''
  }

  private markup(frame: Frame, pagination: Pagination, mode: BreakView): string {
    const { projection } = frame
    const lines: BreakLine[] = []
    const parts: string[] = []
    const cellBox = (range: CellRange) => projection.box(range)
    const clipX = projection.box({ startRow: 0, endRow: 0, startColumn: 0, endColumn: 0 }).left
    const clipY = projection.box({ startRow: 0, endRow: 0, startColumn: 0, endColumn: 0 }).top
    const headerX = Math.min(clipX, projection.pane.x)
    const headerY = Math.min(clipY, projection.pane.y)

    for (const layout of pagination.areas) {
      const area = layout.area
      const outer = cellBox(area)
      layout.rows.forEach((segment, i) => {
        if (i === 0) return
        const y = cellBox({ startRow: segment.start, endRow: segment.start, startColumn: area.startColumn, endColumn: area.startColumn }).top
        lines.push({ axis: 'row', index: segment.start, manual: segment.manual, area, at: y, from: outer.left, to: outer.right })
      })
      layout.columns.forEach((segment, i) => {
        if (i === 0) return
        const x = cellBox({ startRow: area.startRow, endRow: area.startRow, startColumn: segment.start, endColumn: segment.start }).left
        lines.push({ axis: 'column', index: segment.start, manual: segment.manual, area, at: x, from: outer.top, to: outer.bottom })
      })
    }
    this.lines = lines

    if (mode === 'preview') {
      // Grey outside the printed areas.
      const holes = pagination.areas.map((layout) => {
        const b = cellBox(layout.area)
        return `M${b.left} ${b.top}H${b.right}V${b.bottom}H${b.left}Z`
      }).join('')
      parts.push(`<path fill="rgba(128,128,128,0.35)" fill-rule="evenodd" d="M${headerX} ${headerY}H${frame.width}V${frame.height}H${headerX}Z${holes}"/>`)
      // Page numbers, large and faint, in the middle of each page.
      const size = Math.max(12, Math.min(72, 40 * frame.zoom))
      for (const page of pagination.pages) {
        const b = cellBox({ startRow: page.rows.start, endRow: page.rows.end, startColumn: page.columns.start, endColumn: page.columns.end })
        if (b.right - b.left < 40 || b.bottom - b.top < 24 || b.right < 0 || b.bottom < 0 || b.left > frame.width || b.top > frame.height) continue
        const fit = Math.min(size, (b.right - b.left) / 4, (b.bottom - b.top) / 1.5)
        parts.push(`<text x="${(b.left + b.right) / 2}" y="${(b.top + b.bottom) / 2}" text-anchor="middle" dominant-baseline="middle" font-family="Arial, sans-serif" font-size="${fit}" font-weight="bold" fill="rgba(110,110,110,0.45)">Page ${page.number}</text>`)
      }
      for (const layout of pagination.areas) {
        const b = cellBox(layout.area)
        parts.push(`<rect x="${b.left}" y="${b.top}" width="${Math.max(0, b.right - b.left)}" height="${Math.max(0, b.bottom - b.top)}" fill="none" stroke="${BLUE}" stroke-width="3"/>`)
      }
      for (const line of lines) parts.push(lineMarkup(line, BLUE, 2.5, line.manual ? undefined : '8 5'))
    } else {
      for (const line of lines) parts.push(lineMarkup(line, line.manual ? '#1f1f1f' : '#3c3c3c', 1.5, line.manual ? '8 3' : '4 3'))
    }
    const drag = this.drag
    if (drag) {
      const at = drag.line.axis === 'row'
        ? cellBox({ startRow: drag.target, endRow: drag.target, startColumn: drag.line.area.startColumn, endColumn: drag.line.area.startColumn }).top
        : cellBox({ startRow: drag.line.area.startRow, endRow: drag.line.area.startRow, startColumn: drag.target, endColumn: drag.target }).left
      parts.push(lineMarkup({ ...drag.line, at }, '#d83b01', 2.5))
    }
    return `<defs><clipPath id="pr-clip"><rect x="${headerX}" y="${headerY}" width="${Math.max(0, frame.width - headerX)}" height="${Math.max(0, frame.height - headerY)}"/></clipPath></defs><g clip-path="url(#pr-clip)">${parts.join('')}</g>`
  }

  // ------------------------------------------------------------------ dragging

  private pointOf(event: MouseEvent): { x: number; y: number; canvas: HTMLElement } | null {
    const surface = this.surface()
    if (!surface || event.target !== surface.canvas) return null
    const rect = surface.canvas.getBoundingClientRect()
    return { x: event.clientX - rect.left, y: event.clientY - rect.top, canvas: surface.canvas }
  }

  private hitAt(event: MouseEvent): BreakLine | null {
    const frame = this.lastFrame
    if (!frame || this.view(frame.unitId) !== 'preview') return null
    const point = this.pointOf(event)
    if (!point) return null
    let best: BreakLine | null = null
    let distance = HIT + 1
    for (const line of this.lines) {
      const along = line.axis === 'row' ? point.x : point.y
      if (along < Math.min(line.from, line.to) || along > Math.max(line.from, line.to)) continue
      const d = Math.abs((line.axis === 'row' ? point.y : point.x) - line.at)
      if (d < distance) {
        distance = d
        best = line
      }
    }
    if (best) point.canvas.style.cursor = best.axis === 'row' ? 'row-resize' : 'col-resize'
    return best
  }

  /** Row (column) edge nearest to the pointer, within the line's print area plus one past each end. */
  private nearest(line: BreakLine, point: { x: number; y: number }): number {
    const frame = this.lastFrame!
    const { area } = line
    const start = line.axis === 'row' ? area.startRow : area.startColumn
    const end = line.axis === 'row' ? area.endRow + 1 : area.endColumn + 1
    const edge = (i: number) => line.axis === 'row'
      ? frame.projection.box({ startRow: i, endRow: i, startColumn: area.startColumn, endColumn: area.startColumn }).top
      : frame.projection.box({ startRow: area.startRow, endRow: area.startRow, startColumn: i, endColumn: i }).left
    const target = line.axis === 'row' ? point.y : point.x
    let low = start
    let high = end
    while (low < high) {
      const mid = (low + high) >> 1
      if (edge(mid) < target) low = mid + 1
      else high = mid
    }
    const before = Math.max(start, low - 1)
    return Math.abs(edge(before) - target) <= Math.abs(edge(low) - target) ? before : low
  }

  private onDown(event: PointerEvent): void {
    if (event.button !== 0) return
    const line = this.hitAt(event)
    if (!line) return
    stop(event)
    this.drag = { line, target: line.index, pointerId: event.pointerId }
    this.schedule()
  }

  private onMove(event: PointerEvent): void {
    const drag = this.drag
    if (!drag) {
      if (this.hitAt(event)) stop(event)
      return
    }
    stop(event)
    const surface = this.surface()
    if (!surface) return
    const rect = surface.canvas.getBoundingClientRect()
    const target = this.nearest(drag.line, { x: event.clientX - rect.left, y: event.clientY - rect.top })
    if (target !== drag.target) {
      drag.target = target
      this.schedule()
    }
  }

  private onUp(event: PointerEvent): void {
    const drag = this.drag
    if (!drag) return
    stop(event)
    this.drag = null
    const frame = this.lastFrame
    if (frame) this.moveBreak(frame.unitId, frame.sheetId, drag.line.axis, drag.line.index, drag.target, drag.line.area)
    this.schedule()
  }

  /**
   * Moves the break that starts a page at `from` to `to`, as Excel does when a
   * break line is dragged: the result is a manual break, and a break dropped
   * on the edge of the print area is removed. One undo step.
   */
  moveBreak(unitId: string, sheetId: string, axis: 'row' | 'column', from: number, to: number, area?: CellRange): boolean {
    if (from === to) return false
    const key = axis === 'row' ? 'rowBreaks' : 'colBreaks'
    const first = area ? (axis === 'row' ? area.startRow : area.startColumn) : 0
    const last = area ? (axis === 'row' ? area.endRow : area.endColumn) : Number.MAX_SAFE_INTEGER
    return this.store.update(unitId, sheetId, (current) => {
      const breaks = new Set(current[key] ?? [])
      breaks.delete(from)
      if (to > first && to <= last) breaks.add(to)
      return { ...current, [key]: [...breaks] }
    })
  }
}

function lineMarkup(line: BreakLine, color: string, width: number, dash?: string): string {
  const d = dash ? ` stroke-dasharray="${dash}"` : ''
  return line.axis === 'row'
    ? `<line x1="${line.from}" y1="${line.at}" x2="${line.to}" y2="${line.at}" stroke="${color}" stroke-width="${width}"${d}/>`
    : `<line x1="${line.at}" y1="${line.from}" x2="${line.at}" y2="${line.to}" stroke="${color}" stroke-width="${width}"${d}/>`
}

function stop(event: Event): void {
  event.preventDefault()
  event.stopPropagation()
}
