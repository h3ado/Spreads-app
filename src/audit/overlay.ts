/**
 * One SVG layer over the sheet canvas, shared by the tracer arrows and the
 * error indicators. It is view state only: nothing here touches the workbook.
 *
 * Univer draws the grid on a canvas and offers no drawing hook above it that
 * follows cells, so this is a DOM overlay, positioned the same way as the
 * outline gutter (src/tools/outline/gutter.ts): row and column edges are read
 * from Univer's own layout (in unscaled sheet units, hidden rows already taking
 * no space) and turned into pixels with the scroll position, zoom and frozen
 * panes (arrows/geometry.ts). It repaints on the next animation frame after
 * anything that can move a cell on screen.
 *
 * The layer ignores the mouse, so the grid underneath works as if it were not
 * there; painters that want clicks get them through `hit`, tested against the
 * shapes they drew.
 */
import type { FUniver, IDisposable } from '@univerjs/presets'
import { CommandType } from '@univerjs/presets'
import { pointerDragging, watchMotion } from '../app/motion'
import { createProjection, type Point, type Projection, type ViewMetrics } from './arrows/geometry'

export interface Frame {
  unitId: string
  sheetId: string
  projection: Projection
  zoom: number
  /** Rows and columns that can currently be seen, scrolling pane and frozen panes together. */
  visible: Array<{ startRow: number; endRow: number; startColumn: number; endColumn: number }>
}

export interface Painter {
  /** SVG markup for this frame. */
  paint(frame: Frame): string
  /** A mouse event on the grid at `point` (canvas pixels). Return true if it was used; the grid then does not get it. */
  hit?(type: 'click' | 'dblclick' | 'move', point: Point, frame: Frame, event: MouseEvent): boolean
}

/** Mutations after which a cell may sit somewhere else on screen. */
const LAYOUT_MUTATIONS = /^sheet\.mutation\.(set-row-|set-col-|set-worksheet-row-|set-worksheet-col-|insert-|remove-|move-|set-frozen|set-range-values|add-worksheet-merge|remove-worksheet-merge)/

export class SheetOverlay {
  private readonly disposables: IDisposable[] = []
  private readonly painters: Painter[] = []
  private readonly svg = document.createElementNS('http://www.w3.org/2000/svg', 'svg')
  private host: HTMLElement | null = null
  private frameRequest = 0
  private timer = 0
  private disposed = false
  private lastFrame: Frame | null = null
  private stats = { paints: 0, lastMs: 0 }
  /** What was last written to the layer, so a repaint that changes nothing touches no DOM (scrolling repaints every frame). */
  private written = { css: '', viewBox: '', markup: '' }

  constructor(private readonly api: FUniver) {
    this.svg.setAttribute('class', 'au-overlay')
    this.svg.setAttribute('aria-hidden', 'true')
    watchMotion()
    const schedule = () => this.schedule()
    this.disposables.push(
      api.addEvent(api.Event.Scroll, schedule),
      api.addEvent(api.Event.SheetZoomChanged, schedule),
      api.addEvent(api.Event.SheetSkeletonChanged, schedule),
      api.addEvent(api.Event.ActiveSheetChanged, schedule),
      api.addEvent(api.Event.WorkbookCreated, schedule),
      api.addEvent(api.Event.WorkbookDisposed, schedule),
      api.addEvent(api.Event.CommandExecuted, (command) => {
        if (command.type === CommandType.MUTATION && LAYOUT_MUTATIONS.test(command.id)) this.schedule()
      }),
    )
    window.addEventListener('resize', schedule)
    this.disposables.push({ dispose: () => window.removeEventListener('resize', schedule) })
    // Capture phase on the document, so a painter can take an event before the grid acts on it.
    const listen = <K extends 'click' | 'dblclick' | 'mousemove' | 'pointerdown' | 'pointerup' | 'mouseup'>(type: K, listener: (event: DocumentEventMap[K]) => void) => {
      document.addEventListener(type, listener, true)
      this.disposables.push({ dispose: () => document.removeEventListener(type, listener, true) })
    }
    listen('click', (event) => (this.swallowing() ? stop(event) : this.onMouse('click', event)))
    listen('mousemove', (event) => this.onMouse('mousemove', event))
    // A double-click is recognised on its second press: Univer starts editing the cell from the
    // pointer events of that press, before any `dblclick` event exists to be stopped.
    listen('pointerdown', (event) => {
      const now = performance.now()
      const second = now - this.lastPress.time < 450 && Math.hypot(event.clientX - this.lastPress.x, event.clientY - this.lastPress.y) < 6
      this.lastPress = { time: second ? 0 : now, x: event.clientX, y: event.clientY }
      if (second && event.button === 0 && this.onMouse('dblclick', event)) this.swallowUntil = now + 300
    })
    for (const type of ['pointerup', 'mouseup', 'dblclick'] as const) listen(type, (event) => {
      if (this.swallowing()) stop(event)
    })
  }

  add(painter: Painter): IDisposable {
    this.painters.push(painter)
    this.schedule()
    return {
      dispose: () => {
        const index = this.painters.indexOf(painter)
        if (index >= 0) this.painters.splice(index, 1)
        this.schedule()
      },
    }
  }

  dispose(): void {
    this.disposed = true
    cancelAnimationFrame(this.frameRequest)
    clearTimeout(this.timer)
    this.disposables.forEach((d) => d.dispose())
    this.disposables.length = 0
    this.svg.remove()
  }

  /** Repaints on the next frame. The timer covers a window in the background, where animation frames do not run. */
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

  /** Paints now, for callers that measure or screenshot straight after a change. */
  flush(): void {
    cancelAnimationFrame(this.frameRequest)
    clearTimeout(this.timer)
    this.frameRequest = 0
    if (!this.disposed) this.paint()
  }

  /** How often and how long the layer has painted; for the performance check. */
  metrics(): { paints: number; lastMs: number; elements: number } {
    return { ...this.stats, elements: this.svg.querySelectorAll('line, polygon, rect, circle, path').length }
  }

  frame(): Frame | null {
    return this.lastFrame
  }

  /** Where the layer sits inside its parent, for DOM elements a painter wants to put beside a cell. */
  placement(): { host: HTMLElement; left: number; top: number } | null {
    const surface = this.host && this.svg.isConnected ? this.surface() : null
    return surface ? { host: surface.host, left: surface.box.offsetLeft, top: surface.box.offsetTop } : null
  }

  /** The canvas of the workbook in view and the element the layer is placed in. */
  private surface(): { canvas: HTMLElement; box: HTMLElement; host: HTMLElement } | null {
    const fWorkbook = this.api.getActiveWorkbook()
    const canvas = fWorkbook ? document.getElementById(`univer-sheet-main-canvas_${fWorkbook.getId()}`) : null
    const box = canvas?.parentElement ?? null
    const host = box?.parentElement ?? null
    return canvas && box && host ? { canvas, box, host } : null
  }

  private measure(): Frame | null {
    const fWorkbook = this.api.getActiveWorkbook()
    const fSheet = fWorkbook?.getActiveSheet()
    const surface = this.surface()
    const skeleton = fSheet?.getSkeleton() as unknown as {
      rowHeaderWidth: number
      columnHeaderHeight: number
      rowHeightAccumulation: number[]
      columnWidthAccumulation: number[]
    } | null | undefined
    if (!fWorkbook || !fSheet || !surface || !skeleton?.rowHeightAccumulation || !skeleton.columnWidthAccumulation) return null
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
    const projection = createProjection(metrics)
    return { unitId: fWorkbook.getId(), sheetId: fSheet.getSheetId(), projection, zoom, visible: visibleSpans(metrics, projection) }
  }

  private paint(): void {
    const started = performance.now()
    const surface = this.surface()
    const frame = this.painters.length ? this.measure() : null
    this.lastFrame = frame
    if (!surface || !frame) {
      this.svg.remove()
      if (this.written.markup) this.svg.innerHTML = ''
      this.written = { css: '', viewBox: '', markup: '' }
      this.host = null
      return
    }
    if (surface.host !== this.host || !this.svg.isConnected) {
      // A new workbook has a new canvas: move the layer over to it.
      this.host = surface.host
      surface.host.appendChild(this.svg)
    }
    // Read the box once, before anything is written: several layers repaint in the same frame, and a
    // read after a write would make the browser lay the page out again for each of them.
    const { box } = surface
    const left = box.offsetLeft
    const top = box.offsetTop
    const width = box.offsetWidth
    const height = box.offsetHeight
    // Nothing is drawn over the headers: shapes are clipped to the cell area.
    const headerX = frame.projection.box({ startRow: 0, endRow: 0, startColumn: 0, endColumn: 0 })
    const clipLeft = Math.min(headerX.left, frame.projection.pane.x)
    const clipTop = Math.min(headerX.top, frame.projection.pane.y)
    const body = this.painters.map((painter) => painter.paint(frame)).join('')
    const markup = body
      ? `<defs><clipPath id="au-clip"><rect x="${clipLeft}" y="${clipTop}" width="${Math.max(0, width - clipLeft)}" height="${Math.max(0, height - clipTop)}"/></clipPath></defs>`
        + `<g clip-path="url(#au-clip)">${body}</g>`
      : ''
    const css = `left:${left}px;top:${top}px;width:${width}px;height:${height}px`
    const viewBox = `0 0 ${width} ${height}`
    if (css !== this.written.css) this.svg.style.cssText = css
    if (viewBox !== this.written.viewBox) this.svg.setAttribute('viewBox', viewBox)
    if (markup !== this.written.markup) this.svg.innerHTML = markup
    this.written = { css, viewBox, markup }
    this.stats.paints++
    this.stats.lastMs = performance.now() - started
  }

  /** The rest of a double-click that a painter took: its release, and the click and dblclick the browser derives from it. */
  private swallowing(): boolean {
    return performance.now() < this.swallowUntil
  }

  private lastPress = { time: 0, x: 0, y: 0 }
  private swallowUntil = 0

  /** Offers a mouse event on the grid to the painters. True if one of them used it (the event is then stopped). */
  private onMouse(type: 'click' | 'dblclick' | 'mousemove', event: MouseEvent): boolean {
    // Hover is not needed while something is being dragged, and measuring the canvas on every move
    // then forces a layout per event (Univer moves a dragged chart's box with left/top).
    if (type === 'mousemove' && pointerDragging()) return false
    const frame = this.lastFrame
    const surface = this.host ? this.surface() : null
    if (!frame || !surface || !this.painters.some((painter) => painter.hit)) return false
    // Only events aimed at the grid itself, not at a dialog or menu that happens to be above it.
    if (event.target !== surface.canvas) return false
    const rect = surface.canvas.getBoundingClientRect()
    const point = { x: event.clientX - rect.left, y: event.clientY - rect.top }
    for (const painter of this.painters) {
      if (painter.hit?.(type === 'mousemove' ? 'move' : type, point, frame, event)) {
        if (type !== 'mousemove') stop(event)
        return true
      }
    }
    return false
  }
}

function stop(event: Event): void {
  event.preventDefault()
  event.stopPropagation()
}

/** First index whose far edge is past `pixel`, by bisection over a monotonic edge function. */
function firstPast(count: number, farEdge: (index: number) => number, pixel: number): number {
  let low = 0
  let high = count
  while (low < high) {
    const mid = (low + high) >> 1
    if (farEdge(mid) > pixel) high = mid
    else low = mid + 1
  }
  return low
}

/** The cell ranges on screen: the scrolling pane, plus the frozen rows, columns and corner when there are any. */
function visibleSpans(metrics: ViewMetrics, projection: Projection): Frame['visible'] {
  const { freeze, rowCount, columnCount } = metrics
  const frozenRows = freeze.ySplit > 0 && freeze.startRow > 0 ? [Math.max(0, freeze.startRow - freeze.ySplit), freeze.startRow - 1] : null
  const frozenColumns = freeze.xSplit > 0 && freeze.startColumn > 0 ? [Math.max(0, freeze.startColumn - freeze.xSplit), freeze.startColumn - 1] : null
  const firstRow = frozenRows ? freeze.startRow : 0
  const firstColumn = frozenColumns ? freeze.startColumn : 0
  const bottomOf = (row: number) => projection.box({ startRow: row, endRow: row, startColumn: firstColumn, endColumn: firstColumn }).bottom
  const rightOf = (column: number) => projection.box({ startRow: firstRow, endRow: firstRow, startColumn: column, endColumn: column }).right
  const span = (first: number, count: number, far: (index: number) => number, paneStart: number, size: number): [number, number] | null => {
    if (first >= count) return null
    const start = first + firstPast(count - first, (i) => far(first + i), paneStart)
    const end = Math.min(count - 1, first + firstPast(count - first, (i) => far(first + i), size))
    return start <= end ? [start, end] : null
  }
  const rows = span(firstRow, rowCount, bottomOf, projection.pane.y, metrics.height)
  const columns = span(firstColumn, columnCount, rightOf, projection.pane.x, metrics.width)
  const spans: Frame['visible'] = []
  const add = (r: number[] | null, c: number[] | null) => {
    if (r && c) spans.push({ startRow: r[0], endRow: r[1], startColumn: c[0], endColumn: c[1] })
  }
  add(rows, columns)
  add(frozenRows, columns)
  add(rows, frozenColumns)
  add(frozenRows, frozenColumns)
  return spans
}
