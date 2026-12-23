/**
 * Page Layout view (View › Page Layout, and the status bar's button): the sheet as the pages it
 * prints on, side by side, to work on. A layer over the grid's canvas; the grid is still there
 * beneath and stays the single truth. The selection, the cell editor, the keyboard, copy and paste
 * and every command are Univer's (./univer.ts); the pages are what printing draws (./drawing.ts);
 * which pages there are and where is ./model.ts; headers and footers are edited by ./headerfooter.ts.
 *
 * Only pages in or near the window exist. One scroll area holds them; the column letters and the
 * top ruler, and the row numbers and the left ruler, are sticky strips in it, so they never lag
 * behind a scroll. Everything is drawn in animation frames, and a frame that has drawn pages for
 * DRAW_MS leaves the rest to the next.
 *
 * Inert here (Excel does them, or the grid does): dragging a selection by its border, moving and
 * opening charts, pictures, slicers and controls, the arrow of a list cell and the tick of a tick
 * box (type instead, or use the normal view), links, and cells repeated as print titles.
 */
import type { FUniver, IDisposable, Injector, Workbook, Worksheet } from '@univerjs/presets'
import { CommandType } from '@univerjs/presets'
import { ConditionalFormattingViewModel } from '@univerjs/sheets-conditional-formatting'
import { columnName, rangeName } from '../../io/a1'
import { motionOn } from '../../app/motion'
import { easeZoom, isNotch, restZoom, wheelPixels, zoomTarget } from '../../univer/zoom-maths'
import { headerFooterFor, splitSections } from '../headerfooter'
import { PAGE_CSS } from '../html'
import { type CellRange, marginsOf, POINTS_PER_INCH, type PrintSettings } from '../model'
import type { PrintStore } from '../store'
import type { SheetViews } from '../views'
import { patchItems, SheetDrawing } from './drawing'
import { type Band, hfKey, type Section, SectionEditor, SECTIONS, withSection } from './headerfooter'
import {
  bandOf, buildGrid, cellAt, columnX, draggedMargin, extentOf, fillRange, GAP, type MarginSide, type PageGrid, pageIndexAt, pagesInView, pageStart, PX,
  rangeOnPage, rowY, rulerTicks, union, type ViewPage, wholeMerges, zoomedPlace,
} from './model'
import { MOVE, type ScreenBox, type Selected, type SelectKind, UniverSide, type ViewSelection } from './univer'

const RULER = 24
const HEADING = 24
/** Milliseconds of page drawing in one frame. */
const DRAW_MS = 12
/** How near an edge of a heading the pointer resizes, pixels. */
const EDGE = 4
const MAX_FILL = 12
const REST_MS = 160
/** The settings of a sheet that has none: one object, so "did they change" stays a comparison. */
const NO_SETTINGS: PrintSettings = {}
const SCROLL_COMMANDS = new Set(['sheet.command.scroll-to-cell', 'sheet.operation.scroll-to-range'])
/** Mutations after which rows, columns, merges or drawings may differ. */
const LAYOUT = /^sheet\.mutation\.(set-row-|set-col-|set-worksheet-row-|set-worksheet-col-|set-worksheet-col|insert-|remove-|move-|add-worksheet-merge|remove-worksheet-merge|set-worksheet-row|set-filter|re-calc-filter)|filter|drawing|row-visible|col-visible|row-hidden|col-hidden/
const SET_VALUES = 'sheet.mutation.set-range-values'

interface PageElement {
  root: HTMLElement
  paper: HTMLElement
  lines: SVGSVGElement
  drawing: HTMLElement
  over: SVGSVGElement
  hint: HTMLElement
  buttons: Map<string, HTMLButtonElement>
  items: string[]
  gridlines: string
  /** The state it was last drawn from. */
  version: number
  marks: string
  down: number
  across: number
}

interface Shown {
  key: string
  unitId: string
  sheetId: string
  workbook: Workbook
  worksheet: Worksheet
  drawing: SheetDrawing
  settings: PrintSettings
  grid: PageGrid
  zoom: number
}

type Drag =
  | { kind: 'select'; as: SelectKind; from: CellRange; keep: Selected[]; anchor: { row: number; column: number }; last: string; range: CellRange }
  | { kind: 'fill'; source: CellRange; target: CellRange | null }
  | { kind: 'pick' }
  | { kind: 'column' | 'row'; index: number; start: number; edge: number; min: number }
  /** `grip`: how far from the margin itself the marker was taken hold of. */
  | { kind: 'margin'; side: MarginSide; value: number; grip: number }

const el = (className: string, parent?: HTMLElement): HTMLDivElement => {
  const div = document.createElement('div')
  div.className = className
  parent?.append(div)
  return div
}
const svg = (className: string, parent: HTMLElement): SVGSVGElement => {
  const node = document.createElementNS('http://www.w3.org/2000/svg', 'svg')
  node.setAttribute('class', className)
  node.setAttribute('aria-hidden', 'true')
  parent.append(node)
  return node
}
const px = (value: number) => `${Math.round(value * 100) / 100}px`

export class PageLayoutView {
  private readonly root = el('pl')
  private readonly scroller = el('pl-scroll', this.root)
  private readonly sheet = el('pl-sheet', this.scroller)
  private readonly corner = el('pl-corner', this.sheet)
  private readonly top = el('pl-top', this.sheet)
  private readonly left = el('pl-left', this.sheet)
  private readonly pagesHost = el('pl-pages', this.sheet)
  private readonly guide = el('pl-guide', this.root)
  private readonly univer: UniverSide
  private readonly disposables: IDisposable[] = []
  private readonly elements = new Map<string, PageElement>()
  private host: HTMLElement | null = null
  private box: HTMLElement | null = null
  private readonly observer = new ResizeObserver(() => this.schedule())
  private shown: Shown | null = null
  /** Kept per sheet while the workbook is open: the scroll place and how far the pages have reached. */
  private readonly places = new Map<string, { left: number; top: number }>()
  private readonly reaches = new Map<string, { row: number; column: number }>()

  private frame = 0
  private timer = 0
  private disposed = false
  /** Bumped when page content may differ; every page element is redrawn from the current one. */
  private version = 1
  private layoutStale = false
  private gridStale = false
  /** Cells changed since the last frame (null: anywhere). */
  private touched: CellRange[] | null = []
  private stripsKey = ''
  private reveal: CellRange | null = null
  private editorMoved = false
  private drag: Drag | null = null
  private pointer: { x: number; y: number; event: PointerEvent } | null = null
  private edgeTimer = 0
  private hf: { editor: SectionEditor; key: string } | null = null
  private zoomGoal = 0
  private zoomEased = false
  private zoomFrame = 0
  private zoomRest: ReturnType<typeof setTimeout> | undefined
  /** Client point held still through a zoom; null holds the middle of the window. */
  private zoomAt: { x: number; y: number } | null = null
  private lastRange = ''
  private touchTap: { x: number; y: number } | null = null
  readonly stats = { opened: 0, drawn: 0, lastMs: 0 }

  constructor(private readonly api: FUniver, private readonly injector: Injector, private readonly store: PrintStore, private readonly views: SheetViews) {
    const { root } = this
    root.setAttribute('role', 'region')
    root.setAttribute('aria-label', 'Page Layout view')
    const style = document.createElement('style')
    style.textContent = PAGE_CSS
    root.append(style)
    this.guide.hidden = true
    this.corner.title = 'Select All'
    this.univer = new UniverSide(api, injector, (row, column, reveal) => this.screenBox(row, column, reveal))
    const sync = () => this.sync()
    this.disposables.push(
      { dispose: views.subscribe(sync) },
      { dispose: store.subscribe(() => { this.gridStale = true; this.changed(null) }) },
      api.addEvent(api.Event.ActiveSheetChanged, sync),
      api.addEvent(api.Event.WorkbookCreated, () => queueMicrotask(sync)),
      api.addEvent(api.Event.WorkbookDisposed, ({ unitId }) => {
        for (const map of [this.places, this.reaches]) for (const key of [...map.keys()]) if (key.startsWith(`${unitId}|`)) map.delete(key)
        this.sync()
      }),
      this.univer.listen((command) => this.onCommand(command)),
    )
    // Conditional formats with a formula are worked out after the change that called for them.
    if (injector.has(ConditionalFormattingViewModel)) {
      const formats = injector.get(ConditionalFormattingViewModel).markDirty$.subscribe(({ unitId, subUnitId }) => {
        if (this.shown?.unitId === unitId && this.shown.sheetId === subUnitId) this.changed(null)
      })
      this.disposables.push({ dispose: () => formats.unsubscribe() })
    }
    // Dashboard mode (a class on the body) and the phone layout (an attribute of the page) show the plain grid.
    const modes = new MutationObserver(sync)
    modes.observe(document.body, { attributes: true, attributeFilter: ['class'] })
    modes.observe(document.documentElement, { attributes: true, attributeFilter: ['data-layout'] })
    this.disposables.push({ dispose: () => modes.disconnect() })
    this.listenToPointer()
    if (import.meta.env.DEV) (window as unknown as { __pageLayout?: unknown }).__pageLayout = this
    sync()
  }

  dispose(): void {
    this.disposed = true
    this.hide()
    this.univer.dispose()
    this.disposables.forEach((d) => d.dispose())
    this.disposables.length = 0
    clearTimeout(this.zoomRest)
    cancelAnimationFrame(this.zoomFrame)
  }

  // ------------------------------------------------------------------ showing and hiding

  /** Shows, moves or hides the view to fit the sheet in front. */
  private sync(): void {
    if (this.disposed) return
    const plain = document.body.classList.contains('sa-dashboard-mode') || document.documentElement.dataset.layout === 'phone'
    const fWorkbook = this.api.getActiveWorkbook()
    const workbook = fWorkbook?.getWorkbook()
    const worksheet = workbook?.getActiveSheet()
    if (plain || !workbook || !worksheet || this.views.view() !== 'layout') return this.hide()
    const unitId = workbook.getUnitId()
    const sheetId = worksheet.getSheetId()
    const key = `${unitId}|${sheetId}`
    if (this.shown?.key !== key || this.shown.worksheet !== worksheet) {
      const started = performance.now()
      this.leaveSheet()
      const drawing = new SheetDrawing(this.injector, workbook, worksheet, () => this.changed(null))
      const settings = this.settingsOf(unitId, sheetId)
      this.shown = { key, unitId, sheetId, workbook, worksheet, drawing, settings, zoom: worksheet.getZoomRatio() || 1, grid: null as unknown as PageGrid }
      if (!this.place()) {
        // The grid is not on screen yet (a workbook being opened).
        this.leaveSheet()
        setTimeout(() => this.sync(), 60)
        return
      }
      this.makeGrid()
      this.version++
      const place = this.places.get(key)
      this.resize()
      if (place) this.scroller.scrollTo(place)
      else this.revealRange(this.selection()?.primary ?? null)
      this.lastRange = ''
      this.draw()
      // A cell being edited when the view changes keeps its editor, over its place on the page.
      this.univer.followEditor()
      this.stats.opened = performance.now() - started
    } else {
      this.stripsKey = ''
      this.schedule()
    }
  }

  private leaveSheet(): void {
    const { shown } = this
    if (!shown) return
    this.hf?.editor.finish(true)
    this.endDrag()
    this.places.set(shown.key, { left: this.scroller.scrollLeft, top: this.scroller.scrollTop })
    shown.drawing.dispose()
    this.shown = null
    this.elements.forEach(({ root }) => root.remove())
    this.elements.clear()
    this.top.replaceChildren()
    this.left.replaceChildren()
    this.stripsKey = ''
    this.layoutStale = this.gridStale = false
    this.touched = []
    this.reveal = null
    this.lastRange = ''
  }

  private hide(): void {
    const was = this.shown
    this.leaveSheet()
    cancelAnimationFrame(this.frame)
    clearTimeout(this.timer)
    this.frame = 0
    this.observer.disconnect()
    this.box = null
    this.host?.removeAttribute('data-page-layout')
    this.host = null
    this.root.remove()
    if (was) this.univer.followEditor()
  }

  /** Puts the layer over the grid's canvas (and the outline gutter beside it). False while there is no grid. */
  private place(): boolean {
    const { shown } = this
    if (!shown) return false
    const canvas = document.getElementById(`univer-sheet-main-canvas_${shown.unitId}`)
    const box = canvas?.parentElement
    const host = box?.parentElement
    if (!box || !host) return false
    if (this.host !== host) {
      this.host?.removeAttribute('data-page-layout')
      this.host = host
    }
    host.setAttribute('data-page-layout', '')
    if (this.root.parentElement !== host) {
      host.append(this.root)
      const place = this.places.get(shown.key)
      if (place) this.scroller.scrollTo(place)
    }
    if (this.box !== box) {
      this.observer.disconnect()
      this.observer.observe(box)
      this.observer.observe(host)
      this.box = box
    }
    const header = host.querySelector(':scope > header')?.getBoundingClientRect().height ?? 0
    this.root.style.top = px(header)
    return true
  }

  // ------------------------------------------------------------------ what changed

  private onCommand({ id, type, params }: { id: string; type?: number; params?: unknown }): void {
    const { shown } = this
    if (!shown) return
    const p = params as { unitId?: string; subUnitId?: string; range?: CellRange; cellValue?: Record<string, Record<string, unknown>> } | undefined
    if (p?.unitId && p.unitId !== shown.unitId) return
    if (id === 'sheet.operation.set-selections') {
      this.schedule()
      return
    }
    if (id === 'sheet.operation.set-zoom-ratio') return this.zoomed()
    if (SCROLL_COMMANDS.has(id) && p?.range && !this.drag) {
      this.reveal = p.range
      return this.schedule()
    }
    if (type !== CommandType.MUTATION) return
    if (id === SET_VALUES) {
      // Other sheets' values reach this one only through formulas, which come as their own change.
      if (p?.subUnitId && p.subUnitId !== shown.sheetId) return shown.drawing.picturesChanged()
      return this.changed(changedRanges(p?.cellValue))
    }
    if (LAYOUT.test(id)) this.layoutStale = true
    // Styles, conditional formats, gridlines, headings, sparklines, names…: draw again from what is there.
    this.changed(null)
  }

  /** Cells changed (null: anything may have). */
  private changed(ranges: CellRange[] | null): void {
    if (!this.shown) return
    this.touched = ranges && this.touched ? [...this.touched, ...ranges] : null
    this.version++
    this.schedule()
  }

  private schedule(): void {
    if (this.disposed || this.frame || !this.shown) return
    const run = () => {
      cancelAnimationFrame(this.frame)
      clearTimeout(this.timer)
      this.frame = 0
      if (!this.disposed && this.shown) this.draw()
    }
    this.frame = requestAnimationFrame(run)
    // A window in the background gets no frames.
    this.timer = window.setTimeout(run, 100)
  }

  // ------------------------------------------------------------------ geometry

  private settingsOf(unitId: string, sheetId: string): PrintSettings {
    return this.store.get(unitId).sheets[sheetId] ?? NO_SETTINGS
  }

  private selection(): ViewSelection | null {
    return this.shown && this.univer.selection(this.shown.workbook, this.shown.worksheet)
  }

  private get pageWidth(): number {
    return this.shown!.grid.paper.width * PX * this.shown!.zoom
  }

  private get pageHeight(): number {
    return this.shown!.grid.paper.height * PX * this.shown!.zoom
  }

  private headingsShown(): boolean {
    const config = this.shown!.worksheet.getConfig()
    return !config.rowHeader?.hidden && !config.columnHeader?.hidden
  }

  /** Room of the strips above and beside the pages. */
  private strips(): { top: number; left: number; ruler: number; headings: number; numbers: number } {
    const ruler = this.views.ruler ? RULER : 0
    const headings = this.headingsShown() ? HEADING : 0
    const last = this.shown!.grid.rows.at(-1)?.end ?? 0
    const numbers = headings ? Math.max(30, String(last + 1).length * 7.5 + 12) : 0
    return { top: ruler + headings, left: ruler + numbers, ruler, headings, numbers }
  }

  private makeGrid(): void {
    const shown = this.shown!
    const primary = this.selection()?.primary
    const reach = this.reaches.get(shown.key) ?? { row: 0, column: 0 }
    if (primary) {
      reach.row = Math.max(reach.row, primary.startRow)
      reach.column = Math.max(reach.column, primary.startColumn)
    }
    this.reaches.set(shown.key, reach)
    const { drawing: { metrics }, settings } = shown
    shown.grid = buildGrid(metrics, settings, { ...reach, extraDown: 1, extraAcross: 1 })
    // A small zoom or a large window: go on until the window is full of pages.
    const fill = (view: number, size: number) => Math.min(MAX_FILL, Math.ceil(view / (size + GAP)))
    const down = fill(this.scroller.clientHeight, this.pageHeight) - shown.grid.rows.length
    const across = fill(this.scroller.clientWidth, this.pageWidth) - shown.grid.columns.length
    if (down > 0 || across > 0) shown.grid = buildGrid(metrics, settings, { ...reach, extraDown: 1 + Math.max(0, down), extraAcross: 1 + Math.max(0, across) })
  }

  private resize(): void {
    const { grid } = this.shown!
    const { top, left } = this.strips()
    const width = extentOf(grid.columns.length, this.pageWidth)
    const height = extentOf(grid.rows.length, this.pageHeight)
    this.sheet.style.gridTemplateColumns = `${px(left)} ${px(width)}`
    this.sheet.style.gridTemplateRows = `${px(top)} ${px(height)}`
    this.sheet.style.width = px(left + width)
    this.sheet.style.height = px(top + height)
  }

  /** The part of the pages in the window, in pixels of the pages' area. */
  private window(): { x: number; y: number; width: number; height: number } {
    const { top, left } = this.strips()
    const s = this.scroller
    return { x: s.scrollLeft, y: s.scrollTop, width: Math.max(0, s.clientWidth - left), height: Math.max(0, s.clientHeight - top) }
  }

  /** A range's place in the pages' area (its part on the page of its first cell). */
  private placeOf(range: CellRange): { x: number; y: number; width: number; height: number } | null {
    const { grid, drawing, zoom } = this.shown!
    const down = bandOf(grid.rows, range.startRow)
    const across = bandOf(grid.columns, range.startColumn)
    const part = rangeOnPage(drawing.metrics, grid.page(down, across).page, range)
    if (!part) return null
    const k = PX * zoom
    return { x: pageStart(across, this.pageWidth) + part.x * k, y: pageStart(down, this.pageHeight) + part.y * k, width: part.width * k, height: part.height * k }
  }

  /** Scrolls just enough to have a cell in the window. */
  private revealRange(range: CellRange | null): void {
    if (!range || !this.shown) return
    const { grid } = this.shown
    if (range.startRow > (grid.rows.at(-1)?.end ?? 0) || range.startColumn > (grid.columns.at(-1)?.end ?? 0)) return
    const place = this.placeOf(range)
    if (!place) return
    const view = this.window()
    const along = (at: number, size: number, scroll: number, room: number) => {
      const pad = Math.min(GAP, Math.max(0, (room - size) / 2))
      if (at - pad < scroll) return at - pad
      return at + Math.min(size, room) + pad > scroll + room ? at + Math.min(size, room) + pad - room : scroll
    }
    const left = along(place.x, place.width, view.x, view.width)
    const top = along(place.y, place.height, view.y, view.height)
    if (left !== view.x || top !== view.y) this.scroller.scrollTo({ left, top, behavior: 'instant' })
  }

  /** For the cell editor and popups: where a cell is on the screen. */
  private screenBox(row: number, column: number, reveal: boolean): ScreenBox | null {
    const { shown } = this
    if (!shown?.grid || !this.root.isConnected) return null
    const cell = shown.worksheet.getCellInfoInMergeData(row, column)
    const range = { startRow: cell.startRow, endRow: cell.endRow, startColumn: cell.startColumn, endColumn: cell.endColumn }
    if (range.startRow > shown.grid.rows.at(-1)!.end || range.startColumn > shown.grid.columns.at(-1)!.end) {
      this.makeGrid()
      this.resize()
      if (range.startRow > shown.grid.rows.at(-1)!.end || range.startColumn > shown.grid.columns.at(-1)!.end) return null
    }
    if (reveal) this.revealRange(range)
    const place = this.placeOf(range)
    if (!place) return null
    const { x, y } = this.origin()
    return { left: x + place.x, top: y + place.y, right: x + place.x + place.width, bottom: y + place.y + place.height, scale: shown.zoom * shown.grid.scale }
  }

  /** Client position of the pages' area. */
  private origin(): { x: number; y: number } {
    const { top, left } = this.strips()
    const box = this.scroller.getBoundingClientRect()
    return { x: box.left + left - this.scroller.scrollLeft, y: box.top + top - this.scroller.scrollTop }
  }

  // ------------------------------------------------------------------ drawing

  private draw(): void {
    const { shown } = this
    if (!shown || !this.place()) return
    const started = performance.now()
    const settings = this.settingsOf(shown.unitId, shown.sheetId)
    if (settings !== shown.settings) {
      shown.settings = settings
      this.gridStale = true
    }
    if (this.layoutStale) {
      shown.drawing.layoutChanged()
      this.gridStale = true
    } else if (this.touched === null || this.touched.length) {
      if (shown.drawing.valuesChanged(this.touched ?? [])) this.gridStale = true
    }
    const selection = this.selection()
    const last = shown.grid
    const primary = selection?.primary
    if (primary && (primary.startRow > last.rows.at(-1)!.end || primary.startColumn > last.columns.at(-1)!.end)) this.gridStale = true
    const redrawn = this.layoutStale || this.gridStale
    if (this.gridStale) {
      this.makeGrid()
      this.version++
      this.stripsKey = ''
    }
    this.layoutStale = this.gridStale = false
    const touched = this.touched
    this.touched = []
    this.resize()
    this.follow(selection)
    this.drawPages(selection, touched, started)
    this.drawStrips(selection)
    if (this.editorMoved || redrawn) {
      this.editorMoved = false
      this.univer.followEditor()
    }
    this.stats.lastMs = performance.now() - started
  }

  /** The keyboard, the name box, Find or undo moved the selection: bring it into the window. */
  private follow(selection: ViewSelection | null): void {
    if (this.reveal) {
      this.revealRange(this.reveal)
      this.reveal = null
    }
    const range = selection?.ranges.at(-1)
    if (!selection || !range) return
    const key = JSON.stringify([range, selection.primary])
    if (key === this.lastRange) return
    const before = this.lastRange ? (JSON.parse(this.lastRange) as [Selected, CellRange])[0] : null
    this.lastRange = key
    if (this.drag || !before || range.kind !== 'cells') return
    // A growing selection is followed at the side that moved; else the active cell.
    const { primary } = selection
    const grew = range.endRow !== primary.endRow || range.endColumn !== primary.endColumn || range.startRow !== primary.startRow || range.startColumn !== primary.startColumn
    if (!grew) return this.revealRange(primary)
    const row = range.endRow !== before.endRow ? range.endRow : range.startRow !== before.startRow ? range.startRow : primary.startRow
    const column = range.endColumn !== before.endColumn ? range.endColumn : range.startColumn !== before.startColumn ? range.startColumn : primary.startColumn
    this.revealRange({ startRow: row, endRow: row, startColumn: column, endColumn: column })
  }

  private visiblePages(over = 0): { down: [number, number]; across: [number, number] } {
    const view = this.window()
    const { grid } = this.shown!
    return {
      down: pagesInView(view.y, view.height, this.pageHeight, grid.rows.length, over),
      across: pagesInView(view.x, view.width, this.pageWidth, grid.columns.length, over),
    }
  }

  private drawPages(selection: ViewSelection | null, touched: CellRange[] | null, started: number): void {
    const { grid, drawing, zoom } = this.shown!
    const seen = this.visiblePages()
    const near = this.visiblePages(Math.max(200, this.window().height / 2))
    const picked = this.univer.picked(this.shown!.workbook, this.shown!.worksheet)
    const wanted = new Set<string>()
    const jobs: Array<{ page: PageElement; view: ViewPage; rank: number }> = []
    for (let down = near.down[0]; down <= near.down[1]; down++) {
      for (let across = near.across[0]; across <= near.across[1]; across++) {
        const key = `${down}:${across}`
        wanted.add(key)
        let page = this.elements.get(key)
        if (!page) this.elements.set(key, (page = this.makePage(down, across)))
        const view = grid.page(down, across)
        page.root.style.transform = `translate(${px(pageStart(across, this.pageWidth))},${px(pageStart(down, this.pageHeight))})`
        page.root.style.width = px(this.pageWidth)
        page.root.style.height = px(this.pageHeight)
        page.paper.style.width = `${grid.paper.width}pt`
        page.paper.style.height = `${grid.paper.height}pt`
        page.paper.style.transform = `scale(${zoom})`
        // One screen pixel at any zoom.
        page.lines.style.strokeWidth = String(1 / zoom)
        this.dress(page, view, selection, picked)
        if (page.version === this.version) continue
        const inWindow = down >= seen.down[0] && down <= seen.down[1] && across >= seen.across[0] && across <= seen.across[1]
        const hit = touched?.some((r) => rangeOnPage(drawing.metrics, view.page, r))
        jobs.push({ page, view, rank: (inWindow ? 0 : 2) + (hit ? 0 : 1) })
      }
    }
    for (const [key, page] of this.elements) {
      // Keep a page whose header is being edited, or that holds the keyboard.
      if (wanted.has(key) || page.root.contains(document.activeElement)) continue
      page.root.remove()
      this.elements.delete(key)
    }
    jobs.sort((a, b) => a.rank - b.rank)
    for (const [i, { page, view }] of jobs.entries()) {
      if (i > 0 && performance.now() - started > DRAW_MS) return this.schedule()
      this.fillPage(page, view)
    }
  }

  private makePage(down: number, across: number): PageElement {
    const root = el('pl-page', this.pagesHost)
    root.setAttribute('role', 'group')
    const paper = el('pl-paper', root)
    const lines = svg('pl-lines', paper)
    const drawing = el('pp-page', paper)
    const hint = el('pl-hint', root)
    const over = svg('pl-over', root)
    const buttons = new Map<string, HTMLButtonElement>()
    for (const band of ['header', 'footer'] as const) {
      for (const section of SECTIONS) {
        const button = document.createElement('button')
        button.type = 'button'
        button.className = `pl-hf pl-hf--${section}`
        button.addEventListener('click', () => this.editSection(down, across, band, section))
        root.append(button)
        buttons.set(`${band}-${section}`, button)
      }
    }
    return { root, paper, lines, drawing, over, hint, buttons, items: [], gridlines: '', version: 0, marks: '', down, across }
  }

  /** The cells, headers and gridlines of one page. */
  private fillPage(element: PageElement, view: ViewPage): void {
    const { drawing, settings, grid, worksheet } = this.shown!
    const { items, lines } = drawing.draw(view, settings, grid.pagination.pages.length, worksheet.getConfig().showGridlines !== 0)
    patchItems(element.drawing, element.items, items)
    element.items = items
    const { width, height } = grid.paper
    element.lines.setAttribute('viewBox', `0 0 ${width} ${height}`)
    if (element.gridlines !== lines) element.lines.innerHTML = lines
    element.gridlines = lines
    this.nameButtons(element, view)
    element.version = this.version
    this.stats.drawn++
  }

  /** The buttons over the header and footer: "Add header" while there is none. */
  private nameButtons(element: PageElement, view: ViewPage): void {
    const { settings, grid, zoom } = this.shown!
    const { page } = view
    const codes = headerFooterFor(settings.headerFooter, view.pageOfSheet, page.number)
    const m = marginsOf(settings)
    const k = PX * zoom
    const align = settings.headerFooter?.alignWithMargins !== false
    const x = (align ? m.left : 0.3) * POINTS_PER_INCH
    const width = Math.max(30, grid.paper.width - x - (align ? m.right : 0.3) * POINTS_PER_INCH)
    for (const band of ['header', 'footer'] as const) {
      const code = codes[band]
      const parts = splitSections(code)
      const edge = Math.min((band === 'header' ? m.header : m.footer) * POINTS_PER_INCH, grid.paper.height / 3)
      const room = band === 'header' ? page.body.y - edge : grid.paper.height - page.body.y - page.body.height - edge
      const height = Math.max(14, Math.min(room, 200))
      for (const [i, section] of SECTIONS.entries()) {
        const button = element.buttons.get(`${band}-${section}`)!
        const name = section === 'center' ? 'centre' : section
        const add = section === 'center' && !code
        button.textContent = add ? `Add ${band}` : ''
        button.setAttribute('aria-label', add ? `Add ${band}` : `${parts[section] ? 'Edit' : 'Add'} ${name} ${band}`)
        button.style.cssText = `left:${px((x + (width / 3) * i) * k)};width:${px((width / 3) * k)};${band === 'header' ? 'top' : 'bottom'}:${px(edge * k)};height:${px(height * k)};font-size:${px(15 * zoom)}`
      }
    }
  }

  /** What changes with the selection: which page is white, its marks, whether it says it is empty. */
  private dress(element: PageElement, view: ViewPage, selection: ViewSelection | null, picked: CellRange[]): void {
    const { drawing: { metrics }, zoom } = this.shown!
    const { page, printed } = view
    const active = !!selection && !!rangeOnPage(metrics, page, selection.primary)
    const used = metrics.usedRange
    const empty = !printed && !(used && rangeOnPage(metrics, page, used))
    const { root } = element
    root.classList.toggle('pl-page--blank', !printed && !active)
    root.classList.toggle('pl-page--active', active)
    const cells = rangeName({ startRow: page.rows.start, endRow: page.rows.end, startColumn: page.columns.start, endColumn: page.columns.end })
    const label = printed ? `Page ${page.number}, ${cells}` : `Blank page, ${cells}`
    if (root.getAttribute('aria-label') !== label) root.setAttribute('aria-label', label)
    for (const button of element.buttons.values()) button.tabIndex = active ? 0 : -1
    const k = PX * zoom
    element.hint.textContent = empty && !active ? 'Click to add data' : ''
    if (empty) element.hint.style.cssText = `left:${px(columnX(metrics, page, page.columns.start) * k + 12 * zoom)};top:${px(rowY(metrics, page, page.rows.start) * k + 14 * zoom)};font-size:${px(16 * zoom)}`
    const marks = this.marks(page, selection, picked, k)
    if (marks !== element.marks) {
      element.over.innerHTML = marks
      element.marks = marks
    }
  }

  private marks(page: ViewPage['page'], selection: ViewSelection | null, picked: CellRange[], k: number): string {
    if (!selection) return ''
    const { metrics } = this.shown!.drawing
    const n = (value: number) => (value * k).toFixed(1)
    const box = (range: CellRange) => rangeOnPage(metrics, page, range)
    const path = (p: { x: number; y: number; width: number; height: number }) => `M${n(p.x)} ${n(p.y)}h${n(p.width)}v${n(p.height)}h${n(-p.width)}z`
    const out: string[] = []
    const hole = box(selection.primary)
    const many = selection.ranges.length > 1
    const border = (p: NonNullable<ReturnType<typeof box>>, className: string) => {
      const [l, t, r, b] = [n(p.x), n(p.y), n(p.x + p.width), n(p.y + p.height)]
      // No line where the range goes on to the next page.
      const sides = [p.open.top ? '' : `M${l} ${t}H${r}`, p.open.right ? '' : `M${r} ${t}V${b}`, p.open.bottom ? '' : `M${r} ${b}H${l}`, p.open.left ? '' : `M${l} ${b}V${t}`].join('')
      return `<path class="${className}" d="${p.open.top || p.open.right || p.open.bottom || p.open.left ? sides : path(p)}"/>`
    }
    const active = selection.ranges.length - 1
    selection.ranges.forEach((range, i) => {
      const p = box(range)
      if (!p) return
      const single = range.startRow === selection.primary.startRow && range.endRow === selection.primary.endRow && range.startColumn === selection.primary.startColumn && range.endColumn === selection.primary.endColumn
      if (many || !single) out.push(`<path class="pl-tint" fill-rule="evenodd" d="${path(p)}${hole && i === active ? path(hole) : ''}"/>`)
      out.push(border(p, many ? 'pl-line pl-line--thin' : 'pl-line'))
      if (!many && range.kind === 'cells' && !p.open.right && !p.open.bottom && !this.univer.editing()) {
        out.push(`<rect class="pl-handle" x="${((p.x + p.width) * k - 3.5).toFixed(1)}" y="${((p.y + p.height) * k - 3.5).toFixed(1)}" width="7" height="7"/>`)
      }
    })
    if (many && hole) out.push(border(hole, 'pl-line pl-line--thin'))
    for (const range of picked) {
      const p = box(range)
      if (p) out.push(border(p, 'pl-line pl-line--pick'))
    }
    if (this.drag?.kind === 'fill' && this.drag.target) {
      const p = box(this.drag.target)
      if (p) out.push(border(p, 'pl-line pl-line--fill'))
    }
    return out.join('')
  }

  // ------------------------------------------------------------------ column letters, row numbers and rulers

  private drawStrips(selection: ViewSelection | null): void {
    const shown = this.shown!
    const { grid, drawing: { metrics }, zoom } = shown
    const size = this.strips()
    const seen = this.visiblePages(100)
    const ranges = selection?.ranges ?? []
    const key = JSON.stringify([seen, zoom, size, ranges, selection?.primary, this.version])
    if (key === this.stripsKey) return
    this.stripsKey = key
    const k = PX * zoom
    const n = (value: number) => (Math.round(value * 100) / 100).toString()
    const activeDown = selection ? bandOf(grid.rows, selection.primary.startRow) : 0
    const activeAcross = selection ? bandOf(grid.columns, selection.primary.startColumn) : 0
    const inRange = (axis: 'column' | 'row', i: number) => {
      let on = 0
      for (const r of ranges) {
        if (axis === 'column' ? i >= r.startColumn && i <= r.endColumn : i >= r.startRow && i <= r.endRow) on = Math.max(on, r.kind === 'cells' || r.kind === (axis === 'column' ? 'rows' : 'columns') ? 1 : 2)
      }
      return on === 2 ? ' pl-h--whole' : on ? ' pl-h--on' : ''
    }
    // Zoomed far out the row numbers would touch: every second, fifth… one then, as many as fit.
    const usual = metrics.rowHeight(grid.rows[seen.down[0]].start) * grid.scale * k || 1
    const every = [1, 2, 5, 10, 20, 50].find((n) => n * usual >= 10) ?? 100
    const cells = (axis: 'column' | 'row', from: number, to: number, at: (i: number) => number, start: number, dim: boolean) => {
      let html = ''
      for (let i = from; i <= to; i++) {
        const a = at(i) * k
        const length = at(i + 1) * k - a
        if (length < 0.5) continue
        const text = axis === 'column' ? columnName(i) : String(i + 1)
        const fits = axis === 'column' ? length >= text.length * 8 + 2 : every > 1 ? (i + 1) % every === 0 : length >= 8
        const font = axis === 'row' && length < 15 ? `;font-size:${n(every > 1 ? 9 : Math.max(8, length - 2))}px` : ''
        html += `<div class="pl-h${axis === 'row' && every > 1 ? ' pl-h--close' : ''}${dim ? ' pl-h--title' : inRange(axis, i)}" style="${axis === 'column' ? `left:${n(start + a)}px;width` : `top:${n(start + a)}px;height`}:${n(length)}px${font}">${fits ? text : ''}</div>`
      }
      return html
    }

    let top = ''
    for (let across = seen.across[0]; across <= seen.across[1]; across++) {
      const { page } = grid.page(seen.down[0], across)
      const start = pageStart(across, this.pageWidth)
      if (size.headings) {
        // Repeated title columns show their own letters, greyed: their cells are on another page.
        if (page.titleColumns) {
          const from = page.titleColumns.start
          top += cells('column', from, page.titleColumns.end, (c) => page.content.x + (page.headings.width + metrics.columnLeft(c) - metrics.columnLeft(from)) * page.scale, start, true)
        }
        top += cells('column', page.columns.start, page.columns.end, (c) => columnX(metrics, page, c), start, false)
      }
    }
    let left = ''
    for (let down = seen.down[0]; down <= seen.down[1]; down++) {
      const { page } = grid.page(down, seen.across[0])
      const start = pageStart(down, this.pageHeight)
      if (size.headings) {
        if (page.titleRows) {
          const from = page.titleRows.start
          left += cells('row', from, page.titleRows.end, (r) => page.content.y + (page.headings.height + metrics.rowTop(r) - metrics.rowTop(from)) * page.scale, start, true)
        }
        left += cells('row', page.rows.start, page.rows.end, (r) => rowY(metrics, page, r), start, false)
      }
    }
    if (size.ruler) {
      const { page } = grid.page(activeDown, activeAcross)
      const range = ranges.at(-1)
      const part = range && rangeOnPage(metrics, page, range)
      const margins = this.drag?.kind === 'margin' ? { [this.drag.side]: this.drag.value } : {}
      const m = { ...marginsOf(shown.settings), ...margins }
      const ppi = POINTS_PER_INCH * k
      const across = pageStart(activeAcross, this.pageWidth)
      const down = pageStart(activeDown, this.pageHeight)
      top += ruler('top', across, this.pageWidth, m.left * ppi, this.pageWidth - m.right * ppi, ppi, part ? [part.x * k, part.width * k] : null)
      left += ruler('left', down, this.pageHeight, m.top * ppi, this.pageHeight - m.bottom * ppi, ppi, part ? [part.y * k, part.height * k] : null)
    }
    this.top.innerHTML = top
    this.left.innerHTML = left
    for (const strip of [this.top, this.left]) {
      strip.setAttribute('aria-hidden', 'true')
      strip.style.setProperty('--pl-ruler', px(size.ruler))
    }
    this.corner.setAttribute('aria-hidden', 'true')
    this.corner.classList.toggle('pl-corner--off', !size.headings)
  }

  // ------------------------------------------------------------------ headers and footers

  private editSection(down: number, across: number, band: Band, section: Section): void {
    const shown = this.shown
    const element = this.elements.get(`${down}:${across}`)
    if (!shown || !element) return
    this.univer.endEdit(shown.unitId)
    this.hf?.editor.finish(true)
    const view = shown.grid.page(down, across)
    const key = hfKey(shown.settings, band, view.pageOfSheet, view.page.number)
    const button = element.buttons.get(`${band}-${section}`)!
    const { unitId, sheetId } = shown
    element.root.classList.add('pl-page--hf')
    const width = Math.max(220, button.offsetWidth)
    const left = Math.max(4, Math.min(this.pageWidth - width - 4, button.offsetLeft + (button.offsetWidth - width) * (section === 'left' ? 0 : section === 'right' ? 1 : 0.5)))
    const editor = new SectionEditor({
      host: element.root,
      left,
      top: button.offsetTop,
      width,
      height: button.offsetHeight,
      band,
      section,
      text: splitSections(shown.settings.headerFooter?.[key])[section],
      fontSize: Math.max(11, Math.min(24, 15 * shown.zoom)),
      save: (text) => this.store.update(unitId, sheetId, (current) => withSection(current, key, section, text)),
      closed: (next) => {
        this.hf = null
        element.root.classList.remove('pl-page--hf')
        const to = SECTIONS[SECTIONS.indexOf(section) + next]
        if (next && to && this.shown === shown) {
          this.draw()
          this.editSection(down, across, band, to)
        } else if (!document.activeElement || document.activeElement === document.body) this.univer.endEdit(unitId)
      },
    })
    this.hf = { editor, key }
  }

  // ------------------------------------------------------------------ the pointer

  private listenToPointer(): void {
    const { scroller } = this
    scroller.addEventListener('scroll', () => {
      this.editorMoved = true
      this.schedule()
    }, { passive: true })
    // The keyboard stays with the grid (its hidden editor takes the keys).
    scroller.addEventListener('mousedown', (event) => {
      if (!(event.target as Element).closest('.pl-hfedit')) event.preventDefault()
    })
    scroller.addEventListener('pointerdown', (event) => this.onDown(event))
    scroller.addEventListener('pointermove', (event) => this.onMove(event))
    scroller.addEventListener('pointerup', (event) => this.onUp(event))
    scroller.addEventListener('pointercancel', () => {
      this.touchTap = null
      this.endDrag()
    })
    scroller.addEventListener('dblclick', (event) => this.onDouble(event))
    scroller.addEventListener('contextmenu', (event) => event.preventDefault())
    scroller.addEventListener('wheel', (event) => this.onWheel(event), { passive: false })
    const onKey = (event: KeyboardEvent) => {
      if (event.key !== 'Escape' || !this.drag) return
      event.preventDefault()
      event.stopPropagation()
      const { drag } = this
      this.endDrag()
      if (drag.kind === 'margin') this.stripsKey = ''
      this.schedule()
    }
    window.addEventListener('keydown', onKey, true)
    this.disposables.push({ dispose: () => window.removeEventListener('keydown', onKey, true) })
  }

  /** The page under a client point, with the point in the page's own points. */
  private under(clientX: number, clientY: number): { down: number; across: number; view: ViewPage; x: number; y: number; inside: boolean } {
    const { grid, zoom } = this.shown!
    const origin = this.origin()
    const x = clientX - origin.x
    const y = clientY - origin.y
    const down = pageIndexAt(y, this.pageHeight, grid.rows.length)
    const across = pageIndexAt(x, this.pageWidth, grid.columns.length)
    const k = PX * zoom
    const at = { x: (x - pageStart(across, this.pageWidth)) / k, y: (y - pageStart(down, this.pageHeight)) / k }
    return { down, across, view: grid.page(down, across), ...at, inside: at.x >= 0 && at.y >= 0 && at.x <= grid.paper.width && at.y <= grid.paper.height }
  }

  private cellUnder(clientX: number, clientY: number, clamp = false): { row: number; column: number } | null {
    const at = this.under(clientX, clientY)
    if (!at.inside && !clamp) return null
    return cellAt(this.shown!.drawing.metrics, at.view.page, at.x, at.y, clamp)
  }

  /** A column or row heading's edge or middle under the pointer. */
  private headingUnder(event: MouseEvent): { axis: 'column' | 'row'; index: number; edge: boolean } | null {
    const strip = document.elementFromPoint(event.clientX, event.clientY)?.closest('.pl-top, .pl-left')
    if (!strip || !this.shown) return null
    const axis = strip === this.top ? 'column' : 'row'
    const box = this.scroller.getBoundingClientRect()
    const { ruler } = this.strips()
    if ((axis === 'column' ? event.clientY - box.top : event.clientX - box.left) < ruler) return null
    const { metrics } = this.shown.drawing
    const at = this.under(event.clientX, event.clientY)
    const { page } = at.view
    const place = axis === 'column' ? at.x : at.y
    const edgeOf = (i: number) => (axis === 'column' ? columnX(metrics, page, i) : rowY(metrics, page, i))
    const span = axis === 'column' ? page.columns : page.rows
    const near = EDGE / (PX * this.shown.zoom)
    if (place < edgeOf(span.start) - 0.01 || place > edgeOf(span.end + 1) + near) return null
    const cell = cellAt(metrics, page, axis === 'column' ? place : columnX(metrics, page, page.columns.start), axis === 'row' ? place : rowY(metrics, page, page.rows.start), true)!
    const index = axis === 'column' ? cell.column : cell.row
    if (Math.abs(edgeOf(index + 1) - place) <= near) return { axis, index, edge: true }
    if (index > span.start && place - edgeOf(index) <= near) return { axis, index: index - 1, edge: true }
    return place <= edgeOf(span.end + 1) ? { axis, index, edge: false } : null
  }

  private onDown(event: PointerEvent): void {
    const { shown } = this
    const target = event.target as Element
    if (!shown || target === this.scroller || target.closest('.pl-hfedit, .pl-hf')) return
    if (event.pointerType === 'touch') {
      // A finger scrolls; a tap selects (onUp).
      this.touchTap = { x: event.clientX, y: event.clientY }
      return
    }
    if (event.button !== 0 && event.button !== 2) return
    const right = event.button === 2 || (event.ctrlKey && /mac/i.test(navigator.platform))
    this.press(event, right)
  }

  private press(event: PointerEvent, right: boolean): void {
    const shown = this.shown!
    const { workbook, worksheet, drawing: { metrics } } = shown
    const target = event.target as Element
    const margin = target.closest<HTMLElement>('[data-margin]')
    if (margin && !right) {
      const side = margin.dataset.margin as MarginSide
      const marker = margin.getBoundingClientRect()
      const grip = side === 'left' || side === 'right' ? event.clientX - marker.left - marker.width / 2 : event.clientY - marker.top - marker.height / 2
      this.startDrag(event, { kind: 'margin', side, value: marginsOf(shown.settings)[side], grip })
      this.moveMargin(event, side)
      return
    }
    const heading = this.headingUnder(event)
    const rows = worksheet.getRowCount() - 1
    const columns = worksheet.getColumnCount() - 1

    if (this.univer.picking()) {
      // A click while a formula is typed puts the cell in it.
      const cell = heading ? null : this.cellUnder(event.clientX, event.clientY)
      if (!cell || right || !target.closest('.pl-pages')) return
      this.startDrag(event, { kind: 'pick' })
      this.univer.replay('pointerdown', event, workbook, cell)
      return this.schedule()
    }

    if (target.closest('.pl-corner')) {
      this.univer.endEdit(shown.unitId)
      const view = this.window()
      const first = this.under(this.origin().x + view.x + 1, this.origin().y + view.y + 1).view.page
      this.univer.select(workbook, worksheet, { startRow: 0, endRow: rows, startColumn: 0, endColumn: columns }, { row: first.rows.start, column: first.columns.start }, MOVE.end, 'all')
      return
    }
    if (heading) {
      const { axis, index, edge } = heading
      const at = this.under(event.clientX, event.clientY)
      if (edge && !right) {
        const start = axis === 'column' ? columnX(metrics, at.view.page, index) : rowY(metrics, at.view.page, index)
        const place = axis === 'column' ? event.clientX : event.clientY
        this.univer.endEdit(shown.unitId)
        this.startDrag(event, { kind: axis, index, start: place, edge: place, min: place - ((axis === 'column' ? at.x : at.y) - start) * PX * shown.zoom })
        return this.showGuide(axis, place, sizeText(axis, axis === 'column' ? worksheet.getColumnWidth(index) : worksheet.getRowHeight(index)))
      }
      this.univer.endEdit(shown.unitId)
      const kind: SelectKind = axis === 'column' ? 'columns' : 'rows'
      const whole = axis === 'column' ? { startRow: 0, endRow: rows, startColumn: index, endColumn: index } : { startRow: index, endRow: index, startColumn: 0, endColumn: columns }
      const selection = this.selection()
      if (right && selection?.ranges.some((r) => (r.kind === kind || r.kind === 'all') && rangeHas(r, whole))) return this.univer.contextMenu(event, kind)
      const anchor = axis === 'column' ? { row: at.view.page.rows.start, column: index } : { row: index, column: at.view.page.columns.start }
      const from = event.shiftKey && selection ? (axis === 'column' ? { ...whole, startColumn: selection.primary.startColumn, endColumn: selection.primary.endColumn } : { ...whole, startRow: selection.primary.startRow, endRow: selection.primary.endRow }) : whole
      const range = union(from, whole)
      if (!right) this.startDrag(event, { kind: 'select', as: kind, from, keep: this.kept(event, selection), anchor: event.shiftKey && selection ? { row: selection.primary.startRow, column: selection.primary.startColumn } : anchor, last: '', range })
      const drag = this.drag
      this.univer.select(workbook, worksheet, range, drag?.kind === 'select' ? drag.anchor : anchor, right ? MOVE.end : MOVE.start, kind, drag?.kind === 'select' ? drag.keep : [])
      if (right) this.univer.contextMenu(event, kind)
      return
    }
    if (!target.closest('.pl-pages')) return

    if (!right && this.onHandle(event)) {
      const range = this.selection()!.ranges.at(-1)!
      this.startDrag(event, { kind: 'fill', source: { startRow: range.startRow, endRow: range.endRow, startColumn: range.startColumn, endColumn: range.endColumn }, target: null })
      return
    }
    const cell = this.cellUnder(event.clientX, event.clientY)
    this.univer.endEdit(shown.unitId)
    if (!cell) return
    const selection = this.selection()
    const one = { startRow: cell.row, endRow: cell.row, startColumn: cell.column, endColumn: cell.column }
    if (right && selection?.ranges.some((r) => rangeHas(r, one))) return this.univer.contextMenu(event, 'cells')
    const shift = event.shiftKey && !right && selection
    const from = shift ? selection.primary : one
    const anchor = shift ? { row: selection.primary.startRow, column: selection.primary.startColumn } : cell
    const range = wholeMerges(union(from, one), worksheet.getMergeData())
    const keep = right ? [] : this.kept(event, selection)
    if (!right) this.startDrag(event, { kind: 'select', as: 'cells', from, keep, anchor, last: `${cell.row}:${cell.column}`, range })
    this.univer.select(workbook, worksheet, range, anchor, right ? MOVE.end : MOVE.start, 'cells', keep)
    if (right) this.univer.contextMenu(event, 'cells')
  }

  /** The ranges a Ctrl or ⌘ click adds to (Shift with it changes the last one). */
  private kept(event: MouseEvent, selection: ViewSelection | null): Selected[] {
    if (!selection || !(event.ctrlKey || event.metaKey)) return []
    return event.shiftKey ? selection.ranges.slice(0, -1) : selection.ranges
  }

  private onHandle(event: MouseEvent): boolean {
    const page = document.elementFromPoint(event.clientX, event.clientY)?.closest('.pl-page')
    const handle = page?.querySelector('.pl-handle')?.getBoundingClientRect()
    return !!handle && event.clientX >= handle.left - 2 && event.clientX <= handle.right + 2 && event.clientY >= handle.top - 2 && event.clientY <= handle.bottom + 2
  }

  private startDrag(event: PointerEvent, drag: Drag): void {
    this.drag = drag
    this.pointer = { x: event.clientX, y: event.clientY, event }
    try {
      this.scroller.setPointerCapture(event.pointerId)
    } catch {
      // A pointer that is already gone (or a synthetic one): the drag goes on without the capture.
    }
  }

  private endDrag(): void {
    this.drag = null
    this.pointer = null
    clearTimeout(this.edgeTimer)
    this.edgeTimer = 0
    this.guide.hidden = true
  }

  private onMove(event: PointerEvent): void {
    if (!this.shown) return
    if (!this.drag) {
      this.scroller.style.cursor = this.cursor(event)
      return
    }
    this.pointer = { x: event.clientX, y: event.clientY, event }
    this.dragTo(event)
    this.scrollAtEdge()
  }

  private cursor(event: PointerEvent): string {
    const target = event.target as Element
    if (target.closest('.pl-hf, .pl-hfedit, [data-margin]')) return ''
    const heading = this.headingUnder(event)
    if (heading) return heading.edge ? (heading.axis === 'column' ? 'col-resize' : 'row-resize') : 'default'
    if (!target.closest('.pl-pages') || !this.cellUnder(event.clientX, event.clientY)) return 'default'
    return this.onHandle(event) ? 'crosshair' : 'cell'
  }

  private dragTo(event: PointerEvent): void {
    const { drag, shown } = this
    if (!drag || !shown) return
    const { workbook, worksheet } = shown
    if (drag.kind === 'margin') return this.moveMargin(event, drag.side)
    if (drag.kind === 'column' || drag.kind === 'row') {
      const place = drag.kind === 'column' ? event.clientX : event.clientY
      drag.edge = Math.max(drag.min, place)
      return this.showGuide(drag.kind, drag.edge, sizeText(drag.kind, this.newSize(drag)))
    }
    const cell = this.cellUnder(event.clientX, event.clientY, true)
    if (!cell) return
    if (drag.kind === 'pick') {
      this.univer.replay('pointermove', event, workbook, cell)
      return this.schedule()
    }
    if (drag.kind === 'fill') {
      drag.target = fillRange(drag.source, cell)
      return this.schedule()
    }
    if (drag.kind !== 'select') return
    const key = `${cell.row}:${cell.column}`
    if (key === drag.last) return
    drag.last = key
    const one = { startRow: cell.row, endRow: cell.row, startColumn: cell.column, endColumn: cell.column }
    const grown = union(drag.from, one)
    drag.range = drag.as === 'columns' ? { ...grown, startRow: drag.from.startRow, endRow: drag.from.endRow }
      : drag.as === 'rows' ? { ...grown, startColumn: drag.from.startColumn, endColumn: drag.from.endColumn }
        : wholeMerges(grown, worksheet.getMergeData())
    this.univer.select(workbook, worksheet, drag.range, drag.anchor, MOVE.moving, drag.as, drag.keep)
  }

  /** A drag held near an edge of the window goes on scrolling. */
  private scrollAtEdge(): void {
    const { drag, pointer } = this
    if (this.edgeTimer || !drag || !pointer || !['select', 'fill', 'pick'].includes(drag.kind)) return
    const box = this.scroller.getBoundingClientRect()
    const { top, left } = this.strips()
    const push = (at: number, low: number, high: number) => (at < low + 8 ? at - low - 8 : at > high - 8 ? at - high + 8 : 0)
    const x = drag.kind === 'select' && drag.as === 'rows' ? 0 : push(pointer.x, box.left + left, box.left + this.scroller.clientWidth)
    const y = drag.kind === 'select' && drag.as === 'columns' ? 0 : push(pointer.y, box.top + top, box.top + this.scroller.clientHeight)
    if (!x && !y) return
    const step = (n: number) => Math.sign(n) * Math.min(60, 6 + Math.abs(n) / 2)
    this.edgeTimer = window.setTimeout(() => {
      this.edgeTimer = 0
      if (this.drag !== drag || !this.pointer) return
      this.scroller.scrollBy({ left: x && step(x), top: y && step(y), behavior: 'instant' })
      this.dragTo(this.pointer.event)
      this.scrollAtEdge()
    }, 16)
  }

  private onUp(event: PointerEvent): void {
    const { drag, shown } = this
    if (event.pointerType === 'touch') {
      const tap = this.touchTap
      this.touchTap = null
      if (tap && shown && Math.hypot(event.clientX - tap.x, event.clientY - tap.y) < 8) {
        this.press(event, false)
        this.onUp(new PointerEvent('pointerup', { clientX: event.clientX, clientY: event.clientY, pointerId: event.pointerId, pointerType: 'mouse' }))
      }
      return
    }
    if (!drag || !shown) return
    this.endDrag()
    const { workbook, worksheet, unitId, sheetId } = shown
    if (drag.kind === 'select') {
      this.univer.select(workbook, worksheet, drag.range, drag.anchor, MOVE.end, drag.as, drag.keep)
    } else if (drag.kind === 'pick') {
      const cell = this.cellUnder(event.clientX, event.clientY, true)
      if (cell) this.univer.replay('pointerup', event, workbook, cell)
    } else if (drag.kind === 'fill') {
      if (drag.target) void this.univer.commands.executeCommand('sheet.command.auto-fill', { unitId, subUnitId: sheetId, sourceRange: drag.source, targetRange: drag.target })
    } else if (drag.kind === 'margin') {
      this.store.update(unitId, sheetId, (current) => ({ ...current, margins: { ...marginsOf(current), [drag.side]: drag.value } }))
      this.stripsKey = ''
    } else {
      const now = drag.kind === 'column' ? worksheet.getColumnWidth(drag.index) : worksheet.getRowHeight(drag.index)
      const delta = this.newSize(drag) - now
      // Univer sizes every selected column (row) with it when the dragged one is selected.
      if (Math.abs(drag.edge - drag.start) >= 1 && delta) void this.univer.commands.executeCommand(drag.kind === 'column' ? 'sheet.command.delta-column-width' : 'sheet.command.delta-row-height', drag.kind === 'column' ? { deltaX: delta, anchorCol: drag.index } : { deltaY: delta, anchorRow: drag.index })
    }
    this.schedule()
  }

  /** The width or height a dragged heading edge asks for, in the grid's pixels. */
  private newSize(drag: { edge: number; min: number }): number {
    const { zoom, grid } = this.shown!
    return Math.max(2, Math.round((drag.edge - drag.min) / zoom / grid.scale))
  }

  private onDouble(event: MouseEvent): void {
    const { shown } = this
    // The press was captured, so the event itself says only that it was in the scroll area.
    const target = document.elementFromPoint(event.clientX, event.clientY)
    if (!shown || !target || this.univer.picking() || target.closest('.pl-hf, .pl-hfedit')) return
    const heading = this.headingUnder(event)
    const { unitId, sheetId, worksheet } = shown
    if (heading?.edge) {
      // Fit to the contents, as the grid does.
      const { axis, index } = heading
      const range = axis === 'column'
        ? { startRow: 0, endRow: worksheet.getRowCount() - 1, startColumn: index, endColumn: index }
        : { startRow: index, endRow: index, startColumn: 0, endColumn: worksheet.getColumnCount() - 1 }
      void this.univer.commands.executeCommand(axis === 'column' ? 'sheet.command.set-col-auto-width' : 'sheet.command.set-row-is-auto-height', { unitId, subUnitId: sheetId, ranges: [range] })
      return
    }
    if (!target.closest('.pl-pages') || !this.cellUnder(event.clientX, event.clientY) || this.onHandle(event)) return
    this.univer.startEdit(unitId)
  }

  // ------------------------------------------------------------------ margins and sizes being dragged

  private moveMargin(event: PointerEvent, side: MarginSide): void {
    const { drag, shown } = this
    if (drag?.kind !== 'margin' || !shown) return
    const { grid, zoom, settings } = shown
    const primary = this.selection()?.primary
    const horizontal = side === 'left' || side === 'right'
    const start = horizontal ? pageStart(bandOf(grid.columns, primary?.startColumn ?? 0), this.pageWidth) : pageStart(bandOf(grid.rows, primary?.startRow ?? 0), this.pageHeight)
    const origin = this.origin()
    const place = (horizontal ? event.clientX - origin.x : event.clientY - origin.y) - drag.grip
    const m = marginsOf(settings)
    const opposite = m[side === 'left' ? 'right' : side === 'right' ? 'left' : side === 'top' ? 'bottom' : 'top']
    // The first press only takes hold of the marker.
    if (event.type !== 'pointerdown') drag.value = draggedMargin(side, (place - start) / (PX * zoom), grid.paper, opposite)
    const inches = side === 'left' || side === 'top' ? drag.value : (horizontal ? grid.paper.width : grid.paper.height) / POINTS_PER_INCH - drag.value
    const at = start + inches * POINTS_PER_INCH * PX * zoom
    this.showGuide(horizontal ? 'column' : 'row', horizontal ? origin.x + at : origin.y + at, `${side[0].toUpperCase()}${side.slice(1)} margin: ${drag.value.toFixed(2)} in`)
    this.stripsKey = ''
    this.schedule()
  }

  /** The dotted line across the pages while something is dragged, with its size beside it. */
  private showGuide(axis: 'column' | 'row', client: number, text: string): void {
    const box = this.root.getBoundingClientRect()
    const { guide } = this
    guide.hidden = false
    guide.className = `pl-guide pl-guide--${axis}`
    guide.style.cssText = axis === 'column' ? `left:${px(client - box.left)}` : `top:${px(client - box.top)}`
    guide.dataset.size = text
  }

  // ------------------------------------------------------------------ zoom

  private onWheel(event: WheelEvent): void {
    if (!(event.ctrlKey || event.metaKey) || !this.shown) return
    event.preventDefault()
    if (this.univer.editing() || this.hf) return
    const pixels = wheelPixels(event)
    if (!pixels) return
    this.zoomAt ??= { x: event.clientX, y: event.clientY }
    this.zoomGoal = zoomTarget(this.zoomGoal || this.shown.zoom, pixels)
    this.zoomEased = isNotch(pixels)
    if (!this.zoomFrame) this.zoomFrame = requestAnimationFrame(() => this.zoomStep())
    clearTimeout(this.zoomRest)
    this.zoomRest = setTimeout(() => {
      cancelAnimationFrame(this.zoomFrame)
      this.zoomFrame = 0
      if (this.zoomGoal) this.setZoom(restZoom(this.zoomGoal))
      this.zoomGoal = 0
      this.zoomAt = null
    }, REST_MS)
  }

  private zoomStep(): void {
    this.zoomFrame = 0
    if (!this.shown || !this.zoomGoal) return
    const next = this.zoomEased && motionOn() ? easeZoom(this.shown.zoom, this.zoomGoal) : this.zoomGoal
    this.setZoom(next)
    if (next !== this.zoomGoal) this.zoomFrame = requestAnimationFrame(() => this.zoomStep())
  }

  /** Through Univer's own zoom, so the slider, the ribbon and the grid beneath all follow. */
  private setZoom(zoom: number): void {
    const { shown } = this
    if (shown && zoom !== shown.zoom) this.univer.commands.syncExecuteCommand('sheet.operation.set-zoom-ratio', { unitId: shown.unitId, subUnitId: shown.sheetId, zoomRatio: zoom })
  }

  /** The sheet's zoom changed (here, on the slider or in the ribbon): the same spot stays under the pointer, or in the middle. */
  private zoomed(): void {
    const shown = this.shown!
    const zoom = shown.worksheet.getZoomRatio() || 1
    if (zoom === shown.zoom) return
    this.hf?.editor.finish(true)
    const view = this.window()
    const box = this.scroller.getBoundingClientRect()
    const strips = this.strips()
    const at = this.zoomAt ? { x: Math.max(0, this.zoomAt.x - box.left - strips.left), y: Math.max(0, this.zoomAt.y - box.top - strips.top) } : { x: view.width / 2, y: view.height / 2 }
    const [w, h] = [this.pageWidth, this.pageHeight]
    shown.zoom = zoom
    const x = zoomedPlace(view.x + at.x, w, this.pageWidth)
    const y = zoomedPlace(view.y + at.y, h, this.pageHeight)
    this.makeGrid()
    this.resize()
    this.scroller.scrollTo({ left: x - at.x, top: y - at.y, behavior: 'instant' })
    // A larger zoom needs fewer pages to fill the window: those past the last one go with the next frame.
    this.elements.forEach((element) => {
      if (element.down < shown.grid.rows.length && element.across < shown.grid.columns.length) this.nameButtons(element, shown.grid.page(element.down, element.across))
    })
    this.schedule()
  }
}

// ------------------------------------------------------------------ helpers

const rangeHas = (outer: CellRange, inner: CellRange) => inner.startRow >= outer.startRow && inner.endRow <= outer.endRow && inner.startColumn >= outer.startColumn && inner.endColumn <= outer.endColumn

const sizeText = (axis: 'column' | 'row', size: number) => `${axis === 'column' ? 'Width' : 'Height'}: ${Math.round(size)} px`

/** The block of cells a values change touched, or null when it is too scattered to say. */
function changedRanges(cells: Record<string, Record<string, unknown>> | undefined): CellRange[] | null {
  if (!cells) return null
  const range = { startRow: Infinity, endRow: -1, startColumn: Infinity, endColumn: -1 }
  for (const key in cells) {
    const row = Number(key)
    if (row < range.startRow) range.startRow = row
    if (row > range.endRow) range.endRow = row
    for (const other in cells[key]) {
      const column = Number(other)
      if (column < range.startColumn) range.startColumn = column
      if (column > range.endColumn) range.endColumn = column
    }
  }
  return range.endRow < 0 ? [] : [range]
}

/** One ruler as SVG: marks from the margin, the margins shaded, the selection's extent, and the two margins to drag. */
function ruler(side: 'top' | 'left', start: number, length: number, from: number, to: number, ppi: number, selected: [number, number] | null): string {
  const across = side === 'top'
  const n = (value: number) => (Math.round(value * 10) / 10).toString()
  const rect = (at: number, size: number, className: string) => (across ? `<rect class="${className}" x="${n(at)}" y="0" width="${n(Math.max(0, size))}" height="${RULER}"/>` : `<rect class="${className}" x="0" y="${n(at)}" width="${RULER}" height="${n(Math.max(0, size))}"/>`)
  const depth = { whole: 14, half: 9, part: 6 }
  let marks = ''
  let labels = ''
  for (const { at, size, label } of rulerTicks(length, from, ppi)) {
    marks += across ? `M${n(at)} 0v${depth[size]}` : `M0 ${n(at)}h${depth[size]}`
    // Beside its mark, as in Excel; the left ruler's numbers are turned.
    if (label) labels += across ? `<text x="${n(at - 3)}" y="16" text-anchor="end">${label}</text>` : `<text transform="translate(16 ${n(at - 3)}) rotate(-90)">${label}</text>`
  }
  const size = across ? `width="${n(length)}" height="${RULER}"` : `width="${RULER}" height="${n(length)}"`
  const margin = (name: MarginSide, at: number) => `<div class="pl-margin pl-margin--${across ? 'x' : 'y'}" data-margin="${name}" title="${name[0].toUpperCase()}${name.slice(1)} margin: drag to change it" style="${across ? 'left' : 'top'}:${n(start + at)}px"></div>`
  return `<svg class="pl-ruler" ${size} style="${across ? 'left' : 'top'}:${n(start)}px">${rect(0, from, 'pl-ruler__margin')}${rect(to, length - to, 'pl-ruler__margin')}${selected ? rect(selected[0], selected[1], 'pl-ruler__on') : ''}<path d="${marks}${across ? `M0 .5H${n(length)}` : `M.5 0V${n(length)}`}"/>${labels}</svg>${margin(across ? 'left' : 'top', from)}${margin(across ? 'right' : 'bottom', to)}`
}
