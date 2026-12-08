/**
 * The outline gutter: brackets and +/- buttons beside the row and column
 * headers, and the numbered level buttons at the corner.
 *
 * Univer draws its headers on the sheet canvas and has no slot beside them, so
 * the gutter is a DOM overlay. Room for it is made by giving the element that
 * holds the canvas a left/top margin: Univer's render engine watches that
 * element's size and re-fits the canvas, so nothing of the grid is covered.
 * Row and column edges are not re-derived from heights here: they are read
 * from Univer's layout (`FRange.getCell`, in unscaled sheet coordinates, which
 * already leaves out hidden rows) and turned into screen positions the way
 * Univer itself does it: subtract the scroll offset, multiply by the zoom.
 * That is what keeps the brackets aligned at any zoom level and while scrolling.
 */
import type { IDisposable } from '@univerjs/presets'
import { CommandType } from '@univerjs/presets'
import type { ToolContext } from '../shared/context'
import { type Group, groupsOf, isCollapsed, maxLevel, type SheetOutline } from './logic'

const LANE = 16
const PADDING = 4
/** Side of a level or toggle button. */
const LEVEL_SIZE = 14

export interface GutterActions {
  toggle(axis: 'rows' | 'columns', group: Group, collapse: boolean): void
  showLevel(axis: 'rows' | 'columns', level: number): void
}

/** Mutations after which rows or columns may sit somewhere else on screen. */
const LAYOUT_MUTATIONS = /^sheet\.mutation\.(set-row-|set-col-|set-worksheet-row-|set-worksheet-col-|insert-|remove-|move-|set-frozen|set-range-values)/

function element(className: string, parent?: HTMLElement): HTMLDivElement {
  const div = document.createElement('div')
  div.className = className
  parent?.appendChild(div)
  return div
}

export class OutlineGutter {
  private readonly disposables: IDisposable[] = []
  private readonly rows = element('st-gutter st-gutter--rows')
  private readonly columns = element('st-gutter st-gutter--columns')
  private readonly corner = element('st-gutter st-gutter--corner')
  /** The element that holds the sheet canvas; it gets the margins. */
  private box: HTMLElement | null = null
  private frame = 0
  private timer = 0
  private disposed = false

  constructor(private readonly context: ToolContext, private readonly actions: GutterActions) {
    const api = context.engine.univerAPI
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
      { dispose: context.state.subscribe(schedule) },
    )
    window.addEventListener('resize', schedule)
    this.disposables.push({ dispose: () => window.removeEventListener('resize', schedule) })
    for (const layer of [this.rows, this.columns, this.corner]) {
      layer.addEventListener('click', this.onClick)
      // Clicking a gutter button must not take the keyboard focus away from the grid for good.
      layer.addEventListener('mousedown', (event) => event.preventDefault())
    }
    this.schedule()
  }

  dispose(): void {
    this.disposed = true
    cancelAnimationFrame(this.frame)
    clearTimeout(this.timer)
    this.disposables.forEach((d) => d.dispose())
    this.disposables.length = 0
    this.detach()
  }

  /** Lays out on the next frame. The timer covers a window in the background, where animation frames do not run. */
  schedule(): void {
    if (this.disposed || this.frame) return
    const run = () => {
      cancelAnimationFrame(this.frame)
      clearTimeout(this.timer)
      this.frame = 0
      if (!this.disposed) this.layout()
    }
    this.frame = requestAnimationFrame(run)
    this.timer = window.setTimeout(run, 60)
  }

  private detach(): void {
    if (this.box) {
      this.box.style.marginLeft = ''
      this.box.style.marginTop = ''
    }
    this.box = null
    for (const layer of [this.rows, this.columns, this.corner]) layer.remove()
  }

  private readonly onClick = (event: MouseEvent): void => {
    const button = (event.target as HTMLElement).closest<HTMLButtonElement>('button[data-action]')
    if (!button) return
    const axis = button.dataset.axis as 'rows' | 'columns'
    if (button.dataset.action === 'level') this.actions.showLevel(axis, Number(button.dataset.level))
    else {
      const group: Group = { level: Number(button.dataset.level), start: Number(button.dataset.start), end: Number(button.dataset.end) }
      this.actions.toggle(axis, group, button.dataset.action === 'collapse')
    }
  }

  private layout(): void {
    const api = this.context.engine.univerAPI
    const fWorkbook = api.getActiveWorkbook()
    const fSheet = fWorkbook?.getActiveSheet()
    const outline = fWorkbook && fSheet ? this.context.state.outline(fWorkbook.getId(), fSheet.getSheetId()) : null
    const canvas = fWorkbook ? document.getElementById(`univer-sheet-main-canvas_${fWorkbook.getId()}`) : null
    const box = canvas?.parentElement ?? null
    const host = box?.parentElement ?? null
    const rowLevels = outline ? maxLevel(outline.rows.levels) : 0
    const columnLevels = outline ? maxLevel(outline.columns.levels) : 0
    if (!fSheet || !outline || !box || !host || (!rowLevels && !columnLevels)) {
      this.detach()
      return
    }
    if (box !== this.box) {
      // A new workbook has a new canvas: move the gutter over to it.
      this.detach()
      this.box = box
      host.append(this.rows, this.columns, this.corner)
    }
    const width = rowLevels ? (rowLevels + 1) * LANE + PADDING : 0
    const height = columnLevels ? (columnLevels + 1) * LANE + PADDING : 0
    if (box.style.marginLeft !== `${width}px`) box.style.marginLeft = width ? `${width}px` : ''
    if (box.style.marginTop !== `${height}px`) box.style.marginTop = height ? `${height}px` : ''

    const zoom = fSheet.getZoom() || 1
    const skeleton = fSheet.getSkeleton()
    const headerWidth = (skeleton?.rowHeaderWidth ?? 46) * zoom
    const headerHeight = (skeleton?.columnHeaderHeight ?? 20) * zoom
    // Positions inside the canvas; the canvas starts at the box's top-left corner.
    const top = box.offsetTop - height
    const left = box.offsetLeft - width
    const rowCount = fSheet.getSheet().getRowCount()
    const columnCount = fSheet.getSheet().getColumnCount()
    // Before the first render there is no viewport yet; a screenful from the top is a safe stand-in.
    const visible = fSheet.getVisibleRange()
      ?? { startRow: 0, endRow: Math.min(rowCount - 1, 200), startColumn: 0, endColumn: Math.min(columnCount - 1, 50) }
    const edge = (row: number, column: number) => fSheet.getRange(Math.min(row, rowCount - 1), Math.min(column, columnCount - 1)).getCell()
    // Sheet coordinates start at the header's outer edge. The scroll position is the edge of the
    // first row (column) in view plus the part of it scrolled away; frozen rows and columns do not scroll.
    const scroll = fSheet.getScrollState()
    const freeze = fSheet.getFreeze()
    const viewOrigin = edge(scroll.sheetViewStartRow, scroll.sheetViewStartColumn)
    const scrollY = viewOrigin.startY - headerHeight / zoom + scroll.offsetY
    const scrollX = viewOrigin.startX - headerWidth / zoom + scroll.offsetX
    const screenY = (y: number, row: number) => (row < freeze.startRow && freeze.ySplit > 0 ? y : y - scrollY) * zoom - headerHeight
    const screenX = (x: number, column: number) => (column < freeze.startColumn && freeze.xSplit > 0 ? x : x - scrollX) * zoom - headerWidth

    // The corner layer is an L around Univer's own select-all corner, which stays clickable:
    // row level buttons to its left, column level buttons above it.
    place(this.corner, left, top, width + headerWidth, height + headerHeight)
    place(this.rows, left, top + height + headerHeight, width, Math.max(0, box.offsetHeight - headerHeight))
    place(this.columns, left + width + headerWidth, top, Math.max(0, box.offsetWidth - headerWidth), height)

    const pad = (x: number, y: number, w: number, h: number) => (w && h ? `<div class="st-gutter__pad" style="left:${x}px;top:${y}px;width:${w}px;height:${h}px"></div>` : '')
    this.corner.innerHTML = pad(0, 0, width, height) + pad(0, height, width, headerHeight) + pad(width, 0, headerWidth, height)
      + levelButtons('rows', rowLevels, height + (headerHeight - LEVEL_SIZE) / 2)
      + levelButtons('columns', columnLevels, width + (headerWidth - LEVEL_SIZE) / 2)
    this.rows.innerHTML = width ? axisMarkup('rows', outline, {
      first: visible.startRow,
      last: visible.endRow,
      count: rowCount,
      // Offsets are relative to the layer, which starts below the column header.
      start: (row) => screenY(edge(row, visible.startColumn).startY, row),
      end: (row) => screenY(edge(row, visible.startColumn).endY, row),
      hidden: (row) => !fSheet.getSheet().getRowVisible(row),
    }) : ''
    this.columns.innerHTML = height ? axisMarkup('columns', outline, {
      first: visible.startColumn,
      last: visible.endColumn,
      count: columnCount,
      start: (column) => screenX(edge(visible.startRow, column).startX, column),
      end: (column) => screenX(edge(visible.startRow, column).endX, column),
      hidden: (column) => !fSheet.getSheet().getColVisible(column),
    }) : ''
  }
}

function place(layer: HTMLElement, left: number, top: number, width: number, height: number): void {
  layer.style.cssText = `left:${left}px;top:${top}px;width:${width}px;height:${height}px;${width && height ? '' : 'display:none;'}`
}

/** The 1 2 3… buttons. For rows they run left to right above the row gutter; for columns top to bottom beside the column gutter. */
function levelButtons(axis: 'rows' | 'columns', levels: number, along: number): string {
  if (!levels) return ''
  let html = ''
  for (let level = 1; level <= levels + 1; level++) {
    const across = PADDING / 2 + (level - 1) * LANE + (LANE - LEVEL_SIZE) / 2
    const position = axis === 'rows' ? `left:${across}px;top:${along}px` : `top:${across}px;left:${along}px`
    const what = axis === 'rows' ? 'row' : 'column'
    html += `<button type="button" class="st-gutter__level" style="${position}" data-action="level" data-axis="${axis}" data-level="${level}"`
      + ` title="Show ${what} outline level ${level}" aria-label="Show ${what} outline level ${level}">${level}</button>`
  }
  return html
}

interface AxisGeometry {
  first: number
  last: number
  count: number
  start(index: number): number
  end(index: number): number
  hidden(index: number): boolean
}

/** Brackets and toggle buttons of one axis, for the groups that touch the visible range. */
function axisMarkup(axis: 'rows' | 'columns', outline: SheetOutline, geometry: AxisGeometry): string {
  const state = outline[axis]
  const horizontal = axis === 'columns'
  const what = axis === 'rows' ? 'rows' : 'columns'
  let html = ''
  for (const group of groupsOf(state.levels)) {
    // The summary row carries the button: just after the group, or just before it.
    const anchor = state.summaryAfter ? group.end + 1 : group.start - 1
    if (group.end < geometry.first - 1 || group.start > geometry.last + 1) continue
    const collapsed = isCollapsed(state, group)
    const lane = PADDING / 2 + (group.level - 1) * LANE
    const from = geometry.start(Math.max(group.start, geometry.first))
    const to = geometry.end(Math.min(group.end, geometry.last))
    if (!collapsed && to - from > 1) {
      const line = horizontal
        ? `left:${from}px;width:${to - from}px;top:${lane + LANE / 2}px`
        : `top:${from}px;height:${to - from}px;left:${lane + LANE / 2}px`
      const open = (state.summaryAfter ? group.start >= geometry.first : group.end <= geometry.last) ? ' st-gutter__line--capped' : ''
      html += `<div class="st-gutter__line st-gutter__line--${state.summaryAfter ? 'after' : 'before'}${open}" style="${line}"></div>`
    }
    if (anchor < 0 || anchor >= geometry.count || anchor < geometry.first || anchor > geometry.last || geometry.hidden(anchor)) continue
    const center = (geometry.start(anchor) + geometry.end(anchor)) / 2
    const position = horizontal ? `left:${center - 7}px;top:${lane + 1}px` : `top:${center - 7}px;left:${lane + 1}px`
    const label = `${collapsed ? 'Expand' : 'Collapse'} ${what} ${describe(axis, group)}`
    html += `<button type="button" class="st-gutter__toggle" style="${position}" data-action="${collapsed ? 'expand' : 'collapse'}" data-axis="${axis}"`
      + ` data-level="${group.level}" data-start="${group.start}" data-end="${group.end}" aria-expanded="${!collapsed}" title="${label}" aria-label="${label}">${collapsed ? '+' : '&minus;'}</button>`
  }
  return html
}

function describe(axis: 'rows' | 'columns', group: Group): string {
  if (axis === 'rows') return `${group.start + 1} to ${group.end + 1}`
  const name = (index: number) => {
    let n = index + 1
    let text = ''
    while (n > 0) {
      text = String.fromCharCode(65 + ((n - 1) % 26)) + text
      n = Math.floor((n - 1) / 26)
    }
    return text
  }
  return `${name(group.start)} to ${name(group.end)}`
}
