/**
 * Trace Precedents, Trace Dependents, Trace Error and Remove Arrows.
 *
 * What is traced is view state: a list of starting cells with how many levels
 * are shown in each direction. The arrows are asked of the reference graph
 * again after every recalculation and structural change, so they always show
 * the current formulas; nothing is saved, nothing is undoable, and no mutation
 * is issued, so the document is never marked unsaved by tracing.
 */
import type { IDisposable } from '@univerjs/presets'
import { CommandType } from '@univerjs/presets'
import {
  anchorOf, arrowShape, type ArrowShape, type Box, boxVisible, distanceToSegment, DOT_RADIUS, ICON_SIZE, offSheetMarker, type Point, segmentVisible,
} from './arrows/geometry'
import type { AuditEngine } from './engine'
import { cellKey, cellRange, contains, type GraphCell, type GraphRange, type Precedent, type TraceEdge } from './graph'
import type { Frame, Painter, SheetOverlay } from './overlay'
import { activeCell, cellLabel, type Engine, formulaOf, goTo, isErrorText, notify, rangeLabel, selectRanges, valueOf } from './sheet'
import { addressMapper } from './store'

export type Direction = 'precedents' | 'dependents'

interface Trace {
  origin: GraphCell
  precedents: number
  dependents: number
  /** Trace Error: follow error values upstream to their source instead of counting levels. */
  error: boolean
}

export interface Arrow {
  direction: Direction
  level: number
  from: Precedent
  to: GraphCell
  /** The precedent holds an error value. */
  error: boolean
}

/** References on another sheet, gathered at the cell they belong to. */
export interface OffSheetGroup {
  direction: Direction
  cell: GraphCell
  targets: GraphRange[]
}

interface Drawn {
  shape: ArrowShape
  arrow?: Arrow
  group?: OffSheetGroup
  icon?: Box
}

const BLUE = '#2f5bd8'
const RED = '#d93025'
const BLACK = '#202124'
/** Cells scanned in a precedent range to decide whether it holds an error. */
const ERROR_SCAN_LIMIT = 20_000
/** Arrows kept per trace; a formula over a 10,000-cell block must not ask for millions. */
const EDGE_LIMIT = 20_000
const HIT_DISTANCE = 5
/** Arrows drawn in one frame at most. */
const MAX_DRAWN = 3000

const single = (range: GraphRange) => range.startRow === range.endRow && range.startColumn === range.endColumn
const topLeft = (range: GraphRange): GraphCell => ({ sheetId: range.sheetId, row: range.startRow, column: range.startColumn })
const points = (list: Point[]) => list.map((p) => `${p.x.toFixed(1)},${p.y.toFixed(1)}`).join(' ')

export class TraceController implements Painter {
  private readonly traces = new Map<string, Trace>()
  private arrows: Arrow[] = []
  private untraced: GraphCell[] = []
  private readonly disposables: IDisposable[] = []
  private drawn: Drawn[] = []
  private unitId: string | null = null
  private refreshTimer = 0
  private refreshing: Promise<void> = Promise.resolve()
  /** Counts requests so a slow answer never overwrites a newer one. */
  private request = 0
  /** Traced cells written to during the command that is running, and whether that command reshaped the sheet. */
  private readonly edited = new Set<string>()
  private reshaped = false
  private editTimer = 0

  constructor(
    private readonly engine: Engine,
    private readonly audit: AuditEngine,
    private readonly overlay: SheetOverlay,
    private readonly openGoTo: (group: OffSheetGroup) => void,
  ) {
    const api = engine.univerAPI
    this.disposables.push(
      overlay.add(this),
      // Arrows describe one workbook; a new or opened file must not inherit them.
      api.addEvent(api.Event.WorkbookDisposed, () => this.clear()),
      api.addEvent(api.Event.CommandExecuted, (command) => {
        const { options } = command
        if (!this.traces.size || command.type !== CommandType.MUTATION) return
        const params = command.params as { unitId?: string; subUnitId?: string; cellValue?: Record<number, Record<number, unknown>> } | undefined
        if (!params || params.unitId !== this.unitId) return
        if (command.id === 'sheet.mutation.set-range-values') {
          // Results arriving from the calculation are local-only; anything else is an edit.
          if ((options as { onlyLocal?: boolean } | undefined)?.onlyLocal) return
          // Editing a traced formula removes its arrows, as in Excel. But inserting or deleting rows
          // also rewrites the formulas that refer to the moved cells, and that is not an edit of them:
          // which of the two this is shows only once the whole command has run.
          for (const [key, trace] of this.traces) {
            if (trace.origin.sheetId === params.subUnitId && params.cellValue?.[trace.origin.row]?.[trace.origin.column] !== undefined) this.edited.add(key)
          }
          this.settleEdits()
          this.scheduleRefresh()
          return
        }
        const move = addressMapper(command.id, params as Record<string, unknown>)
        if (move) {
          this.reshaped = true
          this.edited.clear()
          this.settleEdits()
          // Traced cells move with inserted and deleted rows and columns.
          for (const [key, trace] of [...this.traces]) {
            if (trace.origin.sheetId !== params.subUnitId) continue
            const moved = move(trace.origin.row, trace.origin.column)
            this.traces.delete(key)
            if (moved) {
              const origin = { ...trace.origin, row: moved[0], column: moved[1] }
              this.traces.set(cellKey(origin), { ...trace, origin })
            }
          }
          // The arrows on screen are for the old positions; drop them until the new ones arrive.
          this.arrows = []
          overlay.schedule()
        }
        if (command.id.startsWith('sheet.mutation.') || /defined-name|table/.test(command.id)) this.scheduleRefresh()
      }),
      // Dynamic references and error colours follow values.
      api.getFormula().calculationEnd(() => {
        if (this.traces.size) this.scheduleRefresh()
      }),
    )
  }

  /** After the running command: a traced cell that was written to, without the sheet changing shape, was edited. */
  private settleEdits(): void {
    if (this.editTimer) return
    this.editTimer = window.setTimeout(() => {
      this.editTimer = 0
      if (!this.reshaped && this.edited.size) {
        for (const key of this.edited) this.traces.delete(key)
        void this.refresh()
      }
      this.edited.clear()
      this.reshaped = false
    }, 0)
  }

  dispose(): void {
    clearTimeout(this.editTimer)
    clearTimeout(this.refreshTimer)
    this.disposables.forEach((d) => d.dispose())
    this.disposables.length = 0
    this.traces.clear()
    this.arrows = []
  }

  // ----------------------------------------------------------------- commands

  /** Adds one level of arrows for the active cell. Resolves to the number of arrows now shown for it. */
  async trace(direction: Direction, cell: GraphCell | null = activeCell(this.engine)): Promise<number> {
    const unitId = this.engine.univerAPI.getActiveWorkbook()?.getId()
    if (!cell || !unitId) return 0
    if (this.unitId !== unitId) this.clear()
    this.unitId = unitId
    const origin: GraphCell = { sheetId: cell.sheetId, row: cell.row, column: cell.column }
    if (direction === 'precedents' && !formulaOf(this.engine, origin)) {
      const spilled = (await this.audit.trace({ unitId, cells: [origin], direction, levels: 1 })).edges.length > 0
      if (!spilled) {
        notify(this.engine, 'Trace Precedents needs the active cell to contain a formula with references.', 'warning')
        return 0
      }
    }
    const key = cellKey(origin)
    const before = this.traces.get(key) ?? { origin, precedents: 0, dependents: 0, error: false }
    const shown = this.count(origin, direction)
    const next = { ...before, [direction]: before[direction] + 1 }
    this.traces.set(key, next)
    await this.refresh()
    const now = this.count(origin, direction)
    if (now === shown) {
      // Nothing further in that direction: stay at the level that still showed something.
      if (before.precedents || before.dependents || before.error) this.traces.set(key, before)
      else this.traces.delete(key)
      notify(this.engine, shown
        ? `There are no more ${direction} to trace.`
        : direction === 'precedents' ? 'The formula in the active cell refers to no cells.' : 'No formulas refer to the active cell.', 'info')
    }
    this.reportUntraced()
    return now
  }

  /** Excel's Trace Error: red arrows along the chain of error values to where the error starts, blue arrows into that cell. */
  async traceError(cell: GraphCell | null = activeCell(this.engine)): Promise<number> {
    const unitId = this.engine.univerAPI.getActiveWorkbook()?.getId()
    if (!cell || !unitId) return 0
    const origin: GraphCell = { sheetId: cell.sheetId, row: cell.row, column: cell.column }
    if (!isErrorText(valueOf(this.engine, origin, unitId))) {
      notify(this.engine, 'Trace Error needs the active cell to contain an error value.', 'warning')
      return 0
    }
    if (this.unitId !== unitId) this.clear()
    this.unitId = unitId
    const key = cellKey(origin)
    this.traces.set(key, { ...(this.traces.get(key) ?? { origin, precedents: 0, dependents: 0 }), error: true })
    await this.refresh()
    return this.arrows.length
  }

  /**
   * Remove Arrows. With a direction, one level of that kind is removed from every traced cell,
   * as Excel's "Remove Precedent Arrows" does; without, everything goes.
   */
  remove(direction?: Direction): void {
    if (!direction) {
      this.clear()
      return
    }
    for (const [key, trace] of [...this.traces]) {
      const next = { ...trace, [direction]: Math.max(0, trace[direction] - 1), error: direction === 'precedents' ? false : trace.error }
      if (next.precedents || next.dependents || next.error) this.traces.set(key, next)
      else this.traces.delete(key)
    }
    void this.refresh()
  }

  clear(): void {
    this.traces.clear()
    this.arrows = []
    this.untraced = []
    this.request++
    this.overlay.schedule()
  }

  /** What is on screen, for tests and the console. */
  state(): { traces: Trace[]; arrows: Arrow[]; untraced: GraphCell[]; drawn: number; skipped: number } {
    return {
      traces: [...this.traces.values()].map((trace) => ({ ...trace })),
      arrows: this.arrows.map((arrow) => ({ ...arrow })),
      untraced: [...this.untraced],
      drawn: this.drawn.length,
      skipped: this.skipped,
    }
  }

  /** Resolves once the arrows reflect the current workbook. */
  settled(): Promise<void> {
    if (this.refreshTimer) {
      clearTimeout(this.refreshTimer)
      this.refreshTimer = 0
      void this.refresh()
    }
    return this.refreshing
  }

  /**
   * Ctrl+[ and Ctrl+]: selects the precedents or dependents of the active cell, direct or all levels.
   * Those on the active sheet are selected; if there are none there, the first other sheet that has some is shown.
   */
  async select(direction: Direction, allLevels: boolean): Promise<GraphRange[]> {
    const cell = activeCell(this.engine)
    if (!cell) return []
    const found = await this.related(cell, direction, allLevels)
    if (!found.length) {
      notify(this.engine, direction === 'precedents' ? 'The active cell has no precedents.' : 'No formulas refer to the active cell.', 'info')
      return []
    }
    const here = found.filter((range) => range.sheetId === cell.sheetId)
    const chosen = here.length ? here : found.filter((range) => range.sheetId === found[0].sheetId)
    selectRanges(this.engine, chosen)
    return chosen
  }

  /** Precedent ranges or dependent cells of a cell, without drawing anything. */
  async related(cell: GraphCell & { unitId?: string }, direction: Direction, allLevels: boolean): Promise<GraphRange[]> {
    const unitId = cell.unitId ?? this.engine.univerAPI.getActiveWorkbook()?.getId()
    if (!unitId) return []
    const { edges } = await this.audit.trace({
      unitId, cells: [{ sheetId: cell.sheetId, row: cell.row, column: cell.column }], direction, levels: allLevels ? undefined : 1, limit: EDGE_LIMIT,
    })
    const seen = new Set<string>()
    const out: GraphRange[] = []
    for (const edge of edges) {
      const range: GraphRange = direction === 'precedents' ? edge.from : cellRange(edge.to)
      const key = `${range.sheetId}!${range.startRow},${range.startColumn},${range.endRow},${range.endColumn}`
      if (seen.has(key)) continue
      seen.add(key)
      out.push({ sheetId: range.sheetId, startRow: range.startRow, endRow: range.endRow, startColumn: range.startColumn, endColumn: range.endColumn })
    }
    return out
  }

  // ------------------------------------------------------------------ refresh

  private count(origin: GraphCell, direction: Direction): number {
    const key = cellKey(origin)
    return this.arrows.filter((arrow) => arrow.direction === direction && this.originOf.get(arrow) === key).length
  }

  /** Which traced cell each arrow belongs to. */
  private originOf = new WeakMap<Arrow, string>()

  private scheduleRefresh(): void {
    clearTimeout(this.refreshTimer)
    this.refreshTimer = window.setTimeout(() => {
      this.refreshTimer = 0
      void this.refresh()
    }, 40)
  }

  private refresh(): Promise<void> {
    const run = async () => {
      const unitId = this.unitId
      const id = ++this.request
      if (!unitId || !this.traces.size) {
        this.arrows = []
        this.untraced = []
        this.overlay.schedule()
        return
      }
      const arrows: Arrow[] = []
      const untraced = new Map<string, GraphCell>()
      const origins = new WeakMap<Arrow, string>()
      const hasError = this.errorTester(unitId)
      for (const [key, trace] of this.traces) {
        const add = (direction: Direction, edges: TraceEdge[]) => {
          for (const edge of edges) {
            const arrow: Arrow = { direction, level: edge.level, from: edge.from, to: edge.to, error: direction === 'precedents' && hasError(edge.from) }
            origins.set(arrow, key)
            arrows.push(arrow)
          }
        }
        if (trace.precedents) {
          const result = await this.audit.trace({ unitId, cells: [trace.origin], direction: 'precedents', levels: trace.precedents, limit: EDGE_LIMIT })
          add('precedents', result.edges)
          for (const cell of result.untraced) untraced.set(cellKey(cell), cell)
        }
        if (trace.dependents) {
          const result = await this.audit.trace({ unitId, cells: [trace.origin], direction: 'dependents', levels: trace.dependents, limit: EDGE_LIMIT })
          add('dependents', result.edges)
        }
        if (trace.error) add('precedents', await this.errorChain(unitId, trace.origin, hasError))
      }
      if (id !== this.request) return
      // The same arrow can come from two traces (a level-2 precedent of one cell is a level-1 of another).
      const seen = new Set<string>()
      this.arrows = arrows.filter((arrow) => {
        const { from, to } = arrow
        const key = `${arrow.direction}|${from.sheetId}!${from.startRow},${from.startColumn},${from.endRow},${from.endColumn}>${cellKey(to)}`
        if (seen.has(key)) return false
        seen.add(key)
        return true
      })
      this.originOf = origins
      this.untraced = [...untraced.values()]
      this.overlay.schedule()
    }
    this.refreshing = this.refreshing.then(run, run)
    return this.refreshing
  }

  /** Whether a range holds an error value, remembered for the length of one refresh. */
  private errorTester(unitId: string): (range: GraphRange) => boolean {
    const cache = new Map<string, boolean>()
    return (range) => {
      const key = `${range.sheetId}!${range.startRow},${range.startColumn},${range.endRow},${range.endColumn}`
      let result = cache.get(key)
      if (result === undefined) {
        result = false
        let scanned = 0
        scan: for (let row = range.startRow; row <= range.endRow; row++) {
          for (let column = range.startColumn; column <= range.endColumn; column++) {
            if (++scanned > ERROR_SCAN_LIMIT) break scan
            if (isErrorText(valueOf(this.engine, { sheetId: range.sheetId, row, column }, unitId))) {
              result = true
              break scan
            }
          }
        }
        cache.set(key, result)
      }
      return result
    }
  }

  /**
   * From an error cell upstream: while a precedent holds an error, keep only the error-carrying
   * arrows and go on from there; where none does, the error starts, and that cell's precedents are shown.
   */
  private async errorChain(unitId: string, origin: GraphCell, hasError: (range: GraphRange) => boolean): Promise<TraceEdge[]> {
    const out: TraceEdge[] = []
    const seen = new Set([cellKey(origin)])
    let frontier = [origin]
    for (let level = 1; level <= 100 && frontier.length; level++) {
      const { edges } = await this.audit.trace({ unitId, cells: frontier, direction: 'precedents', levels: 1, limit: EDGE_LIMIT })
      const next: GraphCell[] = []
      for (const cell of frontier) {
        const mine = edges.filter((edge) => cellKey(edge.to) === cellKey(cell))
        const bad = mine.filter((edge) => hasError(edge.from))
        for (const edge of bad.length ? bad : mine) out.push({ ...edge, level })
        for (const edge of bad) {
          // Follow the cells of the range that actually hold the error.
          for (let row = edge.from.startRow; row <= edge.from.endRow && next.length < 500; row++) {
            for (let column = edge.from.startColumn; column <= edge.from.endColumn && next.length < 500; column++) {
              const source = { sheetId: edge.from.sheetId, row, column }
              if (seen.has(cellKey(source)) || !isErrorText(valueOf(this.engine, source, unitId))) continue
              seen.add(cellKey(source))
              next.push(source)
            }
          }
        }
      }
      frontier = next
    }
    return out
  }

  private reportUntraced(): void {
    if (!this.untraced.length) return
    const names = this.untraced.slice(0, 3).map((cell) => cellLabel(this.engine, cell, activeCell(this.engine)?.sheetId)).join(', ')
    notify(this.engine, `${names}${this.untraced.length > 3 ? '…' : ''}: a dynamic reference (INDIRECT, OFFSET…) could not be resolved, so it is not traced.`, 'warning')
  }

  // -------------------------------------------------------------------- paint

  paint(frame: Frame): string {
    this.drawn = []
    if (!this.arrows.length || frame.unitId !== this.unitId) return ''
    const { projection, sheetId } = frame
    const { width, height } = projection
    let outlines = ''
    let lines = ''
    let count = 0
    let skipped = 0
    const outlined = new Set<string>()
    const groups = new Map<string, OffSheetGroup>()
    const boxOf = (range: GraphRange) => projection.box(range)

    for (const arrow of this.arrows) {
      const fromHere = arrow.from.sheetId === sheetId
      const toHere = arrow.to.sheetId === sheetId
      if (!fromHere && !toHere) continue
      if (fromHere !== toHere) {
        // One icon per cell stands for all its references on other sheets.
        const cell = toHere ? arrow.to : topLeft(arrow.from)
        const key = `${arrow.direction}|${cellKey(cell)}`
        const group = groups.get(key) ?? { direction: toHere ? 'precedents' : 'dependents', cell, targets: [] }
        group.targets.push(toHere ? arrow.from : cellRange(arrow.to))
        groups.set(key, group)
        continue
      }
      const colour = arrow.error ? RED : BLUE
      if (!single(arrow.from)) {
        const key = `${arrow.from.startRow},${arrow.from.startColumn},${arrow.from.endRow},${arrow.from.endColumn}`
        const box = boxOf(arrow.from)
        if (!outlined.has(key) && boxVisible(box, width, height)) {
          outlined.add(key)
          outlines += `<rect class="au-range" x="${box.left + 0.5}" y="${box.top + 0.5}" width="${Math.max(0, box.right - box.left - 1)}" height="${Math.max(0, box.bottom - box.top - 1)}" stroke="${colour}"/>`
        }
      }
      const source = topLeft(arrow.from)
      // Both ends scrolled away behind the same frozen pane or header: nothing of it is in view.
      if (projection.covered(source) && projection.covered(arrow.to)) continue
      const from = anchorOf(boxOf(cellRange(source)))
      const to = anchorOf(boxOf(cellRange(arrow.to)))
      // Only what can be seen is drawn: a traced model can have tens of thousands of arrows.
      if (!segmentVisible(from, to, width, height, 4)) continue
      if (++count > MAX_DRAWN) {
        // A fan of thousands of arrows is a solid wedge whatever is left out; keep scrolling smooth.
        skipped++
        continue
      }
      const shape = arrowShape(from, to)
      if (!shape) continue
      this.drawn.push({ shape, arrow })
      lines += shapeMarkup(shape, colour, arrow.from.kind === 'dynamic')
    }

    for (const group of groups.values()) {
      const box = boxOf(cellRange(group.cell))
      if (!boxVisible(box, width, height)) continue
      const marker = offSheetMarker(box, group.direction, { width, height })
      if (!marker.arrow) continue
      this.drawn.push({ shape: marker.arrow, group, icon: marker.icon })
      lines += shapeMarkup(marker.arrow, BLACK, true) + sheetIcon(marker.icon)
    }
    this.skipped = skipped
    return outlines + lines
  }

  /** Arrows left undrawn in the last frame because more than MAX_DRAWN crossed the view. */
  private skipped = 0
  /** The arrow whose head the last double-click went to; the next one on it goes to its source. */
  private lastJump = ''

  hit(type: 'click' | 'dblclick' | 'move', point: Point): boolean {
    if (type === 'move' || !this.drawn.length) return false
    for (const item of this.drawn) {
      const onIcon = item.icon && point.x >= item.icon.left - 2 && point.x <= item.icon.right + 2 && point.y >= item.icon.top - 2 && point.y <= item.icon.bottom + 2
      const onLine = distanceToSegment(point, item.shape.line[0], item.shape.head[0]) <= HIT_DISTANCE
      if (item.group && (onIcon || (type === 'dblclick' && onLine))) {
        this.openGoTo(item.group)
        return true
      }
      if (item.arrow && type === 'dblclick' && onLine) {
        // Double-clicking an arrow goes to one end, and again to the other, as in Excel. The first
        // click of the double-click has already moved the selection to whatever cell is under the
        // arrow, so "the other end" is remembered rather than read from the selection.
        const { from, to } = item.arrow
        const key = `${from.sheetId}!${from.startRow},${from.startColumn},${from.endRow},${from.endColumn}>${cellKey(to)}`
        const toSource = this.lastJump === key && !contains(from, to)
        this.lastJump = toSource ? '' : key
        if (toSource) selectRanges(this.engine, [from])
        else goTo(this.engine, to)
        return true
      }
    }
    return false
  }

  /** Text for the Go To list of an off-sheet group. */
  describe(group: OffSheetGroup): Array<{ label: string; range: GraphRange }> {
    return group.targets.map((range) => ({ label: rangeLabel(this.engine, range, undefined, true), range }))
  }
}

function shapeMarkup(shape: ArrowShape, colour: string, dashed: boolean): string {
  const [a, b] = shape.line
  return `<line class="au-arrow${dashed ? ' au-arrow--dashed' : ''}" x1="${a.x.toFixed(1)}" y1="${a.y.toFixed(1)}" x2="${b.x.toFixed(1)}" y2="${b.y.toFixed(1)}" stroke="${colour}"/>`
    + `<circle cx="${shape.dot.x.toFixed(1)}" cy="${shape.dot.y.toFixed(1)}" r="${DOT_RADIUS}" fill="${colour}"/>`
    + `<polygon points="${points(shape.head)}" fill="${colour}"/>`
}

/** A small grid: "this reference is on another sheet". */
function sheetIcon(box: Box): string {
  const size = ICON_SIZE
  const { left: x, top: y } = box
  return `<g class="au-sheet-icon"><rect x="${x}" y="${y}" width="${size}" height="${size}" rx="1.5"/>`
    + `<path d="M${x} ${y + size / 3}h${size}M${x} ${y + (2 * size) / 3}h${size}M${x + size / 3} ${y}v${size}M${x + (2 * size) / 3} ${y}v${size}"/></g>`
}
