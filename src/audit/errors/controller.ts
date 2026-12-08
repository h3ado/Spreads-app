/**
 * Error checking on the UI thread: reads the live sheet for the rules
 * (rules.ts), draws the corner triangles, shows the button and menu beside a
 * flagged cell, and walks the issues for the Error Checking dialog.
 *
 * Cost. Only cells on screen (plus a margin) are ever checked for the
 * triangles, and each result is remembered until something invalidates it:
 * calculation results invalidate the cells they touch and their neighbours;
 * an edit or a structural change invalidates the sheet, which costs one
 * screenful of checks. The dialog scans forward from the current cell and
 * stops at the first issue, so it does not check the whole sheet either.
 */
import { RangeProtectionRuleModel, WorksheetProtectionRuleModel } from '@univerjs/preset-sheets-core'
import type { ICellData, IDisposable, Nullable, Worksheet } from '@univerjs/presets'
import { CommandType, ICommandService } from '@univerjs/presets'
import { FormulaDataModel } from '@univerjs/engine-formula'
import type { Box, Point } from '../arrows/geometry'
import type { DialogHost } from '../dialogs'
import type { GraphCell } from '../graph'
import type { Frame, Painter, SheetOverlay } from '../overlay'
import { activeCell, CELL_BOOLEAN, CELL_FORCE_TEXT, CELL_TEXT, cellLabel, type Engine, formulaOf, goTo, injectorOf, worksheetOf } from '../sheet'
import { type AuditStore, type RuleId, SET_IGNORED_MUTATION, SET_OPTIONS_MUTATION } from '../store'
import { Signal } from '../ui/common'
import { type CellInfo, type Checker, createChecker, type Issue, type RuleSheet, type TableArea } from './rules'

const FLAG_SIZE = 6
/** Rows and columns checked beyond the edge of the screen, so a small scroll finds them ready. */
const MARGIN = 4
/** Cells the dialog scans per step before yielding; a sheet of formulas is walked in slices. */
const SCAN_LIMIT = 400_000

interface SheetCache {
  version: number
  checker: Checker
  issues: Map<number, Issue | null>
  ignored: Set<string>
  used: { endRow: number; endColumn: number } | null
}

const cellId = (row: number, column: number) => row * 16384 + column

export interface IssueView extends Issue {
  sheetId: string
  label: string
  formula: string | null
}

export class ErrorCheckController implements Painter {
  readonly changed = new Signal()
  private readonly disposables: IDisposable[] = []
  private readonly caches = new Map<string, SheetCache>()
  private version = 0
  /** Flagged cells drawn in the last frame, for hit-testing. */
  private drawn: Array<{ row: number; column: number; box: Box }> = []
  private readonly button = document.createElement('button')
  private readonly menu = document.createElement('div')
  private buttonCell: { row: number; column: number; sheetId: string } | null = null
  private hoverCell: { row: number; column: number } | null = null
  /** The issue the dialog shows. */
  private current: IssueView | null = null
  private complete = false

  constructor(
    private readonly engine: Engine,
    private readonly store: AuditStore,
    private readonly overlay: SheetOverlay,
    private readonly dialogs: DialogHost,
    private readonly showSteps: (cell: GraphCell) => void,
  ) {
    const api = engine.univerAPI
    this.button.type = 'button'
    this.button.className = 'au-flag-button'
    this.button.textContent = '!'
    this.button.setAttribute('aria-haspopup', 'menu')
    this.button.addEventListener('mousedown', (event) => event.preventDefault())
    this.button.addEventListener('click', (event) => {
      event.stopPropagation()
      if (this.menu.isConnected) this.closeMenu()
      else this.openMenu()
    })
    this.menu.className = 'au-menu'
    this.menu.setAttribute('role', 'menu')
    this.menu.addEventListener('mousedown', (event) => event.preventDefault())
    this.menu.addEventListener('click', (event) => {
      const action = (event.target as HTMLElement).closest('button')?.dataset.action
      if (action) this.menuAction(action)
    })
    this.menu.addEventListener('keydown', (event) => {
      if (event.key === 'Escape') this.closeMenu()
      event.stopPropagation()
    })
    const dismiss = (event: MouseEvent) => {
      if (this.menu.isConnected && !this.menu.contains(event.target as Node) && event.target !== this.button) this.closeMenu()
    }
    document.addEventListener('mousedown', dismiss, true)

    this.disposables.push(
      overlay.add(this),
      { dispose: () => document.removeEventListener('mousedown', dismiss, true) },
      { dispose: store.subscribe((event) => {
        if (event.type === 'watches') return
        this.invalidate()
      }) },
      api.addEvent(api.Event.CommandExecuted, (command) => {
        const { options } = command
        if (command.type !== CommandType.MUTATION) return
        const params = command.params as { unitId?: string; subUnitId?: string; cellValue?: Record<number, Record<number, unknown>> } | undefined
        if (!params?.unitId) return
        if (command.id === 'sheet.mutation.set-range-values' && (options as { onlyLocal?: boolean } | undefined)?.onlyLocal && params.subUnitId) {
          this.invalidateCells(params.unitId, params.subUnitId, params.cellValue ?? {})
        } else if (/^(sheet|sheets-table|formula\.mutation\.set-(defined-name|array-formula))|table|protection|defined-name/.test(command.id)) {
          this.invalidate()
        }
      }),
      api.addEvent(api.Event.SelectionChanged, () => {
        this.closeMenu()
        this.overlay.schedule()
      }),
      api.addEvent(api.Event.WorkbookDisposed, () => {
        this.caches.clear()
        this.current = null
        this.hideButton()
      }),
    )
  }

  dispose(): void {
    this.disposables.forEach((d) => d.dispose())
    this.disposables.length = 0
    this.button.remove()
    this.menu.remove()
    this.caches.clear()
  }

  // ------------------------------------------------------------------- options

  private unitId(): string | null {
    return this.engine.univerAPI.getActiveWorkbook()?.getId() ?? null
  }

  options(): { checking: boolean; rules: Record<RuleId, boolean> } {
    const unitId = this.unitId()
    const { checking, rules } = this.store.get(unitId ?? '')
    return { checking, rules: { ...rules } }
  }

  setOptions(options: { checking?: boolean; rules?: Partial<Record<RuleId, boolean>> }): void {
    const unitId = this.unitId()
    if (unitId) injectorOf(this.engine).get(ICommandService).syncExecuteCommand(SET_OPTIONS_MUTATION, { unitId, ...options })
  }

  /** How many cells have their indicator dismissed, over the whole workbook. */
  ignoredCount(): number {
    const unitId = this.unitId()
    return unitId ? Object.values(this.store.get(unitId).ignored).reduce((sum, cells) => sum + cells.length, 0) : 0
  }

  resetIgnored(): void {
    const unitId = this.unitId()
    if (!unitId) return
    const commands = injectorOf(this.engine).get(ICommandService)
    for (const sheetId of Object.keys(this.store.get(unitId).ignored)) commands.syncExecuteCommand(SET_IGNORED_MUTATION, { unitId, subUnitId: sheetId, cells: [] })
  }

  ignore(cell: GraphCell): void {
    const unitId = this.unitId()
    if (!unitId) return
    const cells = [...this.store.ignoredSet(unitId, cell.sheetId).add(`${cell.row},${cell.column}`)]
    injectorOf(this.engine).get(ICommandService).syncExecuteCommand(SET_IGNORED_MUTATION, { unitId, subUnitId: cell.sheetId, cells })
  }

  // ----------------------------------------------------------------- checking

  private invalidate(): void {
    this.version++
    this.caches.clear()
    this.overlay.schedule()
    this.changed.emit()
  }

  /** Results that just arrived for some cells: those cells and the ones beside them (the pattern rule looks at neighbours). */
  private invalidateCells(unitId: string, sheetId: string, cells: Record<number, Record<number, unknown>>): void {
    const cache = this.caches.get(`${unitId}|${sheetId}`)
    if (!cache) return
    let count = 0
    for (const [rowKey, columns] of Object.entries(cells)) {
      const row = Number(rowKey)
      for (const columnKey of Object.keys(columns ?? {})) {
        // A large recalculation: cheaper to start the sheet over than to pick cells out.
        if (++count > 5000) {
          this.caches.delete(`${unitId}|${sheetId}`)
          this.overlay.schedule()
          return
        }
        const column = Number(columnKey)
        for (const [dr, dc] of [[0, 0], [-1, 0], [1, 0], [0, -1], [0, 1]]) cache.issues.delete(cellId(row + dr, column + dc))
      }
    }
    if (count) this.overlay.schedule()
  }

  /** A read-only view of a sheet for the rules. */
  private ruleSheet(unitId: string, sheet: Worksheet): RuleSheet {
    const injector = injectorOf(this.engine)
    const sheetId = sheet.getSheetId()
    const model = injector.get(FormulaDataModel)
    const read = (target: Worksheet, id: string) => (row: number, column: number): CellInfo | null => {
      const raw = target.getCellRaw(row, column) as Nullable<ICellData>
      if (!raw) return null
      const formula = typeof raw.f === 'string' && raw.f.startsWith('=') ? raw.f : raw.si != null ? model.getFormulaStringByCell(row, column, id, unitId) ?? null : null
      let value = (raw.v ?? null) as CellInfo['value']
      if (value === '') value = null
      if (raw.t === CELL_BOOLEAN && value !== null) value = value === 1 || value === true || value === 'TRUE'
      const text = typeof value === 'string' && (raw.t === CELL_TEXT || raw.t === CELL_FORCE_TEXT || raw.t == null)
      if (value === null && !formula) return null
      return { value, formula, text }
    }
    const workbook = sheet.getUnitId() === unitId ? this.engine.univerAPI.getWorkbook(unitId)?.getWorkbook() : null
    const others = new Map<string, ((row: number, column: number) => CellInfo | null) | null>()
    let protection: RuleSheet['protection'] = null
    try {
      const whole = !!injector.get(WorksheetProtectionRuleModel).getRule(unitId, sheetId)
      const ranges = injector.get(RangeProtectionRuleModel).getSubunitRuleList(unitId, sheetId).flatMap((rule) => rule.ranges ?? [])
      if (whole || ranges.length) protection = { whole, ranges }
    } catch {
      // No protection services in this setup: the rule simply never fires.
    }
    const fSheet = this.engine.univerAPI.getWorkbook(unitId)?.getSheetBySheetId(sheetId) as unknown as { getSubTableInfos?: () => Array<{ range: TableArea; showHeader: boolean }> } | undefined
    const tables: TableArea[] = (fSheet?.getSubTableInfos?.() ?? []).map(({ range, showHeader }) => ({
      startRow: range.startRow, endRow: range.endRow, startColumn: range.startColumn, endColumn: range.endColumn, header: showHeader !== false,
    }))
    return {
      rowCount: sheet.getRowCount(),
      columnCount: sheet.getColumnCount(),
      cell: read(sheet, sheetId),
      cellOn: (name, row, column) => {
        const key = name.toLowerCase()
        if (!others.has(key)) {
          const other = workbook?.getSheetBySheetName(name) ?? workbook?.getSheets().find((candidate) => candidate.getName().toLowerCase() === key)
          others.set(key, other ? read(other, other.getSheetId()) : null)
        }
        const reader = others.get(key)
        return reader ? reader(row, column) : undefined
      },
      protection,
      tables,
    }
  }

  private cacheOf(unitId: string, sheetId: string): SheetCache | null {
    const key = `${unitId}|${sheetId}`
    let cache = this.caches.get(key)
    if (cache && cache.version === this.version) return cache
    const sheet = worksheetOf(this.engine, sheetId, unitId)
    if (!sheet) return null
    const state = this.store.get(unitId)
    const range = sheet.getCellMatrix().getDataRange()
    cache = {
      version: this.version,
      checker: createChecker(this.ruleSheet(unitId, sheet), state.rules),
      issues: new Map(),
      ignored: new Set(state.ignored[sheetId] ?? []),
      used: range && range.endRow >= 0 && range.endColumn >= 0 ? { endRow: range.endRow, endColumn: range.endColumn } : null,
    }
    this.caches.set(key, cache)
    return cache
  }

  /** The issue of one cell, ignoring nothing. */
  private issueOf(cache: SheetCache, row: number, column: number): Issue | null {
    const id = cellId(row, column)
    let issue = cache.issues.get(id)
    if (issue === undefined) {
      issue = cache.checker.check(row, column)
      cache.issues.set(id, issue)
    }
    return issue
  }

  /** The issue a cell is flagged with, unless the user dismissed it. */
  issueAt(cell: GraphCell, unitId = this.unitId()): Issue | null {
    const cache = unitId ? this.cacheOf(unitId, cell.sheetId) : null
    if (!cache || cache.ignored.has(`${cell.row},${cell.column}`)) return null
    return this.issueOf(cache, cell.row, cell.column)
  }

  /** Every flagged cell of a sheet (the active one by default), in reading order. For tests and the console. */
  issues(sheetId?: string, limit = 5000): IssueView[] {
    const unitId = this.unitId()
    const id = sheetId ?? this.engine.univerAPI.getActiveWorkbook()?.getActiveSheet()?.getSheetId()
    const cache = unitId && id ? this.cacheOf(unitId, id) : null
    if (!cache?.used || !id) return []
    const out: IssueView[] = []
    for (let row = 0; row <= cache.used.endRow && out.length < limit; row++) {
      for (let column = 0; column <= cache.used.endColumn && out.length < limit; column++) {
        if (cache.ignored.has(`${row},${column}`)) continue
        const issue = this.issueOf(cache, row, column)
        if (issue) out.push(this.view(issue, id))
      }
    }
    return out
  }

  private view(issue: Issue, sheetId: string): IssueView {
    const cell = { sheetId, row: issue.row, column: issue.column }
    return { ...issue, sheetId, label: cellLabel(this.engine, cell, sheetId), formula: formulaOf(this.engine, cell) }
  }

  // ------------------------------------------------------------------- dialog

  /** Opens the dialog on the first issue at or after the active cell. */
  open(): void {
    this.current = null
    this.complete = false
    this.progress = 0
    const start = activeCell(this.engine)
    this.step(1, start ? { row: start.row, column: start.column - 1 } : undefined)
    if (!this.dialogs.isOpen('error-checking')) this.dialogs.open('error-checking')
    this.changed.emit()
  }

  openOptions(): void {
    this.dialogs.open('error-options')
  }

  currentIssue(): IssueView | null {
    return this.current
  }

  /** No issue is left in the direction last searched. */
  isComplete(): boolean {
    return this.complete
  }

  next(): void {
    this.step(1)
  }

  previous(): void {
    this.step(-1)
  }

  /**
   * Moves to the nearest issue after (before) `from` in reading order. The walk starts at the
   * active cell, runs to the end of the sheet, continues from the top and is complete when it
   * is back where it started, as in Excel.
   */
  private step(direction: 1 | -1, from?: { row: number; column: number }): void {
    const unitId = this.unitId()
    const sheetId = this.engine.univerAPI.getActiveWorkbook()?.getActiveSheet()?.getSheetId()
    const cache = unitId && sheetId ? this.cacheOf(unitId, sheetId) : null
    if (!cache?.used || !sheetId || !this.options().checking) {
      this.current = null
      this.complete = true
      this.changed.emit()
      return
    }
    const columns = cache.used.endColumn + 1
    const total = (cache.used.endRow + 1) * columns
    const origin = from ?? this.current ?? { row: 0, column: direction === 1 ? -1 : 0 }
    let index = Math.min(total, Math.max(-1, origin.row * columns + Math.min(origin.column, columns)))
    let found: Issue | null = null
    let distance = 0
    for (let scanned = 1; scanned <= Math.min(total, SCAN_LIMIT); scanned++) {
      index = (index + direction + total) % total
      const row = Math.floor(index / columns)
      const column = index % columns
      if (cache.ignored.has(`${row},${column}`)) continue
      const issue = this.issueOf(cache, row, column)
      if (issue) {
        found = issue
        distance = scanned
        break
      }
    }
    if (direction === -1) {
      // Nothing earlier in this walk: stay on the first issue.
      if (!found || this.progress - distance < 1) return
      this.progress -= distance
    } else if (!found || this.progress + distance > total) {
      this.current = null
      this.complete = true
      this.changed.emit()
      return
    } else this.progress += distance
    this.complete = false
    this.current = this.view(found, sheetId)
    goTo(this.engine, { sheetId, row: this.current.row, column: this.current.column })
    this.changed.emit()
  }

  /** How many cells the walk has covered since it started; the whole sheet means it is complete. */
  private progress = 0

  /** Dismisses the issue in the dialog and moves on. */
  ignoreCurrent(): void {
    const issue = this.current
    if (!issue) return
    this.ignore({ sheetId: issue.sheetId, row: issue.row, column: issue.column })
    this.step(1, issue)
  }

  showCalculationSteps(): void {
    if (this.current?.formula) this.showSteps({ sheetId: this.current.sheetId, row: this.current.row, column: this.current.column })
  }

  /** Selects the cell and starts editing it, leaving the dialog. */
  editCurrent(): void {
    const issue = this.current
    if (!issue) return
    this.dialogs.close('error-checking')
    this.edit({ sheetId: issue.sheetId, row: issue.row, column: issue.column })
  }

  private edit(cell: GraphCell): void {
    goTo(this.engine, cell)
    const fWorkbook = this.engine.univerAPI.getActiveWorkbook() as unknown as { startEditing?: () => boolean } | null
    // After the selection has settled, or the editor opens on the previous cell.
    setTimeout(() => fWorkbook?.startEditing?.(), 0)
  }

  // -------------------------------------------------------------------- paint

  paint(frame: Frame): string {
    this.drawn = []
    const state = this.store.get(frame.unitId)
    const cache = state.checking ? this.cacheOf(frame.unitId, frame.sheetId) : null
    if (!cache?.used) {
      this.hideButton()
      return ''
    }
    const { projection } = frame
    let markup = ''
    const seen = new Set<number>()
    for (const span of frame.visible) {
      const endRow = Math.min(span.endRow + MARGIN, cache.used.endRow)
      const endColumn = Math.min(span.endColumn + MARGIN, cache.used.endColumn)
      for (let row = Math.max(0, span.startRow - MARGIN); row <= endRow; row++) {
        for (let column = Math.max(0, span.startColumn - MARGIN); column <= endColumn; column++) {
          const id = cellId(row, column)
          if (seen.has(id)) continue
          seen.add(id)
          const issue = this.issueOf(cache, row, column)
          if (!issue || cache.ignored.has(`${row},${column}`)) continue
          const box = projection.box({ startRow: row, endRow: row, startColumn: column, endColumn: column })
          // Hidden, or scrolled under a frozen pane: nothing to mark.
          if (box.right - box.left < FLAG_SIZE || box.bottom - box.top < FLAG_SIZE) continue
          if (box.right < 0 || box.bottom < 0 || box.left > projection.width || box.top > projection.height) continue
          this.drawn.push({ row, column, box })
          const size = Math.max(4, Math.min(FLAG_SIZE * frame.zoom, 9))
          markup += `<polygon class="au-flag${issue.rule === 'hardCoded' ? ' au-flag--model' : ''}" points="${box.left},${box.top} ${box.left + size},${box.top} ${box.left},${box.top + size}"/>`
        }
      }
    }
    this.placeButton(frame)
    return markup
  }

  hit(type: 'click' | 'dblclick' | 'move', point: Point): boolean {
    if (type !== 'move') return false
    const over = this.drawn.find(({ box }) => point.x >= box.left && point.x <= box.right && point.y >= box.top && point.y <= box.bottom)
    const next = over ? { row: over.row, column: over.column } : null
    if (next?.row !== this.hoverCell?.row || next?.column !== this.hoverCell?.column) {
      this.hoverCell = next
      // Not while the menu is open: it belongs to the cell it was opened for.
      if (!this.menu.isConnected) this.overlay.schedule()
    }
    return false
  }

  /** The "!" button sits beside the flagged cell under the mouse, else beside the active cell if it is flagged. */
  private placeButton(frame: Frame): void {
    if (this.menu.isConnected) return
    const active = activeCell(this.engine)
    const target = this.hoverCell ?? (active && active.sheetId === frame.sheetId ? { row: active.row, column: active.column } : null)
    const drawn = target && this.drawn.find((item) => item.row === target.row && item.column === target.column)
    const place = this.overlay.placement()
    if (!drawn || !place) {
      this.hideButton()
      return
    }
    this.buttonCell = { ...target!, sheetId: frame.sheetId }
    const issue = this.issueAt(this.buttonCell, frame.unitId)
    this.button.title = issue ? `${issue.title}. Click for options.` : ''
    this.button.setAttribute('aria-label', this.button.title)
    if (this.button.parentElement !== place.host) place.host.appendChild(this.button)
    // To the left of the cell, or inside its left edge when there is no room (column A).
    const left = place.left + (drawn.box.left - 20 >= frame.projection.pane.x - 20 && drawn.box.left >= 66 ? drawn.box.left - 20 : drawn.box.right + 2)
    this.button.style.left = `${left}px`
    this.button.style.top = `${place.top + drawn.box.top + 1}px`
  }

  private hideButton(): void {
    this.button.remove()
    this.buttonCell = null
  }

  private openMenu(): void {
    const cell = this.buttonCell
    const issue = cell && this.issueAt(cell)
    if (!cell || !issue || !this.button.parentElement) return
    const hasFormula = !!formulaOf(this.engine, cell)
    const item = (action: string, label: string) => `<button type="button" role="menuitem" data-action="${action}">${label}</button>`
    this.menu.innerHTML = `<div class="au-menu__title">${issue.title}</div>`
      + item('help', 'Help on this Error')
      + (hasFormula ? item('steps', 'Show Calculation Steps') : '')
      + item('ignore', 'Ignore Error')
      + item('edit', 'Edit in Formula Bar')
      + item('options', 'Error Checking Options…')
    this.menu.style.left = this.button.style.left
    this.menu.style.top = `${Number.parseFloat(this.button.style.top) + 20}px`
    this.button.parentElement.appendChild(this.menu)
    this.button.setAttribute('aria-expanded', 'true')
    this.menu.querySelector<HTMLButtonElement>('button')?.focus()
  }

  private closeMenu(): void {
    if (!this.menu.isConnected) return
    this.menu.remove()
    this.button.setAttribute('aria-expanded', 'false')
  }

  private menuAction(action: string): void {
    const cell = this.buttonCell
    this.closeMenu()
    if (!cell) return
    if (action === 'ignore') this.ignore(cell)
    else if (action === 'steps') this.showSteps(cell)
    else if (action === 'edit') this.edit(cell)
    else if (action === 'options') this.openOptions()
    else if (action === 'help') {
      // The dialog is where the explanation lives; open it on this cell.
      goTo(this.engine, cell)
      this.current = null
      this.progress = 0
      this.step(1, { row: cell.row, column: cell.column - 1 })
      this.helpRequested = true
      if (!this.dialogs.isOpen('error-checking')) this.dialogs.open('error-checking')
      this.changed.emit()
    }
  }

  /** Set when the dialog was opened through "Help on this Error", so it starts with the help showing. */
  helpRequested = false
}
