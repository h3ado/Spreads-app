/**
 * Watch Window: a list of cells whose values stay in view in a side panel
 * while the user works elsewhere. The list is part of the workbook (the audit
 * resource, changed through a mutation); whether the panel is open is not.
 */
import type { IDisposable } from '@univerjs/presets'
import { CommandType, ICommandService } from '@univerjs/presets'
import { IDefinedNamesService } from '@univerjs/engine-formula'
import type { BehaviorSubject } from 'rxjs'
import { rangeOfRefersTo, WORKBOOK_SCOPE } from './names/logic'
import { activeCell, cellLabel, displayValue, type Engine, formulaOf, goTo, injectorOf, notify, selectedRanges, sheetName, valueOf, workbookOf } from './sheet'
import { type AuditStore, type CellAddress, SET_WATCHES_MUTATION } from './store'

export const WATCH_COMPONENT = 'sheet-audit-watch-window'
const SIDEBAR_ID = 'sheet-audit-watch-window'
/** Adding a whole column must not create a million watches. */
const MAX_NEW_WATCHES = 500

export interface WatchRow {
  key: string
  cell: CellAddress
  workbook: string
  sheet: string
  /** Defined name that refers to exactly this cell, if any. */
  name: string
  address: string
  value: string
  formula: string
}

export class WatchController {
  private readonly disposables: IDisposable[] = []
  private readonly listeners = new Set<() => void>()
  private sidebar: IDisposable | null = null
  private version = 0

  constructor(private readonly engine: Engine, private readonly store: AuditStore, private readonly flag: BehaviorSubject<boolean>) {
    const api = engine.univerAPI
    const bump = () => this.bump()
    this.disposables.push(
      { dispose: store.subscribe((event) => {
        if (event.type !== 'ignored') bump()
      }) },
      // Values change when a calculation finishes and when cells are edited; names when sheets are renamed.
      api.getFormula().calculationEnd(bump),
      api.addEvent(api.Event.CommandExecuted, (command) => {
        if (!this.sidebar || command.type !== CommandType.MUTATION) return
        if (/^sheet\.mutation\.(set-range-values|set-worksheet-name|insert-|remove-|move-)|defined-name/.test(command.id)) bump()
      }),
      // The panel describes one workbook; a new or opened file starts with it closed.
      api.addEvent(api.Event.WorkbookDisposed, () => this.close()),
    )
  }

  dispose(): void {
    this.close()
    this.disposables.forEach((d) => d.dispose())
    this.disposables.length = 0
    this.listeners.clear()
  }

  readonly subscribe = (listener: () => void): (() => void) => {
    this.listeners.add(listener)
    return () => this.listeners.delete(listener)
  }

  /** Changes whenever the rows may have; lets the panel skip work when nothing did. */
  getVersion = (): number => this.version

  private bump(): void {
    this.version++
    for (const listener of [...this.listeners]) listener()
  }

  // -------------------------------------------------------------------- panel

  isOpen(): boolean {
    return !!this.sidebar
  }

  open(): void {
    if (this.sidebar || !this.engine.univerAPI.getActiveWorkbook()) return
    this.sidebar = this.engine.univerAPI.openSidebar({
      id: SIDEBAR_ID,
      header: { title: 'Watch Window' },
      children: { label: WATCH_COMPONENT },
      width: 420,
      onClose: () => {
        this.sidebar = null
        this.flag.next(false)
      },
    })
    this.flag.next(true)
    this.bump()
  }

  close(): void {
    const sidebar = this.sidebar
    this.sidebar = null
    this.flag.next(false)
    sidebar?.dispose()
  }

  toggle(): void {
    if (this.sidebar) this.close()
    else this.open()
  }

  // --------------------------------------------------------------------- list

  private unitId(): string | null {
    return this.engine.univerAPI.getActiveWorkbook()?.getId() ?? null
  }

  watches(): CellAddress[] {
    const unitId = this.unitId()
    return unitId ? this.store.get(unitId).watches : []
  }

  private save(watches: CellAddress[]): void {
    const unitId = this.unitId()
    if (!unitId) return
    injectorOf(this.engine).get(ICommandService).syncExecuteCommand(SET_WATCHES_MUTATION, { unitId, watches })
  }

  /** Adds cells to the list: the given ones, or every cell of the current selection. Returns how many were new. */
  add(cells?: CellAddress[]): number {
    let list = cells
    if (!list) {
      list = []
      outer: for (const range of selectedRanges(this.engine)) {
        for (let row = range.startRow; row <= range.endRow; row++) {
          for (let column = range.startColumn; column <= range.endColumn; column++) {
            if (list.length >= MAX_NEW_WATCHES) {
              notify(this.engine, `Only the first ${MAX_NEW_WATCHES} cells of the selection were added.`, 'warning')
              break outer
            }
            list.push({ sheetId: range.sheetId, row, column })
          }
        }
      }
      if (!list.length) {
        const cell = activeCell(this.engine)
        if (cell) list.push({ sheetId: cell.sheetId, row: cell.row, column: cell.column })
      }
    }
    const current = this.watches()
    const seen = new Set(current.map((cell) => `${cell.sheetId}!${cell.row},${cell.column}`))
    const fresh = list.filter((cell) => {
      const key = `${cell.sheetId}!${cell.row},${cell.column}`
      if (seen.has(key)) return false
      seen.add(key)
      return true
    })
    if (fresh.length) this.save([...current, ...fresh])
    return fresh.length
  }

  remove(keys: string[]): void {
    const drop = new Set(keys)
    const current = this.watches()
    const kept = current.filter((cell) => !drop.has(`${cell.sheetId}!${cell.row},${cell.column}`))
    if (kept.length !== current.length) this.save(kept)
  }

  clear(): void {
    if (this.watches().length) this.save([])
  }

  goTo(cell: CellAddress): void {
    goTo(this.engine, cell)
  }

  /** The table the panel shows. Watches on sheets that no longer exist are left out. */
  rows(): WatchRow[] {
    const unitId = this.unitId()
    const workbook = workbookOf(this.engine)
    if (!unitId || !workbook) return []
    const names = this.singleCellNames(unitId)
    const book = this.engine.univerAPI.getActiveWorkbook()?.getName() || 'Workbook'
    return this.watches().flatMap((cell): WatchRow[] => {
      const sheet = sheetName(this.engine, cell.sheetId)
      if (!sheet) return []
      const key = `${cell.sheetId}!${cell.row},${cell.column}`
      return [{
        key,
        cell,
        workbook: book,
        sheet,
        name: names.get(key) ?? '',
        address: cellLabel(this.engine, cell, cell.sheetId),
        value: displayValue(valueOf(this.engine, cell, unitId)),
        formula: formulaOf(this.engine, cell) ?? '',
      }]
    })
  }

  /** Names that refer to one cell, by that cell. */
  private singleCellNames(unitId: string): Map<string, string> {
    const out = new Map<string, string>()
    const workbook = workbookOf(this.engine)
    const map = injectorOf(this.engine).get(IDefinedNamesService).getDefinedNameMap(unitId) ?? {}
    for (const item of Object.values(map)) {
      const target = rangeOfRefersTo(item.formulaOrRefString)
      if (!target || target.range.startRow !== target.range.endRow || target.range.startColumn !== target.range.endColumn) continue
      const scopeSheet = item.localSheetId && item.localSheetId !== WORKBOOK_SCOPE ? workbook?.getSheetBySheetId(item.localSheetId) : null
      const sheet = target.sheet !== undefined ? workbook?.getSheetBySheetName(target.sheet) : scopeSheet
      if (!sheet) continue
      const key = `${sheet.getSheetId()}!${target.range.startRow},${target.range.startColumn}`
      if (!out.has(key)) out.set(key, item.name)
    }
    return out
  }
}
