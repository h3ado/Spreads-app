/**
 * The accessibility checker at run time (lazy chunk): builds the plain snapshot
 * the rules read from the live workbook, re-runs the rules after edits
 * (debounced; quicker while the panel is open), applies quick fixes as single
 * undo steps, selects what an issue is about, and owns the panel.
 */
import type { IDisposable, IWorkbookData, IWorksheetData, Univer, FUniver } from '@univerjs/presets'
import { CommandType, ICommandService, IResourceManagerService } from '@univerjs/presets'
import { IDrawingManagerService } from '@univerjs/drawing'
import { ISheetDrawingService, SetSheetDrawingCommand } from '@univerjs/sheets-drawing'
import { createRoot, type Root } from 'react-dom/client'
import { whenStill } from '../app/motion'
import { focusGrid } from './landmarks'
import type { A11yIssue, A11yResult } from './model'
import { checkWorkbook } from './rules'
import { type A11ySnapshot, DRAWING_RESOURCE, TABLE_RESOURCE } from './rules/context'
import { A11yPanel } from './ui/A11yPanel'

const RESOURCES = new Set([DRAWING_RESOURCE, TABLE_RESOURCE])
const PANEL_DELAY_MS = 400
const BACKGROUND_DELAY_MS = 1500

export interface RuntimeHooks {
  /** Speaks through the app's live region. */
  say(text: string): void
  /** Called after every run (the status bar listens). */
  onResult(): void
}

/** The live workbook as the rules' plain snapshot (cells and styles by reference, the few resources as JSON). */
export function snapshotOf(engine: { univer: Univer; univerAPI: FUniver }, unitId?: string): A11ySnapshot | null {
  const fWorkbook = unitId ? engine.univerAPI.getWorkbook(unitId) : engine.univerAPI.getActiveWorkbook()
  const workbook = fWorkbook?.getWorkbook()
  if (!fWorkbook || !workbook) return null
  const id = fWorkbook.getId()
  const sheets: Record<string, Partial<IWorksheetData>> = {}
  for (const sheet of workbook.getSheets()) {
    sheets[sheet.getSheetId()] = {
      ...sheet.getConfig(),
      name: sheet.getName(),
      hidden: sheet.isSheetHidden(),
      cellData: sheet.getCellMatrix().getMatrix() as IWorksheetData['cellData'],
      mergeData: sheet.getMergeData(),
    }
  }
  const hooks = engine.univer.__getInjector().get(IResourceManagerService).getAllResourceHooks().filter((hook) => RESOURCES.has(hook.pluginName))
  const resources: IWorkbookData['resources'] = []
  for (const hook of hooks) {
    try {
      resources.push({ name: hook.pluginName, data: hook.toJson(id) })
    } catch {
      // A plugin with nothing for this unit.
    }
  }
  return { sheetOrder: [...workbook.getSheetOrders()], sheets, styles: workbook.getStyles().toJSON(), resources }
}

export class AccessibilityRuntime {
  open = false
  private version = 0
  private last: A11yResult | null = null
  private timer: ReturnType<typeof setTimeout> | null = null
  /** A background check waiting for the user to stop scrolling or dragging. */
  private waiting: (() => void) | null = null
  private readonly listeners = new Set<() => void>()
  private readonly disposables: IDisposable[] = []
  private root: Root | null = null
  private element: HTMLElement | null = null
  /** An issue to keep open in the panel (the alt-text box being typed in). */
  expanded: string | null = null

  constructor(private readonly engine: { univer: Univer; univerAPI: FUniver }, private readonly hooks: RuntimeHooks) {
    const api = engine.univerAPI
    this.disposables.push(api.addEvent(api.Event.CommandExecuted, ({ type, options, params }) => {
      if (type !== CommandType.MUTATION || options?.onlyLocal) return
      const unitId = (params as { unitId?: string } | undefined)?.unitId
      if (unitId && unitId !== api.getActiveWorkbook()?.getId()) return
      this.schedule(this.open ? 'panel' : 'background')
    }))
    this.disposables.push(api.addEvent(api.Event.WorkbookCreated, () => this.schedule('background')))
  }

  private get api(): FUniver {
    return this.engine.univerAPI
  }

  private get injector() {
    return this.engine.univer.__getInjector()
  }

  subscribe = (listener: () => void) => {
    this.listeners.add(listener)
    return () => this.listeners.delete(listener)
  }

  getVersion = () => this.version

  private changed(): void {
    this.version++
    for (const listener of [...this.listeners]) listener()
  }

  result(): A11yResult | null {
    return this.last
  }

  /**
   * Runs the rules after a pause (edits in quick succession run once). The background check reads
   * every cell (a long task on a big sheet), so it also waits until the user is not scrolling or
   * dragging and the page is idle: it no longer lands in the middle of the next drag or scroll.
   */
  schedule(kind: 'panel' | 'background'): void {
    this.cancelPending()
    this.timer = setTimeout(() => {
      this.timer = null
      if (kind === 'panel') this.runNow()
      else this.waiting = whenStill(() => this.runNow())
    }, kind === 'panel' ? PANEL_DELAY_MS : BACKGROUND_DELAY_MS)
  }

  private cancelPending(): void {
    if (this.timer) clearTimeout(this.timer)
    this.timer = null
    this.waiting?.()
    this.waiting = null
  }

  runNow(): A11yResult | null {
    this.cancelPending()
    const snapshot = snapshotOf(this.engine)
    if (!snapshot) return null
    this.last = checkWorkbook(snapshot)
    this.changed()
    this.hooks.onResult()
    return this.last
  }

  show(): void {
    if (!this.root) {
      this.element = document.createElement('div')
      document.body.appendChild(this.element)
      this.root = createRoot(this.element)
      this.root.render(<A11yPanel runtime={this} />)
    }
    this.open = true
    const result = this.runNow()
    if (result) this.hooks.say(`Accessibility check: ${summaryText(result)}`)
  }

  close(returnFocus = true): void {
    if (!this.open) return
    this.open = false
    this.expanded = null
    this.changed()
    if (returnFocus) focusGrid()
  }

  say(text: string): void {
    this.hooks.say(text)
  }

  sheetName(sheetId: string): string {
    return this.api.getActiveWorkbook()?.getSheetBySheetId(sheetId)?.getSheetName() ?? sheetId
  }

  /** Selects the cells or the object an issue is about, on its sheet. */
  reveal(issue: A11yIssue): void {
    const fWorkbook = this.api.getActiveWorkbook()
    const fSheet = fWorkbook?.getSheetBySheetId(issue.sheetId)
    if (!fWorkbook || !fSheet) return
    if (fWorkbook.getActiveSheet().getSheetId() !== issue.sheetId) fWorkbook.setActiveSheet(fSheet)
    if (issue.range) {
      const r = issue.range
      fSheet.getRange(r.startRow, r.startColumn, r.endRow - r.startRow + 1, r.endColumn - r.startColumn + 1).activate()
    } else if (issue.objectId) {
      this.injector.get(IDrawingManagerService).focusDrawing([{ unitId: fWorkbook.getId(), subUnitId: issue.sheetId, drawingId: issue.objectId }])
    }
  }

  /** The object's current alt text, for the inline box. */
  altText(issue: A11yIssue): string {
    const unitId = this.api.getActiveWorkbook()?.getId()
    if (!unitId || !issue.objectId) return ''
    const drawing = this.injector.get(ISheetDrawingService).getDrawingByParam({ unitId, subUnitId: issue.sheetId, drawingId: issue.objectId }) as { description?: string } | null
    return drawing?.description ?? ''
  }

  /** Writes an object's alt text (or marks it decorative) as one undo step. */
  setAltText(issue: A11yIssue, text: string, decorative = false): boolean {
    const unitId = this.api.getActiveWorkbook()?.getId()
    if (!unitId || !issue.objectId) return false
    const drawing = this.injector.get(ISheetDrawingService).getDrawingByParam({ unitId, subUnitId: issue.sheetId, drawingId: issue.objectId })
    if (!drawing) return false
    const next = { ...drawing, description: text.trim(), decorative }
    const ok = this.injector.get(ICommandService).syncExecuteCommand(SetSheetDrawingCommand.id, { unitId, drawings: [next] })
    if (ok) this.afterFix(decorative ? 'Marked as decorative' : 'Alternative text added')
    return ok
  }

  unmerge(issue: A11yIssue): boolean {
    const fSheet = this.api.getActiveWorkbook()?.getSheetBySheetId(issue.sheetId)
    const r = issue.range
    if (!fSheet || !r) return false
    fSheet.getRange(r.startRow, r.startColumn, r.endRow - r.startRow + 1, r.endColumn - r.startColumn + 1).breakApart()
    this.afterFix('Cells unmerged')
    return true
  }

  renameSheet(issue: A11yIssue, name: string): string | null {
    const fWorkbook = this.api.getActiveWorkbook()
    const fSheet = fWorkbook?.getSheetBySheetId(issue.sheetId)
    const clean = name.trim()
    if (!fWorkbook || !fSheet) return 'The sheet is gone.'
    if (!clean) return 'Type a name.'
    if (clean.length > 31 || /[\\/?*[\]:]/.test(clean)) return 'Sheet names have up to 31 characters and none of \\ / ? * [ ] :'
    if (fWorkbook.getSheets().some((s) => s.getSheetId() !== issue.sheetId && s.getSheetName().toLowerCase() === clean.toLowerCase())) return 'Another sheet has that name.'
    fSheet.setName(clean)
    this.afterFix(`Sheet renamed to ${clean}`)
    return null
  }

  setFontColor(issue: A11yIssue, color: string): boolean {
    const fSheet = this.api.getActiveWorkbook()?.getSheetBySheetId(issue.sheetId)
    const r = issue.range
    if (!fSheet || !r) return false
    fSheet.getRange(r.startRow, r.startColumn, r.endRow - r.startRow + 1, r.endColumn - r.startColumn + 1).setFontColor(color)
    this.afterFix(`Font colour changed to ${color}`)
    return true
  }

  private afterFix(message: string): void {
    this.expanded = null
    this.runNow()
    this.say(`${message}. ${this.last ? summaryText(this.last) : ''}`)
  }

  dispose(): void {
    this.cancelPending()
    if (this.timer) clearTimeout(this.timer)
    this.disposables.forEach((d) => d.dispose())
    const root = this.root
    this.root = null
    if (root) queueMicrotask(() => root.unmount())
    this.element?.remove()
  }
}

export function summaryText(result: A11yResult): string {
  const total = result.errors + result.warnings + result.tips
  if (!total) return 'no issues found'
  const parts = [
    result.errors ? `${result.errors} error${result.errors === 1 ? '' : 's'}` : '',
    result.warnings ? `${result.warnings} warning${result.warnings === 1 ? '' : 's'}` : '',
    result.tips ? `${result.tips} tip${result.tips === 1 ? '' : 's'}` : '',
  ].filter(Boolean)
  return parts.join(', ')
}

export function startAccessibility(engine: { univer: Univer; univerAPI: FUniver }, hooks: RuntimeHooks): AccessibilityRuntime {
  return new AccessibilityRuntime(engine, hooks)
}
