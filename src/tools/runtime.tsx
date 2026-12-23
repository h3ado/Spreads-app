/**
 * Entry of the lazily loaded data tools: the commands, the dialogs and the
 * outline gutter. `index.ts` imports this module the first time a tool is used
 * or a workbook with an outline is opened, so the initial bundle only carries
 * the menus and the saved state.
 */
import type { IDisposable } from '@univerjs/presets'
import type { ComponentType } from 'react'
import { type AdvancedFilterRequest, clearAdvancedFilter, runAdvancedFilter } from './advanced-filter/command'
import { AdvancedFilterDialog } from './advanced-filter/ui'
import { type ConsolidateRequest, consolidateRanges } from './consolidate/command'
import { ConsolidateDialog } from './consolidate/ui'
import { type DedupeRequest, removeDuplicateRows } from './dedupe/command'
import { RemoveDuplicatesDialog } from './dedupe/ui'
import { flashFillColumn } from './flash-fill/command'
import { FlashFillPreview } from './flash-fill/preview'
import {
  type Axis, autoOutlineSheet, clearOutline, type GroupRequest, groupSelection, outlineOf, setDetail, setGroupCollapsed, showOutlineLevel, ungroupSelection,
} from './outline/command'
import { OutlineGutter } from './outline/gutter'
import { groupsOf } from './outline/logic'
import type { ToolContext } from './shared/context'
import { activeTarget, type Engine, notify, ToolError } from './shared/sheet'
import type { ToolState } from './shared/state'
import type { DialogProps } from './shared/ui'
import { saveCustomLists, sortRange, type SortRequest } from './sort/command'
import { sortAsExcel } from './sort/excel-sort'
import { SortDialog } from './sort/ui'
import { addSubtotals, removeSubtotals, type SubtotalRequest } from './subtotal/command'
import { SubtotalDialog } from './subtotal/ui'
import { splitTextToColumns, type TextToColumnsRequest } from './text-to-columns/command'
import { TextToColumnsDialog } from './text-to-columns/ui'

export { sortAsExcel }

export type DialogName = 'removeDuplicates' | 'textToColumns' | 'subtotal' | 'advancedFilter' | 'consolidate' | 'sort'

const DIALOGS: Record<DialogName, { title: string; width: number; component: ComponentType<DialogProps> }> = {
  removeDuplicates: { title: 'Remove Duplicates', width: 380, component: RemoveDuplicatesDialog },
  textToColumns: { title: 'Text to Columns', width: 520, component: TextToColumnsDialog },
  subtotal: { title: 'Subtotal', width: 400, component: SubtotalDialog },
  advancedFilter: { title: 'Advanced Filter', width: 420, component: AdvancedFilterDialog },
  consolidate: { title: 'Consolidate', width: 420, component: ConsolidateDialog },
  sort: { title: 'Custom Sort', width: 620, component: SortDialog },
}

const DIALOG_ID = 'sheet-tools-dialog'
const DIALOG_COMPONENT = 'sheet-tools-dialog-body'

export class DataTools {
  private readonly context: ToolContext
  private readonly gutter: OutlineGutter
  /** Flash Fill's ghost preview and its suggestion bar. */
  readonly flashPreview: FlashFillPreview
  private readonly disposables: IDisposable[] = []
  private dialog: { name: DialogName; handle: IDisposable } | null = null

  constructor(engine: Engine, state: ToolState) {
    this.context = { engine, state }
    // Univer mounts the dialog body by component name, so the body looks up which tool is open.
    const Body = () => {
      const open = this.dialog
      if (!open) return null
      const Component = DIALOGS[open.name].component
      return <Component context={this.context} close={() => this.closeDialog()} />
    }
    this.disposables.push(engine.univerAPI.registerComponent(DIALOG_COMPONENT, Body))
    // A dialog belongs to the workbook it was opened on.
    this.disposables.push(engine.univerAPI.addEvent(engine.univerAPI.Event.WorkbookDisposed, () => this.closeDialog()))
    this.flashPreview = new FlashFillPreview(this.context)
    this.gutter = new OutlineGutter(this.context, {
      toggle: (axis, group, collapse) => void this.guard(() => setGroupCollapsed(this.context, axis, group.start, collapse, group.level)),
      showLevel: (axis, level) => void this.guard(() => showOutlineLevel(this.context, axis, level)),
    })
  }

  dispose(): void {
    this.closeDialog()
    this.flashPreview.dispose()
    this.gutter.dispose()
    this.disposables.forEach((d) => d.dispose())
    this.disposables.length = 0
  }

  /** Runs a menu or shortcut action, turning a tool's complaint into a message instead of an exception. */
  async guard<T>(action: () => Promise<T>): Promise<T | undefined> {
    try {
      return await action()
    } catch (error) {
      notify(this.context.engine, error instanceof ToolError ? error.message : `Something went wrong: ${error instanceof Error ? error.message : String(error)}`, 'error')
      return undefined
    }
  }

  // ------------------------------------------------------------- dialogs

  openDialog(name: DialogName): void {
    this.closeDialog()
    if (!activeTarget(this.context.engine)) return
    const { title, width } = DIALOGS[name]
    const handle = this.context.engine.univerAPI.openDialog({
      id: DIALOG_ID,
      title: { title },
      children: { label: DIALOG_COMPONENT },
      width,
      draggable: true,
      // No mask: the grid stays usable, so ranges can be selected while the dialog is open.
      mask: false,
      onClose: () => this.closeDialog(),
    })
    this.dialog = { name, handle }
  }

  closeDialog(): void {
    const open = this.dialog
    this.dialog = null
    open?.handle.dispose()
  }

  /** Which dialog is open, for tests. */
  openDialogName(): DialogName | null {
    return this.dialog?.name ?? null
  }

  // ------------------------------------------- programmatic entry points

  removeDuplicates = (request?: DedupeRequest) => removeDuplicateRows(this.context, request)
  textToColumns = (request: TextToColumnsRequest) => splitTextToColumns(this.context, request)
  flashFill = () => flashFillColumn(this.context)
  group = (request?: GroupRequest) => groupSelection(this.context, request)
  ungroup = (request?: GroupRequest) => ungroupSelection(this.context, request)
  autoOutline = () => autoOutlineSheet(this.context)
  clearOutline = () => clearOutline(this.context)
  collapse = (axis: Axis, at: number, level?: number) => setGroupCollapsed(this.context, axis, at, true, level)
  expand = (axis: Axis, at: number, level?: number) => setGroupCollapsed(this.context, axis, at, false, level)
  /** Data › Outline › Show Detail / Hide Detail: the group at the selection. */
  detail = (show: boolean) => setDetail(this.context, show)
  showLevel = (axis: Axis, level: number) => showOutlineLevel(this.context, axis, level)
  subtotal = (request: SubtotalRequest) => addSubtotals(this.context, request)
  removeSubtotals = (range?: string) => removeSubtotals(this.context, range)
  advancedFilter = (request?: AdvancedFilterRequest) => runAdvancedFilter(this.context, request)
  clearAdvancedFilter = () => clearAdvancedFilter(this.context)
  consolidate = (request: ConsolidateRequest) => consolidateRanges(this.context, request)
  sort = (request: SortRequest) => sortRange(this.context, request)
  setCustomLists = (lists: string[][]) => saveCustomLists(this.context, lists)

  customLists(): string[][] {
    const target = activeTarget(this.context.engine)
    return target ? this.context.state.customLists(target.unitId) : []
  }

  /** The outline of the sheet in view and its derived groups, for tests and debugging. */
  outline() {
    const target = activeTarget(this.context.engine)
    if (!target) return null
    const outline = outlineOf(this.context, target)
    return { ...outline, rowGroups: groupsOf(outline.rows.levels), columnGroups: groupsOf(outline.columns.levels) }
  }

  /** Shows Flash Fill's preview for the column of a cell the user just typed in (called while typing). */
  flashFillAutoPreview = (unitId: string, sheetId: string, row: number, column: number) => this.flashPreview.autoPreview(unitId, sheetId, row, column)
  /** Shows Flash Fill's preview for the active cell's column without writing anything. */
  flashFillPreview = () => this.flashPreview.previewActive()
  /** What the preview shows, for tests. */
  flashFillPreviewState = () => this.flashPreview.current()
  flashFillChoose = (choice: number) => this.flashPreview.choose(choice)
  flashFillDismiss = () => this.flashPreview.clear()

  /**
   * Flash Fill from the menu or the shortcut: applies the preview on show (with the pattern
   * picked in its bar), or fills the active column straight away. Reports the outcome.
   */
  async flashFillWithMessage(): Promise<void> {
    const outcome = await this.guard(() => (this.flashPreview.active ? this.flashPreview.apply().then((result) => result ?? flashFillColumn(this.context)) : flashFillColumn(this.context)))
    if (outcome) notify(this.context.engine, outcome.message, outcome.filled ? 'success' : 'warning')
  }
}

export function startDataTools(engine: Engine, state: ToolState): DataTools {
  return new DataTools(engine, state)
}
