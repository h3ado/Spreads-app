/**
 * Flash Fill preview: before anything is written, the values Flash Fill would put in
 * the column are drawn as grey "ghost" text (ghost.ts) and a small bar beside the
 * column offers Apply (or Ctrl/Cmd+E), the other programs that also fit the examples,
 * and Dismiss. The preview disappears when the sheet changes under it.
 */
import { CommandType, type IDisposable } from '@univerjs/presets'
import { useSyncExternalStore } from 'react'
import type { ToolContext } from '../shared/context'
import { applyFlashFillPlan, describePlan, type FlashFillOutcome, type FlashFillPlan, planCells, planFlashFill } from './command'
import { setGhost } from './ghost'
import './preview.css'

export const PREVIEW_BAR_COMPONENT = 'sheet-flash-fill-bar'
/** Most rows a column may have for the preview to appear by itself while typing. */
const AUTO_PREVIEW_MAX_ROWS = 50_000

interface State {
  plan: FlashFillPlan
  choice: number
}

export class FlashFillPreview {
  private state: State | null = null
  private popup: IDisposable | null = null
  private readonly listeners = new Set<() => void>()
  private readonly disposables: IDisposable[] = []
  /** Set while the preview itself writes, so its own mutation does not dismiss it. */
  private applying = false

  constructor(private readonly context: ToolContext) {
    const api = context.engine.univerAPI
    this.disposables.push(api.registerComponent(PREVIEW_BAR_COMPONENT, () => <PreviewBar preview={this} />))
    // Any edit of the sheet under the preview makes it stale.
    this.disposables.push(api.addEvent(api.Event.CommandExecuted, ({ id, type, params }) => {
      const state = this.state
      if (!state || this.applying || type !== CommandType.MUTATION) return
      const target = params as { unitId?: string; subUnitId?: string } | undefined
      if (target?.unitId !== state.plan.unitId) return
      if (id.startsWith('sheet.mutation.') && id !== 'sheet.mutation.set-worksheet-active' && (!target.subUnitId || target.subUnitId === state.plan.subUnitId)) this.clear()
    }))
    this.disposables.push(api.addEvent(api.Event.ActiveSheetChanged, () => this.clear()))
    this.disposables.push(api.addEvent(api.Event.WorkbookDisposed, () => this.clear()))
    const onKey = (event: KeyboardEvent) => {
      if (event.key === 'Escape' && this.state) this.clear()
    }
    window.addEventListener('keydown', onKey, true)
    this.disposables.push({ dispose: () => window.removeEventListener('keydown', onKey, true) })
  }

  dispose(): void {
    this.clear()
    this.disposables.forEach((d) => d.dispose())
    this.disposables.length = 0
  }

  subscribe = (listener: () => void): (() => void) => {
    this.listeners.add(listener)
    return () => this.listeners.delete(listener)
  }

  snapshot = (): State | null => this.state

  private emit(): void {
    this.listeners.forEach((listener) => listener())
  }

  get active(): boolean {
    return this.state !== null
  }

  /** The plan on show, for tests. */
  current(): { cells: Record<number, string>; choice: number; alternatives: string[] } | null {
    const state = this.state
    if (!state) return null
    return {
      cells: Object.fromEntries(planCells(state.plan, state.choice)),
      choice: state.choice,
      alternatives: state.plan.results.map((_, i) => describePlan(state.plan, i)),
    }
  }

  /**
   * Shows a preview for the column of a cell that was just typed in, when the typed cells
   * so far are examples at the top of a block and a pattern fills the rest. Quiet otherwise.
   */
  autoPreview(unitId: string, sheetId: string, row: number, column: number): boolean {
    const workbook = this.context.engine.univerAPI.getActiveWorkbook()
    if (workbook?.getId() !== unitId || workbook.getActiveSheet().getSheetId() !== sheetId) return false
    let plan: FlashFillPlan | { message: string }
    try {
      plan = planFlashFill(this.context, { row, column })
    } catch {
      return false
    }
    if ('message' in plan) return false
    if (plan.lastRow - plan.firstRow > AUTO_PREVIEW_MAX_ROWS) return false
    // Only when the rows typed so far are the ones above the empty ones: typing in the middle
    // of a filled column is editing, not giving examples.
    const filled = plan.results[0].filled
    if (!filled.length || plan.firstRow + filled[0] <= row) return false
    this.show(plan)
    return true
  }

  /** Previews Flash Fill for the active cell's column; returns a message when there is nothing to show. */
  previewActive(): string | null {
    const plan = planFlashFill(this.context)
    if ('message' in plan) return plan.message
    this.show(plan)
    return null
  }

  show(plan: FlashFillPlan, choice = 0): void {
    this.state = { plan, choice }
    setGhost(this.context.engine.univer, { unitId: plan.unitId, sheetId: plan.subUnitId, column: plan.column, cells: planCells(plan, choice) })
    if (!this.popup) {
      const first = plan.firstRow + plan.results[choice].filled[0]
      const sheet = this.context.engine.univerAPI.getWorkbook(plan.unitId)?.getSheetBySheetId(plan.subUnitId)
      try {
        this.popup = sheet?.getRange(first, plan.column).attachPopup({ componentKey: PREVIEW_BAR_COMPONENT, direction: 'horizontal' }) ?? null
      } catch {
        this.popup = null
      }
    }
    this.emit()
  }

  choose(choice: number): void {
    if (this.state) this.show(this.state.plan, choice)
  }

  /** Writes the preview as one undo step. */
  async apply(): Promise<FlashFillOutcome | null> {
    const state = this.state
    if (!state) return null
    this.applying = true
    try {
      return await applyFlashFillPlan(this.context, state.plan, state.choice)
    } finally {
      this.applying = false
      this.clear()
    }
  }

  clear(): void {
    if (!this.state && !this.popup) return
    this.state = null
    const popup = this.popup
    this.popup = null
    // Later, not inside whatever React render or command dispatch led here.
    if (popup) setTimeout(() => popup.dispose(), 0)
    setGhost(this.context.engine.univer, null)
    this.emit()
  }

  /** Whether the preview is for this column of the sheet in view. */
  isFor(unitId: string, sheetId: string, column: number): boolean {
    const plan = this.state?.plan
    return !!plan && plan.unitId === unitId && plan.subUnitId === sheetId && plan.column === column
  }
}

function PreviewBar({ preview }: { preview: FlashFillPreview }) {
  const state = useSyncExternalStore(preview.subscribe, preview.snapshot)
  if (!state) return null
  const { plan, choice } = state
  const count = planCells(plan, choice).size
  const mac = typeof navigator !== 'undefined' && /Mac|iPhone|iPad/.test(navigator.platform)
  return (
    <div className="ffp-bar" role="group" aria-label="Flash Fill suggestion" onMouseDown={(event) => event.stopPropagation()}>
      <span className="ffp-bar__icon" aria-hidden="true">⚡</span>
      <span className="ffp-bar__text" title={describePlan(plan, choice)}>Flash Fill: {count} cell{count === 1 ? '' : 's'}</span>
      {plan.results.length > 1 && (
        <select
          className="ffp-bar__select"
          aria-label="Other patterns that fit"
          value={choice}
          onChange={(event) => preview.choose(Number(event.target.value))}
        >
          {plan.results.map((result, i) => (
            <option key={i} value={i} title={describePlan(plan, i)}>
              {i === 0 ? 'Best: ' : ''}{(result.outputs.find((text, index) => text && result.filled.includes(index)) ?? '').slice(0, 24)} — {describePlan(plan, i).slice(0, 60)}
            </option>
          ))}
        </select>
      )}
      <button type="button" className="ffp-bar__apply" title={`Fill the column (${mac ? '⌘E' : 'Ctrl+E'})`} onClick={() => void preview.apply()}>Apply</button>
      <button type="button" className="ffp-bar__close" aria-label="Dismiss the suggestion (Esc)" title="Dismiss (Esc)" onClick={() => preview.clear()}>×</button>
    </div>
  )
}
