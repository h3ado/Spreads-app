/**
 * The Undo History panel (lazy chunk): the active workbook's redo entries (greyed), the
 * current point and the undo entries (most recent first). Clicking an entry, or Enter on it,
 * undoes or redoes step by step up to it, as one action with a progress line; it stops at
 * the first step that fails. Only this user's own stack is listed (collaborators' changes
 * never enter it; see src/collab/replica.ts).
 */
import type { FUniver, ICommandService, IUndoRedoItem } from '@univerjs/presets'
import { useEffect, useId, useRef, useState, useSyncExternalStore } from 'react'
import { createRoot, type Root } from 'react-dom/client'
import { getCollab, onCollabChange } from '../../collab/current'
import { type Described, describeEntry, type HistoryRow, historyRows, jumpPlan, relativeTime } from './model'
import { metaOf, type UndoRecorder } from './recorder'
import './undo-history.css'

export interface PanelRow extends HistoryRow<IUndoRedoItem>, Described {
  time?: number
}

interface Progress {
  command: 'undo' | 'redo'
  done: number
  total: number
}

const UNDO = 'univer.command.undo'
const REDO = 'univer.command.redo'

export class UndoHistoryController {
  open = false
  progress: Progress | null = null
  message = ''
  private version = 0
  private readonly listeners = new Set<() => void>()
  private root: Root | null = null
  private element: HTMLElement | null = null
  private timer: ReturnType<typeof setInterval> | null = null
  private readonly off: Array<() => void>

  constructor(private readonly api: FUniver, private readonly recorder: UndoRecorder, private readonly commands: ICommandService) {
    this.off = [recorder.subscribe(() => this.changed()), onCollabChange(() => this.changed())]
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

  show(): void {
    if (!this.root) {
      this.element = document.createElement('div')
      this.element.dataset.undoHistory = ''
      document.body.appendChild(this.element)
      this.root = createRoot(this.element)
      this.root.render(<UndoHistoryPanel controller={this} />)
    }
    this.open = true
    this.message = ''
    // "2 min ago" keeps up while the panel is open.
    this.timer ??= setInterval(() => this.changed(), 30_000)
    this.changed()
  }

  close(): void {
    this.open = false
    if (this.timer) clearInterval(this.timer)
    this.timer = null
    this.changed()
  }

  toggle(): void {
    if (this.open) this.close()
    else this.show()
  }

  /** True when a collaboration session is active (only this user's changes are listed). */
  shared(): boolean {
    return !!getCollab()?.state.doc
  }

  private unitId(): string {
    return this.api.getActiveWorkbook()?.getId() ?? ''
  }

  private sheetName = (sheetId: string): string | undefined => {
    try {
      return this.api.getActiveWorkbook()?.getSheetBySheetId(sheetId)?.getSheetName()
    } catch {
      return undefined
    }
  }

  rows(): PanelRow[] {
    const unitId = this.unitId()
    if (!unitId || !this.recorder.readable) return []
    const { undo, redo } = this.recorder.stacks(unitId)
    return historyRows(undo, redo).map((row) => {
      if (!row.item) return { ...row, label: row.kind === 'current' ? 'Current state' : 'Start (before these changes)' }
      const meta = metaOf(row.item)
      const described = describeEntry({ ...meta, redoMutations: row.item.redoMutations, undoMutations: row.item.undoMutations }, this.sheetName)
      return { ...row, ...described, time: meta?.time }
    })
  }

  /**
   * Undoes or redoes step by step to `row` (one action: the panel shows progress and takes no
   * other jump meanwhile). Stops when a step fails, or when the Undo command would act on
   * something else (the cell editor is open, or another workbook has focus).
   */
  async jump(row: Pick<HistoryRow, 'steps'>): Promise<boolean> {
    const plan = jumpPlan(row)
    if (!plan || this.progress) return !plan
    const unitId = this.unitId()
    this.message = ''
    this.progress = { command: plan.command, done: 0, total: plan.count }
    this.changed()
    let ok = true
    try {
      for (let i = 0; i < plan.count; i++) {
        const { undo, redo } = this.recorder.stacks(unitId)
        const expected = plan.command === 'undo' ? undo.at(-1) : redo.at(-1)
        const top = plan.command === 'undo' ? this.recorder.topUndo() : this.recorder.topRedo()
        if (!expected || top !== expected) {
          ok = false
          this.message = i
            ? `Stopped after ${i} of ${plan.count} steps: finish editing the cell (or click the sheet) and try again.`
            : 'Finish editing the cell (or click the sheet) first, then try again.'
          break
        }
        let done = false
        try {
          done = await this.commands.executeCommand(plan.command === 'undo' ? UNDO : REDO)
        } catch {
          done = false
        }
        if (!done) {
          ok = false
          this.message = `Stopped after ${i} of ${plan.count} steps: one step could not be ${plan.command === 'undo' ? 'undone' : 'redone'}.`
          break
        }
        this.progress = { ...this.progress, done: i + 1 }
        this.changed()
      }
    } finally {
      this.progress = null
      this.changed()
    }
    return ok
  }

  dispose(): void {
    this.off.forEach((off) => off())
    if (this.timer) clearInterval(this.timer)
    const root = this.root
    this.root = null
    if (root) queueMicrotask(() => root.unmount())
    this.element?.remove()
  }
}

export function startUndoHistory(api: FUniver, recorder: UndoRecorder, commands: ICommandService): UndoHistoryController {
  return new UndoHistoryController(api, recorder, commands)
}

// --------------------------------------------------------------------------- the panel

function Option({ row, id, active, now, onPick }: { row: PanelRow; id: string; active: boolean; now: number; onPick: () => void }) {
  const detail = [row.sheet, relativeTime(row.time, now)].filter(Boolean).join(' · ')
  return (
    <div
      id={id}
      role="option"
      aria-selected={active}
      className={`uh-row uh-row--${row.kind}${active ? ' uh-row--active' : ''}`}
      data-steps={row.steps}
      onClick={onPick}
    >
      {row.kind === 'current' ? <span className="uh-marker" aria-hidden="true" /> : null}
      <span className="uh-label">{row.label}</span>
      {detail ? <span className="uh-detail">{detail}</span> : null}
    </div>
  )
}

export function UndoHistoryPanel({ controller }: { controller: UndoHistoryController }) {
  useSyncExternalStore(controller.subscribe, controller.getVersion)
  const base = useId()
  const headingId = `${base}-title`
  const listRef = useRef<HTMLDivElement>(null)
  const rows = controller.open ? controller.rows() : []
  const currentIndex = rows.findIndex((r) => r.kind === 'current')
  const [active, setActive] = useState<number | null>(null)
  const index = active !== null && active < rows.length ? active : Math.max(0, currentIndex)
  // After a jump (or any change of the stacks) the highlight returns to the current point.
  const stamp = `${rows.length}:${currentIndex}`
  const [seen, setSeen] = useState(stamp)
  if (seen !== stamp) {
    setSeen(stamp)
    setActive(null)
  }
  useEffect(() => {
    if (controller.open) listRef.current?.focus({ preventScroll: true })
  }, [controller.open])
  useEffect(() => {
    listRef.current?.querySelector(`#${CSS.escape(`${base}-row-${index}`)}`)?.scrollIntoView?.({ block: 'nearest' })
  }, [base, index])
  if (!controller.open) return null

  const busy = controller.progress
  const pick = (i: number) => {
    if (busy || !rows[i]) return
    setActive(i)
    void controller.jump(rows[i])
  }
  const onKeyDown = (event: React.KeyboardEvent) => {
    const move = (to: number) => {
      event.preventDefault()
      setActive(Math.max(0, Math.min(rows.length - 1, to)))
    }
    switch (event.key) {
      case 'ArrowDown': return move(index + 1)
      case 'ArrowUp': return move(index - 1)
      case 'Home': return move(0)
      case 'End': return move(rows.length - 1)
      case 'PageDown': return move(index + 10)
      case 'PageUp': return move(index - 10)
      case 'Enter':
      case ' ':
        event.preventDefault()
        pick(index)
        return
      case 'Escape':
        event.preventDefault()
        controller.close()
        return
    }
  }
  const now = Date.now()
  const redoRows = rows.filter((r) => r.kind === 'redo')
  const undoRows = rows.filter((r) => r.kind === 'undo' || r.kind === 'start')
  const option = (row: PanelRow) => {
    const i = rows.indexOf(row)
    return <Option key={`${row.kind}-${i}`} row={row} id={`${base}-row-${i}`} active={i === index} now={now} onPick={() => pick(i)} />
  }
  const undoCount = rows.filter((r) => r.kind === 'undo').length
  return (
    <div className="ck-panel uh-panel" role="complementary" aria-labelledby={headingId} onKeyDown={(event) => { if (event.key === 'Escape') controller.close() }}>
      <div className="ck-head">
        <h2 id={headingId} className="uh-title">Undo History</h2>
        <button type="button" className="ck-close" onClick={() => controller.close()} aria-label="Close Undo History">×</button>
      </div>
      <p className="uh-hint">
        {undoCount || redoRows.length
          ? 'Click a step (or use the arrow keys and Enter) to go back or forward to it.'
          : 'Nothing to undo yet. Your changes to this workbook will be listed here.'}
      </p>
      <div className="ck-list uh-list-wrap">
        <div
          ref={listRef}
          className="uh-list"
          role="listbox"
          aria-label="Undo and redo steps"
          aria-activedescendant={rows.length ? `${base}-row-${index}` : undefined}
          aria-busy={busy ? true : undefined}
          tabIndex={0}
          onKeyDown={onKeyDown}
        >
          {redoRows.length ? (
            <div role="group" aria-label="Redo" className="uh-group uh-group--redo">
              <div className="uh-section" aria-hidden="true">Redo</div>
              {redoRows.map(option)}
            </div>
          ) : null}
          {rows[currentIndex] ? option(rows[currentIndex]) : null}
          <div role="group" aria-label="Undo" className="uh-group uh-group--undo">
            {undoCount ? <div className="uh-section" aria-hidden="true">Undo</div> : null}
            {undoRows.map(option)}
          </div>
        </div>
      </div>
      <div className="uh-status" role="status" aria-live="polite">
        {busy ? `${busy.command === 'undo' ? 'Undoing' : 'Redoing'} ${busy.done + 1 > busy.total ? busy.total : busy.done + 1} of ${busy.total}…` : controller.message}
      </div>
      {controller.shared() ? (
        <div className="ck-foot uh-foot">Shared workbook: only your own changes are listed and undone. Other people’s edits stay as they are.</div>
      ) : null}
    </div>
  )
}
