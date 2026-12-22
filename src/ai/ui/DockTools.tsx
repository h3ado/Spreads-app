/**
 * The two controls that sit in the panel's dock in every mode: "Actions" (a menu of the eight
 * guided actions and, in chat, the prompt starters) and the settings readout ("Effort: Medium ·
 * Auto-apply off"), which opens the options. One popup is open at a time; both open upward.
 */
import { type KeyboardEvent, type ReactElement, useId, useRef, useState, useSyncExternalStore } from 'react'
import { icon } from '../../icons'
import { OPEN_FORMULA_BOX_EVENT } from '../current'
import type { Effort } from '../request'
import type { AssistantController } from '../runtime'
import { Glyph, scrollerOf, Segmented, useDismiss } from './controls'

export interface PanelAction {
  id: string
  label: string
  /** The short line on the empty state's card. */
  hint: string
  /** The fuller line in the Actions menu (and the card's tooltip). */
  description: string
  icon: string
  run(controller: AssistantController): void
}

export const PANEL_ACTIONS: PanelAction[] = [
  { id: 'explain-workbook', label: 'Explain workbook', hint: 'Inputs, calculations and outputs', description: 'A walkthrough of the inputs, calculations and outputs', icon: 'ai-explain-workbook-icon', run: (c) => c.explain() },
  { id: 'explain-selection', label: 'Explain selection', hint: 'How the selected cells work', description: 'Explain the selected range', icon: 'ai-explain-selection-icon', run: (c) => c.explain(c.activeRange()) },
  { id: 'explain-number', label: 'Explain this number', hint: 'How the active cell is worked out', description: 'A plain-English walk-through of how the active cell\'s number is worked out, with links to each cell', icon: 'ai-explain-number-icon', run: (c) => c.explainNumber() },
  { id: 'audit', label: 'Audit this model', hint: 'Runs the checks and proposes fixes', description: 'Claude runs the app\'s checks over the whole model, prioritises the findings and proposes fixes for your approval', icon: 'ai-audit-model-icon', run: (c) => c.startAudit() },
  { id: 'fix-error', label: 'Fix error in cell', hint: 'A fix for the error in the active cell', description: 'Fix the error in the active cell (#N/A, #REF!, #DIV/0!, #SPILL!…)', icon: 'ai-fix-error-icon', run: (c) => void c.fixError() },
  { id: 'build', label: 'Build a model…', hint: 'Describe it; Claude plans, then builds', description: 'Describe a model; Claude plans it, then proposes the whole build', icon: 'ai-build-model-icon', run: (c) => c.setBuildForm(true) },
  { id: 'task', label: 'Run a task…', hint: 'Several steps, planned and checked', description: 'Describe a multi-step job; Claude plans it, you approve the plan, then each step runs with a self-check', icon: 'ai-task-icon', run: (c) => c.setTaskForm(true) },
  { id: 'formula', label: 'Formula from a description…', hint: 'Opens the fx box by the formula bar', description: 'Write a formula for the active cell from a description (the fx box by the formula bar)', icon: 'ai-formula-icon', run: () => window.dispatchEvent(new CustomEvent(OPEN_FORMULA_BOX_EVENT)) },
]

export const FORMULA_OFF = 'Needs the formula bar, which this layout hides.'

/** The formula action needs the fx box by the formula bar, which the phone layout does not show. */
export function actionOff(action: PanelAction): boolean {
  if (action.id !== 'formula' || typeof document === 'undefined') return false
  return document.documentElement.dataset.layout === 'phone' || !document.querySelector('.ai-fx__button')
}

/** Prompt starters fill the message box; the user edits and sends. `prompt: null` asks the controller to prefill (it knows the selection). */
export const PROMPT_STARTERS: Array<{ label: string; prompt: string | null }> = [
  { label: 'Analyse this data', prompt: null },
  { label: 'Explain this formula', prompt: 'Explain the formula in the selected cell: what it calculates, step by step, and anything that looks wrong.' },
  { label: 'Find errors in this sheet', prompt: 'Check this sheet for errors: formula errors, broken references, inconsistent formulas in a row or column, and hard-coded numbers where a formula is expected. List what you find; do not change anything yet.' },
  { label: 'Build a chart of the selection', prompt: 'Build a suitable chart of the selected data.' },
  { label: 'Summarise this table', prompt: 'Summarise the table around the selection: what it contains, totals and notable patterns.' },
  { label: 'Clean this data', prompt: 'Look at the selected data and propose clean-up: trim spaces, fix inconsistent capitalisation and number formats, and flag duplicates or blanks.' },
]

const EFFORT: Record<Effort, string> = { low: 'Low', medium: 'Medium', high: 'High' }
const EFFORT_OPTIONS: Array<[Effort, string]> = [['low', 'Low'], ['medium', 'Medium'], ['high', 'High']]

export function DockTools({ controller, busy, onPrompt }: { controller: AssistantController; busy: boolean; onPrompt?: (text: string) => void }): ReactElement {
  const session = controller.session
  const state = useSyncExternalStore(session.subscribe, session.getState)
  const [open, setOpen] = useState<'menu' | 'opts' | null>(null)
  const [maxHeight, setMaxHeight] = useState(320)
  const wrap = useRef<HTMLSpanElement>(null)
  const actionsButton = useRef<HTMLButtonElement>(null)
  const optionsButton = useRef<HTMLButtonElement>(null)
  const menu = useRef<HTMLDivElement>(null)
  const hintId = useId()
  useDismiss(open !== null, wrap, () => (open === 'menu' ? actionsButton.current : optionsButton.current), () => setOpen(null))

  const rows = () => [...(menu.current?.querySelectorAll<HTMLButtonElement>('[role=menuitem]') ?? [])]
  const show = (which: 'menu' | 'opts', focus: 'first' | 'last' | null = null) => {
    const button = which === 'menu' ? actionsButton.current : optionsButton.current
    const box = scrollerOf(button)
    if (button && box) {
      // Popups hang above the dock: leave room for the sidebar's sticky header.
      const anchor = (button.offsetParent as HTMLElement | null) ?? button
      setMaxHeight(Math.max(160, Math.round(anchor.getBoundingClientRect().top - box.getBoundingClientRect().top - 56)))
    }
    setOpen(which)
    if (focus) {
      // The rows exist after this render.
      requestAnimationFrame(() => {
        const items = rows()
        items[focus === 'first' ? 0 : items.length - 1]?.focus()
      })
    }
  }
  const unavailable = (action: PanelAction) => actionOff(action) || (action.id !== 'formula' && busy)
  const choose = (run: () => void) => {
    setOpen(null)
    actionsButton.current?.focus()
    // After focus returned: an action that focuses something itself (a form, the message box) wins.
    run()
  }

  const buttonKeys = (e: KeyboardEvent) => {
    if (e.key !== 'ArrowDown' && e.key !== 'ArrowUp') return
    e.preventDefault()
    e.stopPropagation()
    show('menu', e.key === 'ArrowDown' ? 'first' : 'last')
  }
  const menuKeys = (e: KeyboardEvent) => {
    const items = rows()
    const at = items.indexOf(document.activeElement as HTMLButtonElement)
    let next: number | null = null
    if (e.key === 'ArrowDown') next = (at + 1) % items.length
    else if (e.key === 'ArrowUp') next = (at - 1 + items.length) % items.length
    else if (e.key === 'Home') next = 0
    else if (e.key === 'End') next = items.length - 1
    else if (e.key === 'Tab') {
      setOpen(null)
      return
    } else if (e.key.length === 1 && /\S/.test(e.key) && !e.metaKey && !e.ctrlKey && !e.altKey) {
      const letter = e.key.toLowerCase()
      const order = [...items.slice(at + 1), ...items.slice(0, at + 1)]
      const hit = order.find((item) => item.textContent?.trim().toLowerCase().startsWith(letter))
      if (hit) next = items.indexOf(hit)
      else return
    } else {
      // Enter and Space press the focused row; keep them (and everything else) from the grid.
      e.stopPropagation()
      return
    }
    e.preventDefault()
    e.stopPropagation()
    items[next]?.focus()
  }

  return (
    <span className="ai-tools" ref={wrap}>
      <button
        ref={actionsButton}
        type="button"
        className="ai-tool"
        aria-haspopup="menu"
        aria-expanded={open === 'menu'}
        title="Guided actions and prompt starters"
        onKeyDown={buttonKeys}
        onClick={() => (open === 'menu' ? setOpen(null) : show('menu', 'first'))}
      >
        {icon('ai-actions-icon', 16)}Actions<Glyph name="chevron" />
      </button>
      <button
        ref={optionsButton}
        type="button"
        className="ai-tool ai-tool--opts"
        aria-expanded={open === 'opts'}
        title="Effort and Auto-apply"
        onClick={() => (open === 'opts' ? setOpen(null) : show('opts'))}
      >
        <span><span className="ai-tool__part">Effort: {EFFORT[state.effort]} ·</span> <span className={`ai-tool__part${state.autoApply ? ' ai-tool__on' : ''}`}>{state.autoApply ? 'Auto-apply on' : 'Auto-apply off'}</span></span>
      </button>

      {open === 'menu' && (
        <div ref={menu} className="ai-pop ai-menu" role="menu" aria-label="Actions" style={{ maxHeight }} onKeyDown={menuKeys}>
          <div className="ai-section-title ai-pop__title" aria-hidden="true">Start an action</div>
          {PANEL_ACTIONS.map((action) => (
            <button
              key={action.id}
              type="button"
              role="menuitem"
              tabIndex={-1}
              className="ai-menu__item"
              aria-disabled={unavailable(action) || undefined}
              onClick={() => !unavailable(action) && choose(() => action.run(controller))}
            >
              <span className="ai-menu__icon" aria-hidden="true">{icon(action.icon, 16)}</span>
              <span className="ai-menu__label">{action.label}</span>{' '}
              <span className="ai-menu__hint">{actionOff(action) ? FORMULA_OFF : action.description}</span>
            </button>
          ))}
          {onPrompt && (
            <>
              <div className="ai-pop__rule" role="separator" />
              <div className="ai-section-title ai-pop__title" aria-hidden="true">Prompt starters</div>
              <div className="ai-hint ai-pop__note" aria-hidden="true">Fills the message box. You press Send.</div>
              {PROMPT_STARTERS.map((starter) => (
                <button
                  key={starter.label}
                  type="button"
                  role="menuitem"
                  tabIndex={-1}
                  className="ai-menu__item ai-menu__item--plain"
                  aria-disabled={state.busy || undefined}
                  onClick={() => !state.busy && choose(() => (starter.prompt === null ? controller.analyseRange() : onPrompt(starter.prompt)))}
                >
                  {starter.label}
                </button>
              ))}
            </>
          )}
        </div>
      )}

      {open === 'opts' && (
        <div className="ai-pop ai-options" role="group" aria-label="Assistant options" style={{ maxHeight }}>
          <div className="ai-opt">
            <span className="ai-opt__label" aria-hidden="true">Effort</span>
            <Segmented label="Effort" value={state.effort} options={EFFORT_OPTIONS} onChange={(effort) => session.setEffort(effort)} />
          </div>
          <p className="ai-hint">How much Claude thinks before answering. Also used by tasks and audits.</p>
          <label className="ai-opt">
            <span className="ai-opt__label">Auto-apply</span>
            <span className="ai-opt__state" aria-hidden="true">{state.autoApply ? 'On' : 'Off'}</span>
            <input type="checkbox" role="switch" className="ai-switch" checked={state.autoApply} aria-describedby={hintId} onKeyDown={(e) => e.key !== 'Escape' && e.stopPropagation()} onChange={(e) => session.setAutoApply(e.target.checked)} />
          </label>
          <p className="ai-hint" id={hintId}>Apply changes proposed in chat without asking. Off by default; lasts for this session only. Tasks use their own approval setting; audit fixes always ask.</p>
          <div className="ai-pop__rule" />
          <div className="ai-section-title">This conversation</div>
          <p className="ai-hint">Kept in memory only: it is not saved in the file and is cleared when you open or start another workbook. Usage is input, output and cache-read tokens at list prices, an estimate.</p>
        </div>
      )}
    </span>
  )
}
