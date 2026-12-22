/**
 * Task mode in the assistant panel: the "Run a task…" form, the plan review (edit,
 * reorder or remove steps; choose how to approve), the running checklist with each
 * step's conversation, self-check and proposal, budget meters, pauses, the final
 * report with links, Stop and Undo task.
 */
import { type ReactNode, useEffect, useId, useRef, useState, useSyncExternalStore } from 'react'
import { icon } from '../../../icons'
import type { AssistantController } from '../../runtime'
import type { Item } from '../../loop'
import { formatUsage } from '../../usage'
import { type ChipTone, Glyph, StatusChip, turnStarts, usePinToEnd } from '../../ui/controls'
import { BUDGET_LABELS, compactCount, DEFAULT_LIMITS, type Limits, raiseLabel } from '../budget'
import type { PlanStep } from '../plan'
import type { ApprovalMode, PauseChoice, StepRun, StepStatus, TaskPhase, TaskState } from '../runner'
import './task.css'

type RenderItem = (item: Item, first: boolean) => ReactNode

/** A conversation's items, each in its own block, with the Claude mark where a turn starts. */
function Items({ items, renderItem }: { items: Item[]; renderItem: RenderItem }) {
  const starts = turnStarts(items)
  return <>{items.map((item) => <div key={item.id}>{renderItem(item, starts.has(item.id))}</div>)}</>
}

export const TASK_EXAMPLES: Array<[label: string, text: string]> = [
  ['Clean, pivot, chart, summarise', 'Clean this data, pivot revenue by region and month, chart it, and write a one-paragraph summary sheet.'],
  ['Model with a check', 'Build a three-year profit model with a check row that proves profit = revenue - costs, then chart it.'],
  ['Revenue per unit', 'Add sample unit data, work out revenue per unit for each item, and chart revenue by item.'],
]

// ---------------------------------------------------------------- form

export function TaskForm({ controller, busy }: { controller: AssistantController; busy: boolean }) {
  const [text, setText] = useState('')
  const [mode, setMode] = useState<ApprovalMode>('each')
  const [limits, setLimits] = useState<Limits>({ ...DEFAULT_LIMITS })
  const ref = useRef<HTMLTextAreaElement>(null)
  useEffect(() => {
    ref.current?.focus({ preventScroll: true })
    ref.current?.closest('.ai-task-form')?.scrollIntoView({ block: 'nearest' })
  }, [])
  const start = () => {
    if (text.trim() && !busy) controller.startTask(text, { mode, limits })
  }
  const limit = (key: keyof Limits, label: string, step: number) => (
    <label>
      {label}{' '}
      <input
        type="number"
        min={1}
        step={step}
        value={limits[key]}
        onKeyDown={(e) => e.stopPropagation()}
        onChange={(e) => setLimits((l) => ({ ...l, [key]: Number(e.target.value) || l[key] }))}
      />
    </label>
  )
  return (
    <div className="ai-task-form" role="group" aria-label="Run a task">
      <div className="ai-build__title">{icon('ai-task-icon', 16)}Run a task</div>
      <div className="ai-hint">Describe a job with several steps. Claude reads the workbook and proposes a numbered plan; nothing changes until you approve it. Each step is then one change (one undo step), checked by the app before the next one starts.</div>
      <textarea
        ref={ref}
        rows={4}
        value={text}
        placeholder={TASK_EXAMPLES[0][1]}
        aria-label="Task description"
        onChange={(e) => setText(e.target.value)}
        onKeyDown={(e) => {
          e.stopPropagation()
          if (e.key === 'Enter' && (e.metaKey || e.ctrlKey)) start()
          if (e.key === 'Escape') controller.setTaskForm(false)
        }}
      />
      <div className="ai-build__examples">
        {TASK_EXAMPLES.map(([label, example]) => <button key={label} type="button" className="ai-link" onClick={() => setText(example)}>{label}</button>)}
      </div>
      <ApprovalChoice mode={mode} onChange={setMode} />
      <details className="ai-task-limits">
        <summary>Limits: {limits.maxSteps} steps, {limits.maxToolCalls} tool calls, {compactCount(limits.maxTokens)} tokens</summary>
        <div className="ai-task-limits__fields">
          {limit('maxSteps', 'Steps', 1)}
          {limit('maxToolCalls', 'Tool calls', 5)}
          {limit('maxTokens', 'Tokens', 100_000)}
        </div>
        <div className="ai-hint">Reaching a limit pauses the task and asks before going on.</div>
      </details>
      <div className="ai-proposal__buttons">
        <button type="button" onClick={() => controller.setTaskForm(false)}>Cancel</button>
        <button type="button" className="ai-primary" disabled={!text.trim() || busy} onClick={start}>Plan the task</button>
      </div>
    </div>
  )
}

function ApprovalChoice({ mode, onChange, disabled }: { mode: ApprovalMode; onChange: (mode: ApprovalMode) => void; disabled?: boolean }) {
  // The form and the plan review can be on screen together: each group needs its own radio name.
  const name = useId()
  return (
    <div className="ai-task-approval" role="radiogroup" aria-label="Approval">
      <label>
        <input type="radio" name={name} checked={mode === 'each'} disabled={disabled} onChange={() => onChange('each')} /> Approve each step
      </label>
      <label title="Each step's change is applied as soon as it is ready; you still see every step and can stop or undo the task">
        <input type="radio" name={name} checked={mode === 'plan'} disabled={disabled} onChange={() => onChange('plan')} /> Approve the whole plan
      </label>
    </div>
  )
}

// ---------------------------------------------------------------- budget

function Meter({ label, used, max }: { label: string; used: number; max: number }) {
  const share = Math.min(1, max ? used / max : 0)
  return (
    <div className={`ai-task-meter${share >= 1 ? ' ai-task-meter--full' : share >= 0.8 ? ' ai-task-meter--high' : ''}`} title={`${label}: ${used.toLocaleString()} of ${max.toLocaleString()}`}>
      <span className="ai-task-meter__label">{label}</span>
      <span className="ai-task-meter__bar"><span style={{ width: `${Math.round(share * 100)}%` }} /></span>
      <span className="ai-task-meter__value">{compactCount(used)}/{compactCount(max)}</span>
    </div>
  )
}

function Budget({ state }: { state: TaskState }) {
  return (
    <div className="ai-task-budget" role="group" aria-label="Task budget">
      <Meter label="Steps" used={state.used.steps} max={state.limits.maxSteps} />
      <Meter label="Tool calls" used={state.used.toolCalls} max={state.limits.maxToolCalls} />
      <Meter label="Tokens" used={state.used.tokens} max={state.limits.maxTokens} />
      <div className="ai-task-budget__cost">${state.used.cost < 0.01 && state.used.cost > 0 ? '<0.01' : state.used.cost.toFixed(2)} so far (estimate)</div>
    </div>
  )
}

// ---------------------------------------------------------------- plan review

function PlanReview({ controller, state }: { controller: AssistantController; state: TaskState }) {
  const task = controller.task
  const steps = state.plan?.steps ?? []
  return (
    <div className="ai-task-plan" role="group" aria-label="Proposed plan">
      <div className="ai-proposal__head">
        <span className="ai-card__title">Proposed plan · {steps.length} step{steps.length === 1 ? '' : 's'}</span>
        <StatusChip tone="wait" className="ai-proposal__status">Waiting for your approval</StatusChip>
      </div>
      {state.plan?.summary && <div className="ai-task-plan__summary">{state.plan.summary}</div>}
      <ol className="ai-task-plan__steps">
        {steps.map((step, i) => <PlanStepEditor key={step.id} step={step} first={i === 0} last={i === steps.length - 1} onChange={(patch) => task.updateStep(step.id, patch)} onMove={(by) => task.moveStep(step.id, by)} onRemove={() => task.removeStep(step.id)} />)}
      </ol>
      <ApprovalChoice mode={state.mode} onChange={(mode) => task.setMode(mode)} />
      <div className="ai-proposal__buttons">
        <button type="button" onClick={() => controller.endTask()}>Cancel task</button>
        <button type="button" className="ai-primary" disabled={!steps.length} onClick={() => void task.approve()}>Run plan</button>
      </div>
      <div className="ai-hint">{state.mode === 'each' ? 'You approve each step\'s change before it is applied.' : 'Each step\'s change is applied as soon as it is ready; Stop and Undo task stay available.'}</div>
    </div>
  )
}

function PlanStepEditor({ step, first, last, onChange, onMove, onRemove }: {
  step: PlanStep
  first: boolean
  last: boolean
  onChange: (patch: Partial<Pick<PlanStep, 'title' | 'details' | 'expected'>>) => void
  onMove: (by: -1 | 1) => void
  onRemove: () => void
}) {
  const [open, setOpen] = useState(false)
  return (
    <li className="ai-task-plan__step">
      <div className="ai-task-plan__row">
        <input className="ai-task-plan__title" aria-label="Step title" value={step.title} onKeyDown={(e) => e.stopPropagation()} onChange={(e) => onChange({ title: e.target.value })} />
        <button type="button" className="ai-iconbtn ai-task-icon" aria-label="Move up" title="Move up" disabled={first} onClick={() => onMove(-1)}><Glyph name="up" /></button>
        <button type="button" className="ai-iconbtn ai-task-icon" aria-label="Move down" title="Move down" disabled={last} onClick={() => onMove(1)}><Glyph name="down" /></button>
        <button type="button" className="ai-iconbtn ai-task-icon" aria-label={`Remove step: ${step.title}`} title="Remove this step" onClick={onRemove}><Glyph name="close" /></button>
      </div>
      <div className="ai-task-plan__expected">Expected: {step.expected}</div>
      <div className="ai-task-tools">{step.tools.length ? step.tools.map((tool) => <code key={tool}>{tool}</code>) : <span className="ai-hint">reads only</span>}</div>
      <button type="button" className="ai-proposal__more" aria-expanded={open} onClick={() => setOpen((o) => !o)}><Glyph name="chevron" />{open ? 'Hide details' : 'Details'}</button>
      {open && (
        <textarea className="ai-task-plan__details" rows={3} aria-label="Step details" value={step.details ?? ''} placeholder="Specifics for this step (optional)" onKeyDown={(e) => e.stopPropagation()} onChange={(e) => onChange({ details: e.target.value })} />
      )}
    </li>
  )
}

// ---------------------------------------------------------------- running

const STATUS_LABELS: Record<StepStatus, string> = {
  pending: 'To do', running: 'Working', checking: 'Checking', fixing: 'Finding a fix', done: 'Done', problems: 'Problems found',
  rejected: 'Rejected', skipped: 'Skipped', stopped: 'Not run', failed: 'Failed', undone: 'Undone',
}

function StepView({ run, index, current, renderItem }: { run: StepRun; index: number; current: boolean; renderItem: RenderItem }) {
  const [open, setOpen] = useState<boolean | null>(null)
  const expanded = open ?? (current || run.status === 'rejected' || run.status === 'failed')
  const items = run.session?.getState().items ?? []
  const fixItems = run.fixSession?.getState().items ?? []
  return (
    <li className={`ai-task-step ai-task-step--${run.status}${run.step.kind === 'fix' ? ' ai-task-step--fix' : ''}`} aria-label={`Step ${index + 1}: ${run.step.title}`}>
      <button type="button" className="ai-task-step__head" aria-expanded={expanded} onClick={() => setOpen(!expanded)}>
        <span className="ai-task-step__mark" aria-hidden />
        <span className="ai-task-step__title">{index + 1}. {run.step.kind === 'fix' ? 'Fix: ' : ''}{run.step.title}</span>
        <span className="sa-visually-hidden">, </span>
        <span className="ai-task-step__status">{STATUS_LABELS[run.status]}</span>
      </button>
      {run.step.explanation && <div className="ai-task-step__why">{run.step.explanation}</div>}
      {run.verification && <div className={`ai-task-check ai-task-check--${run.verification.ok ? 'ok' : 'problem'}`}>{run.verification.summary}</div>}
      {expanded && (items.length > 0 || fixItems.length > 0) && (
        <div className="ai-task-step__body">
          <Items items={items} renderItem={renderItem} />
          {fixItems.length > 0 && <div className="ai-task-step__fix"><Items items={fixItems} renderItem={renderItem} /></div>}
        </div>
      )}
    </li>
  )
}

function PauseCard({ controller, state }: { controller: AssistantController; state: TaskState }) {
  const pause = state.pause!
  const label = (choice: PauseChoice): string => {
    if (choice === 'continue') return pause.kind === 'steps' || pause.kind === 'toolCalls' || pause.kind === 'tokens' ? raiseLabel(pause.kind, state.limits) : 'Continue with the plan'
    if (choice === 'retry') return 'Try the step again'
    if (choice === 'skip') return 'Skip this step'
    return 'Stop the task'
  }
  const title = pause.kind === 'steps' || pause.kind === 'toolCalls' || pause.kind === 'tokens' ? `Paused: the ${BUDGET_LABELS[pause.kind]} limit is reached` : 'Paused'
  return (
    <div className="ai-task-pause" role="alert">
      <div className="ai-task-pause__title">{title}</div>
      <div>{pause.message}</div>
      <div className="ai-proposal__buttons">
        {pause.options.map((choice) => (
          <button key={choice} type="button" className={choice === 'stop' ? undefined : 'ai-primary'} onClick={() => controller.task.answer(choice)}>{label(choice)}</button>
        ))}
      </div>
    </div>
  )
}

function Report({ controller, state }: { controller: AssistantController; state: TaskState }) {
  const report = state.report!
  return (
    <div className="ai-task-report" role="group" aria-label="Task report">
      <div className="ai-task-report__title">{report.title}</div>
      <ol>{report.lines.map((line, i) => <li key={i}>{line.replace(/^\d+\.\s*/, '')}</li>)}</ol>
      {report.links.length > 0 && (
        <div className="ai-task-report__links">
          {report.links.map((link, i) => (
            <button key={i} type="button" className="ai-link" onClick={() => controller.reveal({ sheetId: link.sheetId, startRow: 0, endRow: 0, startColumn: 0, endColumn: 0 })}>{link.label}</button>
          ))}
        </div>
      )}
      {report.problems.length > 0 && <div className="ai-task-check ai-task-check--problem">{report.problems.join(' ')}</div>}
    </div>
  )
}

const PHASE_LABEL: Record<TaskPhase, string> = { idle: 'Idle', planning: 'Planning', review: 'Review the plan', running: 'Running', paused: 'Paused', done: 'Done', stopped: 'Stopped', failed: 'Failed' }
const PHASE_TONE: Record<TaskPhase, ChipTone> = { idle: 'quiet', planning: 'run', review: 'wait', running: 'run', paused: 'wait', done: 'ok', stopped: 'quiet', failed: 'bad' }

/** The panel's body while a task is active. */
export function TaskView({ controller, renderItem, actions = null }: { controller: AssistantController; renderItem: RenderItem; actions?: ReactNode }) {
  const task = controller.task
  const state = useSyncExternalStore(task.subscribe, task.getState)
  const listRef = useRef<HTMLDivElement>(null)
  const [undoing, setUndoing] = useState(false)
  // Keep the newest part in view, as the conversation does (a plan or a change that starts waiting always).
  usePinToEnd(listRef, [state], `${state.phase}|${state.current}|${!!state.pause}`)
  const busy = task.busy
  const canUndo = !busy && !state.undone && state.runs.some((run) => run.boundary && run.boundary.entries > 0)
  const planningItems = state.planSession?.getState().items ?? []
  return (
    <div className="ai-task" ref={listRef}>
      <div className="ai-mode">
        <span className="ai-mode__name">{icon('ai-task-icon', 16)}<strong>Task</strong></span>
        <StatusChip tone={PHASE_TONE[state.phase]}>{PHASE_LABEL[state.phase]}</StatusChip>
      </div>
      <div className="ai-msg ai-msg--user ai-task-description">{state.description}</div>
      <Budget state={state} />
      {(state.phase === 'planning' || (!state.plan && planningItems.length > 0)) && (
        <div className="ai-task-planning"><Items items={planningItems} renderItem={renderItem} /></div>
      )}
      {state.phase !== 'planning' && state.plan && planningItems.length > 0 && (
        <details className="ai-task-planning-log">
          <summary>How Claude planned it</summary>
          <div className="ai-task-planning"><Items items={planningItems} renderItem={renderItem} /></div>
        </details>
      )}
      {state.phase === 'review' && <PlanReview controller={controller} state={state} />}
      {state.runs.length > 0 && (
        <ol className="ai-task-steps" role="list" aria-label="Task steps">
          {state.runs.map((run, i) => <StepView key={run.step.id} run={run} index={i} current={i === state.current && busy} renderItem={renderItem} />)}
        </ol>
      )}
      {state.pause && <PauseCard controller={controller} state={state} />}
      {state.notice && <div className={`ai-notice ai-notice--${state.notice.tone}`}>{state.notice.text}</div>}
      {state.report && <Report controller={controller} state={state} />}
      <div className="ai-task-footer">
        {busy && <button type="button" className="ai-stop" onClick={() => controller.stopTask()}><Glyph name="stop" />Stop</button>}
        {canUndo && (
          <button type="button" disabled={undoing} title="Undo every applied step, newest first" onClick={() => {
            setUndoing(true)
            void task.undoTask().finally(() => setUndoing(false))
          }}>Undo task</button>
        )}
        {!busy && state.phase !== 'review' && <button type="button" onClick={() => controller.setTaskForm(true)}>New task…</button>}
        {!busy && <button type="button" onClick={() => controller.endTask()}>End task</button>}
        {actions}
        <span className="ai-usage" title="All of the task's conversations, priced at list rates">{formatUsage(task.usage())}</span>
      </div>
    </div>
  )
}
