/**
 * Task mode ("Run a task…"): the user describes a multi-step job; Claude proposes a
 * numbered plan (propose_plan) that the user reviews, edits and approves; then each
 * step runs as its own short conversation on the normal agent loop (src/ai/loop.ts)
 * with only the read tools and the step's own write tools. A step's writes are one
 * proposal, applied as one undo step: approved by the user per step (default), or
 * applied as they come when the user approved the whole plan.
 *
 * After each step the app checks the workbook itself (verify.ts) and passes a short
 * summary to the next conversation; new errors, failing spreadsheet tests or check
 * cells showing FALSE make Claude explain and propose a fix step (propose_fix_step),
 * which is added to the plan and counts against the budget. Budgets (budget.ts) pause
 * the task and ask; Stop leaves the finished steps applied; Undo task reverts the
 * steps newest first when the undo history still allows it (undo.ts).
 *
 * Nothing here can approve a proposal: approval comes from the panel (decide) or from
 * the user's own choice of "approve the whole plan".
 */
import type Anthropic from '@anthropic-ai/sdk'
import { AssistantSession, type Decision, type Item, type Proposal, type SessionMode } from '../loop'
import { TASK_FIX_PROMPT, TASK_PLAN_PROMPT, TASK_STEP_PROMPT } from '../prompts/task'
import type { Effort, WorkbookContext } from '../request'
import type { ToolContext } from '../tools/read'
import { READ_TOOLS } from '../tools/schemas'
import type { Change } from '../tools/write'
import type { AiTransport } from '../transport'
import { EMPTY_USAGE, type UsageTotals } from '../usage'
import { promptJson, promptText } from '../prompt-safe'
import { type BudgetKind, budgetMessage, exceeded, type Limits, normalizeLimits, NO_USE, raise, tokensOf, type Used } from './budget'
import { type Plan, type PlanStep, stepTools, validateFixStep, validatePlan } from './plan'
import { nameUndoEntry } from '../../history/undo/recorder'
import { beginBoundary, type Boundary, checkUndo, endBoundary, type UndoStep, undoSteps } from './undo'
import { type Snapshot, snapshot, type Verification, verificationForPrompt, verify } from './verify'

export type ApprovalMode = 'each' | 'plan'
export type TaskPhase = 'idle' | 'planning' | 'review' | 'running' | 'paused' | 'done' | 'stopped' | 'failed'
export type StepStatus = 'pending' | 'running' | 'checking' | 'fixing' | 'done' | 'problems' | 'rejected' | 'skipped' | 'stopped' | 'failed' | 'undone'
export type PauseChoice = 'continue' | 'retry' | 'skip' | 'stop'

/** Fix steps in a row for one step before the task pauses and asks. */
export const MAX_FIX_ATTEMPTS = 2
const MAX_SUMMARY_CHARS = 600

export interface StepRun {
  step: PlanStep
  status: StepStatus
  /** The step's conversation (null until it starts). */
  session: AssistantSession | null
  /** The conversation that proposed a fix after this step's self-check, if any. */
  fixSession: AssistantSession | null
  verification: Verification | null
  boundary: Boundary | null
  /** Claude's closing lines for the step. */
  summary: string
  /** The changes the step applied. */
  applied: Change[]
}

export interface PauseInfo {
  kind: BudgetKind | 'rejected' | 'failed' | 'fixes'
  message: string
  options: PauseChoice[]
}

export interface ReportLink {
  label: string
  sheetId: string
}

export interface TaskReport {
  title: string
  lines: string[]
  links: ReportLink[]
  problems: string[]
}

export interface TaskState {
  phase: TaskPhase
  description: string
  mode: ApprovalMode
  limits: Limits
  used: Used
  planSession: AssistantSession | null
  plan: Plan | null
  runs: StepRun[]
  /** Index in `runs` of the step running now, or -1. */
  current: number
  pause: PauseInfo | null
  /** A message about the last action (undo refused, plan missing…). */
  notice: { tone: 'info' | 'error'; text: string } | null
  report: TaskReport | null
  /** The task's steps were undone with Undo task. */
  undone: boolean
}

export interface TaskRunnerOptions {
  transport: AiTransport
  tools: () => ToolContext
  context?: () => WorkbookContext | null
  /** Resolves when the user decides on a proposal (approve-each-step mode). */
  decide: (proposal: Proposal) => Promise<Decision>
  effort?: () => Effort
}

const IDLE: TaskState = {
  phase: 'idle', description: '', mode: 'each', limits: normalizeLimits(), used: NO_USE, planSession: null, plan: null, runs: [], current: -1,
  pause: null, notice: null, report: null, undone: false,
}

type ToolUse = Anthropic.Beta.BetaToolUseBlock

/** The proposals of a conversation, in order. */
export function proposalsOf(session: AssistantSession): Proposal[] {
  return session.getState().items.flatMap((item) => (item.kind === 'proposal' ? [item.proposal] : []))
}

/** Claude's last finished text in a conversation. */
function lastText(items: readonly Item[]): string {
  for (let i = items.length - 1; i >= 0; i--) {
    const item = items[i]
    if (item.kind === 'text' && item.text.trim()) return item.text.trim()
  }
  return ''
}

const clip = (text: string, max = MAX_SUMMARY_CHARS) => (text.length > max ? `${text.slice(0, max)}…` : text)

export class TaskRunner {
  private state: TaskState = IDLE
  private listeners = new Set<() => void>()
  /** Usage of finished conversations; the running one is added live. */
  private settled: UsageTotals = EMPTY_USAGE
  private live: AssistantSession | null = null
  private unsubscribeLive: (() => void) | null = null
  private resume: ((choice: PauseChoice) => void) | null = null
  private stopRequested = false
  private startSnapshot: Snapshot | null = null
  private startCharts: Array<{ sheetId: string; title: string; type: string }> = []
  /** Bumped by reset(): a run that belongs to an older task stops touching the state. */
  private generation = 0

  constructor(private readonly options: TaskRunnerOptions) {}

  // ---------------------------------------------------------------- store

  subscribe = (listener: () => void): (() => void) => {
    this.listeners.add(listener)
    return () => this.listeners.delete(listener)
  }

  getState = (): TaskState => this.state

  private set(patch: Partial<TaskState>): void {
    this.state = { ...this.state, ...patch }
    this.listeners.forEach((listener) => listener())
  }

  private updateRun(index: number, patch: Partial<StepRun>): void {
    this.set({ runs: this.state.runs.map((run, i) => (i === index ? { ...run, ...patch } : run)) })
  }

  get active(): boolean {
    return this.state.phase !== 'idle'
  }

  /** Whether Claude is working or waiting (planning, running, paused). */
  get busy(): boolean {
    return this.state.phase === 'planning' || this.state.phase === 'running' || this.state.phase === 'paused'
  }

  private ctx(): ToolContext {
    return this.options.tools()
  }

  // ---------------------------------------------------------------- usage and budgets

  private usedNow(): Used {
    const usage = this.live ? this.sumUsage(this.settled, this.live.getState().usage) : this.settled
    return { ...this.state.used, tokens: tokensOf(usage), cost: usage.cost }
  }

  /** Token usage of all the task's conversations so far (the running one included). */
  usage(): UsageTotals {
    return this.live ? this.sumUsage(this.settled, this.live.getState().usage) : this.settled
  }

  private sumUsage(a: UsageTotals, b: UsageTotals): UsageTotals {
    return { input: a.input + b.input, output: a.output + b.output, cacheRead: a.cacheRead + b.cacheRead, cacheWrite: a.cacheWrite + b.cacheWrite, cost: a.cost + b.cost }
  }

  /** Pauses the task and waits for the user's choice. */
  private pauseFor(info: PauseInfo): Promise<PauseChoice> {
    if (this.stopRequested) return Promise.resolve('stop')
    const previous = this.state.phase
    this.set({ phase: 'paused', pause: info })
    return new Promise<PauseChoice>((resolve) => {
      this.resume = (choice) => {
        this.resume = null
        this.set({ phase: choice === 'stop' ? previous : 'running', pause: null })
        resolve(choice)
      }
    })
  }

  /** The user's answer to a pause (the panel's buttons). */
  answer(choice: PauseChoice): void {
    const pause = this.state.pause
    if (!pause || !this.resume) return
    if (choice === 'continue' && (pause.kind === 'steps' || pause.kind === 'toolCalls' || pause.kind === 'tokens')) {
      this.set({ limits: raise(this.state.limits, pause.kind) })
    }
    if (choice === 'stop') this.stopRequested = true
    this.resume(choice)
  }

  /** Waits while a cap is reached; false when the user stopped. */
  private async within(adding: { steps?: number; toolCalls?: number }): Promise<boolean> {
    for (;;) {
      if (this.stopRequested) return false
      this.set({ used: this.usedNow() })
      const kind = exceeded(this.state.limits, this.state.used, adding)
      if (!kind) return true
      const choice = await this.pauseFor({ kind, message: `${budgetMessage(kind, this.state.limits, this.state.used)} Raise the limit to go on, or stop here (finished steps stay applied).`, options: ['continue', 'stop'] })
      if (choice !== 'continue') return false
    }
  }

  // ---------------------------------------------------------------- conversations

  private session(mode: SessionMode, record?: { index: number }): AssistantSession {
    const session = new AssistantSession({
      transport: this.options.transport,
      tools: this.options.tools,
      context: this.options.context,
      decide: this.options.decide,
      mode,
      hooks: {
        beforeRequest: () => this.within({}),
        beforeTools: async (uses: readonly ToolUse[]) => {
          if (!(await this.within({ toolCalls: uses.length }))) return false
          this.set({ used: { ...this.usedNow(), toolCalls: this.state.used.toolCalls + uses.length } })
          return true
        },
        beforeApply: () => {
          if (record) this.applyStart = beginBoundary(this.ctx())
        },
        afterApply: () => {
          if (record && this.applyStart) {
            const boundary = endBoundary(this.ctx(), this.applyStart)
            this.updateRun(record.index, { boundary })
            // The Undo History panel lists the step by its title (src/history/undo).
            const step = this.state.runs[record.index]?.step
            if (boundary.entries > 0 && step) nameUndoEntry(boundary.after, `AI task step ${record.index + 1}: ${step.title}`)
            this.applyStart = null
          }
        },
      },
    })
    session.setEffort(this.options.effort?.() ?? 'medium')
    session.setAutoApply(this.state.mode === 'plan')
    this.watch(session)
    return session
  }

  private applyStart: ReturnType<typeof beginBoundary> | null = null

  private watch(session: AssistantSession): void {
    this.unsubscribeLive?.()
    this.live = session
    // Usage and items change while it runs: re-render and keep the budget line live.
    this.unsubscribeLive = session.subscribe(() => this.set({ used: this.usedNow() }))
  }

  private finish(session: AssistantSession): void {
    if (this.live !== session) return
    this.unsubscribeLive?.()
    this.unsubscribeLive = null
    this.live = null
    this.settled = this.sumUsage(this.settled, session.getState().usage)
    this.set({ used: this.usedNow() })
  }

  // ---------------------------------------------------------------- planning

  /** Starts a new task: Claude reads what it needs and proposes a plan. */
  async plan(description: string, options: { limits?: Partial<Limits>; mode?: ApprovalMode } = {}): Promise<void> {
    const text = description.trim()
    if (!text || this.busy) return
    this.reset()
    const generation = this.generation
    this.set({ ...IDLE, phase: 'planning', description: text, limits: normalizeLimits(options.limits), mode: options.mode ?? 'each' })
    try {
      this.startSnapshot = await snapshot(this.ctx())
      this.startCharts = this.ctx().features?.charts().map((c) => ({ sheetId: c.sheetId, title: c.title, type: c.type })) ?? []
    } catch {
      this.startSnapshot = null
    }
    const proposed: { plan: Plan | null } = { plan: null }
    const session = this.session({
      title: 'Task planning',
      system: TASK_PLAN_PROMPT,
      tools: [...READ_TOOLS, 'propose_plan'],
      control: {
        propose_plan: (input) => {
          const check = validatePlan(input, { maxSteps: this.state.limits.maxSteps })
          if (!check.ok) return { isError: true, content: JSON.stringify({ status: 'invalid_plan', problems: check.problems.slice(0, 20), note: 'Nothing was shown to the user. Correct the plan and call propose_plan again.' }) }
          proposed.plan = check.plan
          return { content: JSON.stringify({ status: 'shown_to_user', note: 'The user is reviewing the plan. Stop here; the steps run after approval.' }), end: true }
        },
      },
    })
    this.set({ planSession: session })
    await session.send(this.planMessage(text), { display: text })
    this.finish(session)
    if (generation !== this.generation) return
    if (proposed.plan) this.set({ phase: 'review', plan: proposed.plan })
    else if (this.stopRequested) this.set({ phase: 'stopped', notice: { tone: 'info', text: 'Stopped before a plan was proposed. Nothing was changed.' } })
    else this.set({ phase: 'failed', notice: { tone: 'error', text: 'Claude did not propose a plan. Nothing was changed; try describing the task again.' } })
  }

  private planMessage(description: string): string {
    const { maxSteps, maxToolCalls } = this.state.limits
    return `Plan this task for the open workbook:\n<task>\n${description}\n</task>\nBudget: at most ${maxSteps} steps (fix steps included) and ${maxToolCalls} tool calls for the whole task. Read what you need, then call propose_plan.`
  }

  // ---------------------------------------------------------------- reviewing the plan

  private editPlan(change: (steps: PlanStep[]) => PlanStep[]): void {
    if (this.state.phase !== 'review' || !this.state.plan) return
    this.set({ plan: { ...this.state.plan, steps: change(this.state.plan.steps) } })
  }

  updateStep(id: string, patch: Partial<Pick<PlanStep, 'title' | 'details' | 'expected'>>): void {
    this.editPlan((steps) => steps.map((step) => (step.id === id ? { ...step, ...patch } : step)))
  }

  removeStep(id: string): void {
    this.editPlan((steps) => steps.filter((step) => step.id !== id))
  }

  moveStep(id: string, by: -1 | 1): void {
    this.editPlan((steps) => {
      const at = steps.findIndex((s) => s.id === id)
      const to = at + by
      if (at < 0 || to < 0 || to >= steps.length) return steps
      const next = [...steps]
      ;[next[at], next[to]] = [next[to], next[at]]
      return next
    })
  }

  setMode(mode: ApprovalMode): void {
    if (this.state.phase === 'review' || this.state.phase === 'planning') this.set({ mode })
  }

  setLimits(limits: Partial<Limits>): void {
    this.set({ limits: normalizeLimits({ ...this.state.limits, ...limits }) })
  }

  // ---------------------------------------------------------------- running

  /** Runs the approved plan (the user's click on "Run"). */
  async approve(): Promise<void> {
    const plan = this.state.plan
    if (this.state.phase !== 'review' || !plan) return
    const steps = plan.steps.filter((s) => s.title.trim())
    if (!steps.length) {
      this.set({ notice: { tone: 'error', text: 'The plan has no steps left.' } })
      return
    }
    const generation = this.generation
    this.set({
      phase: 'running',
      notice: null,
      runs: steps.map((step) => ({ step, status: 'pending', session: null, fixSession: null, verification: null, boundary: null, summary: '', applied: [] })),
    })
    for (let i = 0; i < this.state.runs.length; i++) {
      if (generation !== this.generation) return
      if (this.stopRequested) break
      if (this.state.runs[i].status !== 'pending') continue
      const outcome = await this.runStep(i)
      if (generation !== this.generation) return
      if (outcome === 'stop') break
    }
    const stopped = this.stopRequested
    this.set({
      phase: stopped ? 'stopped' : 'done',
      current: -1,
      runs: this.state.runs.map((run) => (run.status === 'pending' || run.status === 'running' ? { ...run, status: stopped ? 'stopped' : 'skipped' } : run)),
    })
    this.set({ report: this.report() })
  }

  private async runStep(index: number): Promise<'next' | 'stop'> {
    if (!(await this.within({ steps: 1 }))) return 'stop'
    this.set({ used: { ...this.state.used, steps: this.state.used.steps + 1 }, current: index })
    const ctx = this.ctx()
    const before = await snapshot(ctx)
    const run = this.state.runs[index]
    const session = this.session({ title: `Step ${index + 1}`, system: TASK_STEP_PROMPT, tools: stepTools(run.step), maxProposals: 1 }, { index })
    this.updateRun(index, { status: 'running', session, summary: '', applied: [], boundary: null, verification: null })
    await session.send(this.stepMessage(index), { display: `${run.step.kind === 'fix' ? 'Fix' : 'Step'} ${index + 1}: ${run.step.title}` })
    this.finish(session)

    const items = session.getState().items
    const proposals = proposalsOf(session)
    const applied = proposals.flatMap((p) => p.changes.filter((c) => p.outcome[c.id] === 'Applied'))
    const rejected = !applied.length && proposals.some((p) => p.status === 'rejected')
    // A step that should write but proposed nothing did not do its job either (Claude gave up, or a call was refused).
    const silent = !applied.length && !proposals.length && run.step.tools.length > 0
    const failed = !applied.length && (silent || items.some((item) => item.kind === 'notice' && (item.tone === 'error' || item.tone === 'refusal')))
    this.updateRun(index, { summary: clip(lastText(items)), applied })

    if (this.stopRequested && !applied.length) {
      this.updateRun(index, { status: 'stopped' })
      return 'stop'
    }
    if (rejected || failed) {
      this.updateRun(index, { status: rejected ? 'rejected' : 'failed' })
      const choice = await this.pauseFor({
        kind: rejected ? 'rejected' : 'failed',
        message: rejected
          ? `You rejected step ${index + 1}'s change. Try the step again (add a note to the proposal to say what to change), skip it, or stop the task.`
          : silent
            ? `Step ${index + 1} ended without proposing its change (see the step's conversation). Try it again, skip it, or stop the task.`
            : `Step ${index + 1} did not finish (see the error in the step). Try it again, skip it, or stop the task.`,
        options: ['retry', 'skip', 'stop'],
      })
      if (choice === 'retry') return this.runStep(index)
      if (choice === 'skip') {
        this.updateRun(index, { status: 'skipped' })
        return 'next'
      }
      return 'stop'
    }

    this.updateRun(index, { status: 'checking' })
    let verification: Verification
    try {
      verification = await verify(ctx, before, applied)
    } catch (error) {
      this.updateRun(index, { status: 'done' })
      this.set({ notice: { tone: 'error', text: `The self-check after step ${index + 1} could not run: ${error instanceof Error ? error.message : String(error)}` } })
      return this.stopRequested ? 'stop' : 'next'
    }
    this.updateRun(index, { verification, status: verification.ok ? 'done' : 'problems' })
    if (this.stopRequested) return 'stop'
    if (verification.ok) return 'next'
    return this.proposeFix(index)
  }

  /** How many fix steps in a row already follow the original step of `index`. */
  private fixDepth(index: number): number {
    let depth = 0
    for (let run = this.state.runs[index]; run?.step.kind === 'fix'; run = this.state.runs[this.state.runs.findIndex((r) => r.step.id === run!.step.fixFor)]) depth++
    return depth
  }

  private async proposeFix(index: number): Promise<'next' | 'stop'> {
    if (this.fixDepth(index) >= MAX_FIX_ATTEMPTS) {
      const choice = await this.pauseFor({
        kind: 'fixes',
        message: `Problems remain after ${MAX_FIX_ATTEMPTS} fix steps. Continue with the rest of the plan anyway, or stop here (the applied steps stay; Undo task reverts them).`,
        options: ['continue', 'stop'],
      })
      return choice === 'continue' ? 'next' : 'stop'
    }
    const run = this.state.runs[index]
    const found: { step: PlanStep | null } = { step: null }
    const session = this.session({
      title: 'Fix after self-check',
      system: TASK_FIX_PROMPT,
      tools: [...READ_TOOLS, 'propose_fix_step'],
      control: {
        propose_fix_step: (input) => {
          const check = validateFixStep(input, run.step.id)
          if (!check.ok) return { isError: true, content: JSON.stringify({ status: 'invalid_fix_step', problems: check.problems, note: 'Correct the call and try again.' }) }
          found.step = check.step
          return { content: JSON.stringify({ status: 'added_to_plan', note: 'The fix step runs next. Stop here.' }), end: true }
        },
      },
    })
    this.updateRun(index, { fixSession: session, status: 'fixing' })
    await session.send(this.fixMessage(index), { display: `Self-check after step ${index + 1} found problems` })
    this.finish(session)
    this.updateRun(index, { status: 'problems' })
    if (this.stopRequested) return 'stop'
    const fix = found.step
    if (!fix) {
      const choice = await this.pauseFor({ kind: 'failed', message: `Claude did not propose a fix for the problems after step ${index + 1}. Continue with the rest of the plan anyway, or stop here.`, options: ['continue', 'stop'] })
      return choice === 'continue' ? 'next' : 'stop'
    }
    const runs = [...this.state.runs]
    runs.splice(index + 1, 0, { step: fix, status: 'pending', session: null, fixSession: null, verification: null, boundary: null, summary: '', applied: [] })
    this.set({ runs, plan: this.state.plan ? { ...this.state.plan, steps: runs.map((r) => r.step) } : null })
    return 'next'
  }

  // ---------------------------------------------------------------- messages

  private planOverview(current: number): string {
    return this.state.runs.map((run, i) => {
      const mark = i === current ? 'now' : run.status === 'pending' ? 'to do' : run.status
      return `${i + 1}. [${mark}] ${run.step.kind === 'fix' ? 'Fix: ' : ''}${run.step.title} — expected: ${run.step.expected}`
    }).join('\n')
  }

  private previousSteps(index: number): Array<Record<string, unknown>> {
    const out: Array<Record<string, unknown>> = []
    for (let i = Math.max(0, index - 4); i < index; i++) {
      const run = this.state.runs[i]
      out.push({
        number: i + 1,
        title: run.step.title,
        status: run.status,
        ...(run.summary ? { summary: run.summary } : {}),
        ...(run.verification ? { self_check: i === index - 1 ? verificationForPrompt(run.verification) : run.verification.summary } : {}),
      })
    }
    return out
  }

  private stepMessage(index: number): string {
    const run = this.state.runs[index]
    const step = run.step
    const info = {
      number: index + 1,
      of: this.state.runs.length,
      kind: step.kind,
      title: step.title,
      expected_result: step.expected,
      ...(step.details ? { details: step.details } : {}),
      ...(step.explanation ? { problem: step.explanation } : {}),
      write_tools: step.tools,
    }
    const previous = this.previousSteps(index)
    return [
      `Task:\n<task>\n${this.state.description}\n</task>`,
      `<plan>\n${this.planOverview(index)}\n</plan>`,
      `<task_step>\n${promptJson(info)}\n</task_step>`,
      ...(previous.length ? [`<previous_steps>\n${promptJson(previous)}\n</previous_steps>`] : []),
      `Do step ${index + 1} now${step.tools.length ? '' : ' (it only reads: answer in text)'}.`,
    ].join('\n\n')
  }

  private fixMessage(index: number): string {
    const run = this.state.runs[index]
    return [
      `Task:\n<task>\n${this.state.description}\n</task>`,
      `<plan>\n${this.planOverview(index)}\n</plan>`,
      `<self_check step="${index + 1}" title="${promptText(run.step.title).replace(/"/g, "'")}">\n${promptJson(run.verification ? verificationForPrompt(run.verification) : {})}\n</self_check>`,
      `<step_changes>\n${promptJson(run.applied.map((c) => c.summary))}\n</step_changes>`,
      `The self-check after step ${index + 1} found problems. Find the cause, explain it in one or two sentences, and call propose_fix_step.`,
    ].join('\n\n')
  }

  // ---------------------------------------------------------------- stop, undo, report

  /** Stops whatever runs; finished steps stay applied, a waiting proposal is not applied. */
  stop(): void {
    if (!this.busy) return
    this.stopRequested = true
    this.live?.stop()
    if (this.resume) this.resume('stop')
  }

  /** Undoes every applied step, newest first, when the undo history still allows it. */
  async undoTask(): Promise<boolean> {
    if (this.busy || this.state.undone) return false
    const ctx = this.ctx()
    const steps: Array<UndoStep & { index: number }> = this.state.runs.flatMap((run, index) => (run.boundary
      ? [{ index, boundary: run.boundary, label: `step ${index + 1} (${run.step.title})` }]
      : []))
    const check = checkUndo(ctx, steps)
    if (!check.ok) {
      this.set({ notice: { tone: 'error', text: check.reason } })
      return false
    }
    const { undone, error } = await undoSteps(ctx, steps)
    const live = steps.filter((s) => s.boundary.entries > 0)
    const undoneIndexes = new Set(live.slice(live.length - undone).map((s) => s.index))
    this.set({
      runs: this.state.runs.map((run, i) => (undoneIndexes.has(i) ? { ...run, status: 'undone' } : run)),
      undone: !error,
      notice: error ? { tone: 'error', text: error } : { tone: 'info', text: `Undid ${undone} step${undone === 1 ? '' : 's'}, newest first. The workbook is as it was before the task.` },
      report: null,
    })
    return !error
  }

  /** What the task did, with links to the sheets it made (and those holding its charts). */
  private report(): TaskReport {
    const ctx = this.ctx()
    const workbook = ctx.univerAPI.getActiveWorkbook()
    const runs = this.state.runs
    const done = runs.filter((r) => (r.status === 'done' || r.status === 'problems') && (r.applied.length || !r.step.tools.length)).length
    const lines = runs.map((run, i) => {
      const status = { done: 'done', problems: 'done, with problems', rejected: 'rejected', skipped: 'skipped', stopped: 'not run (stopped)', failed: 'failed', undone: 'undone', pending: 'not run', running: 'stopped', checking: 'stopped', fixing: 'stopped' }[run.status]
      const what = run.applied.length ? `: ${run.applied.map((c) => c.summary).join('; ')}` : ''
      return `${i + 1}. ${run.step.kind === 'fix' ? 'Fix: ' : ''}${run.step.title} — ${status}${what}`
    })
    const links: ReportLink[] = []
    const startIds = new Set(this.startSnapshot?.sheets.map((s) => s.id) ?? [])
    for (const sheet of workbook?.getSheets() ?? []) {
      if (this.startSnapshot && !startIds.has(sheet.getSheetId())) links.push({ label: `Sheet: ${sheet.getSheetName()}`, sheetId: sheet.getSheetId() })
    }
    const charts = ctx.features?.charts() ?? []
    for (const chart of charts.slice(this.startCharts.length)) {
      const name = workbook?.getSheetBySheetId(chart.sheetId)?.getSheetName() ?? ''
      links.push({ label: `Chart: ${chart.title || chart.type} (on ${name})`, sheetId: chart.sheetId })
    }
    const problems = runs.flatMap((run, i) => (run.verification && !run.verification.ok && !runs.slice(i + 1).some((r) => r.step.fixFor === run.step.id && r.verification?.ok) ? [`After step ${i + 1}: ${run.verification.summary}`] : []))
    const stopped = this.state.phase === 'stopped'
    return {
      title: stopped ? `Stopped after ${done} of ${runs.length} steps` : `Done: ${done} of ${runs.length} steps applied`,
      lines,
      links,
      problems,
    }
  }

  /** Forgets the task (New conversation, another workbook). A running task is stopped first. */
  reset(): void {
    this.stop()
    this.generation++
    this.unsubscribeLive?.()
    this.unsubscribeLive = null
    this.live = null
    this.settled = EMPTY_USAGE
    this.stopRequested = false
    this.resume = null
    this.applyStart = null
    this.startSnapshot = null
    this.startCharts = []
    this.set({ ...IDLE })
  }
}
