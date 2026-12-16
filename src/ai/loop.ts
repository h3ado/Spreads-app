/**
 * The assistant's agent loop, run in the browser because its tools act on the open
 * workbook and every write needs the user's approval (a manual loop rather than the
 * SDK's tool runner, which would run tools on its own).
 *
 * One user turn: send the conversation, stream the reply, then for its tool calls run
 * the read tools at once and gather the write tools into one proposal that waits for
 * the user (unless auto-apply is on). All tool results of a turn go back together in
 * one user message, and the loop continues until Claude stops calling tools, the step
 * cap is reached, or the user presses Stop.
 *
 * Nothing in the workbook can approve a proposal: approval only arrives through
 * `decide`, which the panel resolves from the user's click.
 */
import type Anthropic from '@anthropic-ai/sdk'
import { APIError } from '@anthropic-ai/sdk/error'
import { isOfflineError } from '../app/offline'
import { ACTIONS, type ActionId, type ActionSpec } from './actions'
import { buildRequest, type Effort, type RequestMode, userMessage, type WorkbookContext } from './request'
import { CELL_STYLE_NAMES } from './tools/build'
import { describeReadCall, runReadTool, type ToolContext } from './tools/read'
import { isReadTool, isWriteTool, schemaOf, type ToolName, toolsFor } from './tools/schemas'
import { semanticProblems, validateInput } from './tools/validate'
import { applyChanges, type Change, prepareChange, previewChange, resultingValues, settle } from './tools/write'
import { ToolError } from './tools/workbook'
import { type AiTransport, ProxyError } from './transport'
import { addUsage, EMPTY_USAGE, type UsageTotals } from './usage'

export const MAX_STEPS = 25
/** Re-sends of one request whose stream broke (unparseable tool input or a dropped connection). */
const MAX_STREAM_RETRIES = 2

export type ProposalStatus = 'pending' | 'applied' | 'partial' | 'rejected' | 'stopped'

export interface Proposal {
  id: string
  changes: Change[]
  status: ProposalStatus
  /** Applied automatically because the user turned on auto-apply. */
  auto: boolean
  /** Per change id: what happened, once decided. */
  outcome: Record<string, string>
}

export interface Decision {
  approved: string[]
  note?: string
}

export type Item =
  | { kind: 'user'; id: string; text: string; action?: ActionId }
  | { kind: 'thinking'; id: string; text: string; done: boolean }
  | { kind: 'text'; id: string; text: string; done: boolean }
  | { kind: 'step'; id: string; label: string; status: 'running' | 'done' | 'error'; detail?: string }
  | { kind: 'proposal'; id: string; proposal: Proposal }
  | { kind: 'notice'; id: string; tone: 'info' | 'error' | 'refusal' | 'fallback'; text: string }

export interface SessionState {
  items: Item[]
  busy: boolean
  usage: UsageTotals
  effort: Effort
  autoApply: boolean
  /** The guided action this conversation runs, or null for a free conversation. */
  action: ActionId | null
}

export interface SendOptions {
  /** What the conversation shows for this message instead of `text` (the API still gets `text`). */
  display?: string
  /** Extra text blocks for the API message, after the text (context the app gathered). */
  attachments?: string[]
}

/** What a tool answered by the caller (task mode's propose_plan) returns. */
export interface ControlResult {
  content: string
  isError?: boolean
  /** End the conversation after this turn's results (no further request). */
  end?: boolean
}

/**
 * A mode set by the caller instead of a guided action (task mode's planning and steps,
 * src/ai/agent): its own system addition and tool set, tools answered by the caller,
 * and a cap on applied proposals.
 */
export interface SessionMode {
  title: string
  system: string
  tools: readonly ToolName[]
  afterApply?: ActionSpec['afterApply']
  control?: Partial<Record<string, (input: Record<string, unknown>) => ControlResult | Promise<ControlResult>>>
  /** Write calls after this many applied proposals are refused (a task step makes one change). */
  maxProposals?: number
}

/** Points where the caller can pause or stop the loop (task budgets) and see applied proposals (undo boundaries). */
export interface SessionHooks {
  /** Before each request; false stops the loop. May wait (a paused task). */
  beforeRequest?(): boolean | Promise<boolean>
  /** Before a turn's tool calls run; false answers them all "not run" and stops. */
  beforeTools?(uses: readonly ToolUse[]): boolean | Promise<boolean>
  /** Right before and after approved changes are applied (synchronously around the undo group). */
  beforeApply?(proposal: Proposal): void
  afterApply?(proposal: Proposal): void
}

export interface SessionOptions {
  transport: AiTransport
  /** The workbook the tools act on, looked up per call (workbooks are replaced on New/Open). */
  tools: () => ToolContext
  /** Where the user is, sent with each user message. */
  context?: () => WorkbookContext | null
  /** Resolves when the user decides on a proposal. */
  decide: (proposal: Proposal) => Promise<Decision>
  maxSteps?: number
  /** A caller-defined mode (task mode); overrides any guided action. */
  mode?: SessionMode
  hooks?: SessionHooks
}

let nextId = 0
const newId = (prefix: string) => `${prefix}-${++nextId}`

type ToolUse = Anthropic.Beta.BetaToolUseBlock
type ToolResult = Anthropic.Beta.BetaToolResultBlockParam

/**
 * The assistant turn as it goes back into the history. After a fallback mid-output,
 * the declined model's thinking and tool calls before the last fallback block are
 * left out (the fallback block itself stays in place), as the fallbacks docs require.
 */
export function echoContent(content: Anthropic.Beta.BetaContentBlock[]): Anthropic.Beta.BetaContentBlockParam[] {
  const boundary = content.map((b) => b.type).lastIndexOf('fallback')
  return content.filter((block, i) => i >= boundary || !['thinking', 'redacted_thinking', 'tool_use', 'server_tool_use'].includes(block.type)) as Anthropic.Beta.BetaContentBlockParam[]
}

function servedByFallback(message: Anthropic.Beta.BetaMessage): boolean {
  if (message.content.some((b) => b.type === 'fallback')) return true
  const iterations = (message.usage as { iterations?: Array<{ type?: string }> | null }).iterations
  return !!iterations?.some((entry) => entry.type === 'fallback_message')
}

export class AssistantSession {
  /** The conversation as sent to the API; only ever appended to. */
  readonly messages: Anthropic.Beta.BetaMessageParam[] = []
  private state: SessionState = { items: [], busy: false, usage: EMPTY_USAGE, effort: 'medium', autoApply: false, action: null }
  private listeners = new Set<() => void>()
  private abort: AbortController | null = null
  private readonly maxSteps: number
  /** Proposals applied (in whole or part) in this conversation. */
  private appliedProposals = 0
  /** A control tool asked to end the conversation after this turn. */
  private endRequested = false

  constructor(private readonly options: SessionOptions) {
    this.maxSteps = options.maxSteps ?? MAX_STEPS
  }

  // ---------------------------------------------------------------- store

  subscribe = (listener: () => void): (() => void) => {
    this.listeners.add(listener)
    return () => this.listeners.delete(listener)
  }

  getState = (): SessionState => this.state

  private set(patch: Partial<SessionState>): void {
    this.state = { ...this.state, ...patch }
    this.listeners.forEach((listener) => listener())
  }

  private add(item: Item): void {
    this.set({ items: [...this.state.items, item] })
  }

  private update(id: string, change: (item: Item) => Item): void {
    this.set({ items: this.state.items.map((item) => (item.id === id ? change(item) : item)) })
  }

  setEffort(effort: Effort): void {
    this.set({ effort })
  }

  setAutoApply(autoApply: boolean): void {
    this.set({ autoApply })
  }

  /** Forgets the conversation (New conversation, or another workbook opened). */
  reset(): void {
    this.stop()
    this.messages.length = 0
    this.set({ items: [], usage: EMPTY_USAGE, busy: false, action: null })
  }

  /**
   * Starts a guided action in a new conversation: its system addition and tool set apply
   * to every request until the conversation is reset. Later messages continue in the mode.
   */
  async startAction(action: ActionId, text: string, options: SendOptions = {}): Promise<void> {
    if (this.state.busy) return
    this.reset()
    this.set({ action })
    await this.send(text, options)
  }

  /** The request additions of the current guided action. */
  private mode(): RequestMode | null {
    const custom = this.options.mode
    if (custom) return { system: custom.system, tools: toolsFor(custom.tools) }
    const action = this.state.action ? ACTIONS[this.state.action] : null
    return action ? { system: action.prompt, tools: toolsFor(action.tools) } : null
  }

  /** The tools allowed now and the mode's name, or null when every tool is. */
  private allowed(): { tools: readonly string[]; title: string } | null {
    const custom = this.options.mode
    if (custom) return { tools: custom.tools, title: custom.title }
    const action = this.state.action ? ACTIONS[this.state.action] : null
    return action ? { tools: action.tools, title: action.title } : null
  }

  /** How many proposals were applied in this conversation. */
  get applied(): number {
    return this.appliedProposals
  }

  /** Stops the stream and the loop; a waiting proposal counts as rejected. */
  stop(): void {
    this.abort?.abort()
  }

  get busy(): boolean {
    return this.state.busy
  }

  // ---------------------------------------------------------------- loop

  async send(text: string, options: SendOptions = {}): Promise<void> {
    if (this.state.busy || !text.trim()) return
    const abort = new AbortController()
    this.abort = abort
    this.set({ busy: true })
    this.add({ kind: 'user', id: newId('user'), text: options.display ?? text, ...(this.state.action ? { action: this.state.action } : {}) })
    const message = userMessage(text, this.options.context?.() ?? null)
    if (options.attachments?.length) {
      const blocks = message.content as Anthropic.Beta.BetaContentBlockParam[]
      blocks.splice(1, 0, ...options.attachments.map((attachment) => ({ type: 'text' as const, text: attachment })))
    }
    this.messages.push(message)
    try {
      await this.run(abort.signal)
    } finally {
      if (this.abort === abort) this.abort = null
      this.set({ busy: false })
    }
  }

  private async run(signal: AbortSignal): Promise<void> {
    let retries = 0
    for (let step = 1; step <= this.maxSteps; ) {
      if (signal.aborted) return this.notice('info', 'Stopped.')
      if (this.options.hooks?.beforeRequest && !(await this.options.hooks.beforeRequest())) return
      if (signal.aborted) return this.notice('info', 'Stopped.')
      const message = await this.request(signal)
      if (message === 'retry') {
        if (++retries > MAX_STREAM_RETRIES) return this.notice('error', 'The reply could not be read (the connection dropped or a tool input was malformed). Try again.')
        continue
      }
      retries = 0
      step++
      if (!message) return

      this.set({ usage: addUsage(this.state.usage, message.usage, message.model) })
      if (servedByFallback(message) && message.stop_reason !== 'refusal') {
        this.notice('fallback', `Claude Opus 5.5 declined part of this request; the answer came from the fallback model ${message.model}.`)
      }
      // Check the stop reason before reading the content.
      if (message.stop_reason === 'refusal') {
        // A refusal's partial output is discarded, not kept in the conversation.
        const category = message.stop_details?.category
        return this.notice('refusal', `Claude declined this request${category ? ` (category: ${category.replace(/_/g, ' ')})` : ''}. Nothing was changed.`)
      }

      const content = echoContent(message.content)
      if (content.length) this.messages.push({ role: 'assistant', content })
      const uses = message.content.filter((b): b is ToolUse => b.type === 'tool_use')

      if (message.stop_reason === 'max_tokens') {
        if (uses.length) {
          // A tool input cut off at the limit can still look valid; never run it.
          this.messages.push({ role: 'user', content: uses.map((use) => this.errorResult(use.id, 'Not run: the reply hit the output limit before this tool call was complete.')) })
        }
        return this.notice('error', 'The reply was cut off at the output limit.')
      }
      if (message.stop_reason === 'pause_turn') continue
      if (!uses.length) return

      if (this.options.hooks?.beforeTools && !(await this.options.hooks.beforeTools(uses))) {
        this.messages.push({ role: 'user', content: uses.map((use) => this.errorResult(use.id, 'Not run: the task was stopped.')) })
        return
      }
      const results = await this.runTools(uses, signal)
      this.messages.push({ role: 'user', content: results })
      if (signal.aborted) return this.notice('info', 'Stopped.')
      if (this.endRequested) return
    }
    this.notice('info', `Stopped after ${this.maxSteps} steps. Send another message to let Claude continue.`)
  }

  /** One streamed request. Returns the message, 'retry' for a broken stream, or null when the turn ends with an error. */
  private async request(signal: AbortSignal): Promise<Anthropic.Beta.BetaMessage | 'retry' | null> {
    const body = buildRequest(this.messages, this.state.effort, this.mode())
    const blockItems = new Map<number, string>()
    try {
      const stream = await this.options.transport.open(body, signal)
      signal.addEventListener('abort', () => stream.abort(), { once: true })
      stream.on('streamEvent', (event) => {
        if (event.type === 'content_block_start') {
          const block = event.content_block
          if (block.type === 'text' || block.type === 'thinking') {
            const id = newId(block.type)
            blockItems.set(event.index, id)
            this.add(block.type === 'text' ? { kind: 'text', id, text: '', done: false } : { kind: 'thinking', id, text: '', done: false })
          }
        } else if (event.type === 'content_block_delta') {
          const id = blockItems.get(event.index)
          const delta = event.delta
          if (!id) return
          if (delta.type === 'text_delta' || delta.type === 'thinking_delta') {
            const piece = delta.type === 'text_delta' ? delta.text : delta.thinking
            this.update(id, (item) => ('text' in item ? { ...item, text: item.text + piece } : item))
          }
        } else if (event.type === 'content_block_stop') {
          const id = blockItems.get(event.index)
          if (id) this.update(id, (item) => ({ ...item, done: true }) as Item)
        }
      })
      // Waits for the whole stream; rejects on an error event, an abort, or a tool input the SDK cannot parse.
      return await stream.finalMessage()
    } catch (error) {
      if (signal.aborted) {
        this.notice('info', 'Stopped.')
        return null
      }
      if (error instanceof ProxyError || error instanceof APIError) {
        this.notice('error', this.explain(error))
        return null
      }
      // Offline or the server stopped (src/app/offline.ts): say so, no retry.
      if (isOfflineError(error)) {
        this.notice('error', error.message)
        return null
      }
      // The request is sent again: drop what the broken attempt showed so it does not appear twice.
      const partial = new Set(blockItems.values())
      blockItems.clear()
      this.set({ items: this.state.items.filter((item) => !partial.has(item.id)) })
      return 'retry'
    } finally {
      for (const id of blockItems.values()) this.update(id, (item) => ({ ...item, done: true }) as Item)
    }
  }

  private explain(error: ProxyError | APIError): string {
    const status = error.status
    if (status === 401) return 'Claude could not be reached: the server has no valid API credentials. See the setup steps.'
    if (status === 429) return 'Rate limited by the Claude API. Wait a moment and try again.'
    if (status === 403 && error instanceof ProxyError && error.type === 'forbidden') return 'The server refused the request (it did not come from this app).'
    if (status === 529 || error.type === 'overloaded_error') return 'Claude is overloaded right now. Try again shortly.'
    return `Claude could not answer: ${error.message}`
  }

  private notice(tone: Extract<Item, { kind: 'notice' }>['tone'], text: string): void {
    this.add({ kind: 'notice', id: newId('notice'), tone, text })
  }

  private errorResult(id: string, text: string): ToolResult {
    return { type: 'tool_result', tool_use_id: id, is_error: true, content: text }
  }

  /** Runs every tool call of one assistant turn and returns all their results, in order. */
  private async runTools(uses: ToolUse[], signal: AbortSignal): Promise<ToolResult[]> {
    const ctx = this.options.tools()
    const results = new Map<string, ToolResult>()
    const changes: Change[] = []

    const allowed = this.allowed()
    for (const use of uses) {
      const schema = schemaOf(use.name)
      if (!schema) {
        results.set(use.id, this.errorResult(use.id, `There is no tool named ${use.name}.`))
        continue
      }
      if (allowed && !allowed.tools.includes(use.name)) {
        results.set(use.id, this.errorResult(use.id, `${use.name} is not available in this mode (${allowed.title}).`))
        this.add({ kind: 'step', id: newId('step'), label: `Refused ${use.name}: not available here`, status: 'error' })
        continue
      }
      // Eager input streaming means the API did not validate this input; check it before anything runs.
      const problems = validateInput(use.input, schema)
      if (problems.length) {
        results.set(use.id, this.errorResult(use.id, JSON.stringify({ INVALID_JSON: JSON.stringify(use.input), problems: problems.slice(0, 10) })))
        this.add({ kind: 'step', id: newId('step'), label: `Invalid ${use.name} call`, status: 'error', detail: problems[0] })
        continue
      }
      // Well-formed but not sensible (a typed number in a calculation, overlapping sections…): every problem goes back at once.
      const semantic = semanticProblems(use.name, use.input as Record<string, unknown>, CELL_STYLE_NAMES)
      if (semantic.length) {
        results.set(use.id, this.errorResult(use.id, JSON.stringify({ status: 'not_proposed', problems: semantic.slice(0, 20), note: 'Nothing was proposed. Correct the call and try again.' })))
        this.add({ kind: 'step', id: newId('step'), label: `Refused ${use.name} call`, status: 'error', detail: semantic[0] })
        continue
      }
      const input = use.input as Record<string, unknown>
      const control = this.options.mode?.control?.[use.name]
      if (control) {
        try {
          const answer = await control(input)
          results.set(use.id, answer.isError ? this.errorResult(use.id, answer.content) : { type: 'tool_result', tool_use_id: use.id, content: answer.content })
          if (answer.end && !answer.isError) this.endRequested = true
        } catch (error) {
          results.set(use.id, this.errorResult(use.id, error instanceof Error ? error.message : String(error)))
        }
        continue
      }
      const cap = this.options.mode?.maxProposals
      if (isWriteTool(use.name) && cap !== undefined && this.appliedProposals >= cap) {
        results.set(use.id, this.errorResult(use.id, 'Not proposed: this step\'s change was already applied (a step makes one change). End the step with a short summary; anything else belongs in a later step.'))
        this.add({ kind: 'step', id: newId('step'), label: `Refused ${use.name}: the step's change is already applied`, status: 'error' })
        continue
      }
      if (isReadTool(use.name)) {
        const id = newId('step')
        this.add({ kind: 'step', id, label: describeReadCall(use.name, input), status: 'running' })
        try {
          const content = await runReadTool(ctx, use.name, input)
          results.set(use.id, { type: 'tool_result', tool_use_id: use.id, content })
          this.update(id, (item) => ({ ...item, status: 'done' }) as Item)
        } catch (error) {
          const text = error instanceof Error ? error.message : String(error)
          results.set(use.id, this.errorResult(use.id, text))
          this.update(id, (item) => ({ ...item, status: 'error', detail: text }) as Item)
        }
      } else if (isWriteTool(use.name)) {
        try {
          const change = prepareChange(ctx, use.id, use.name, input, changes)
          await previewChange(ctx, change)
          changes.push(change)
        } catch (error) {
          const text = error instanceof ToolError || error instanceof Error ? error.message : String(error)
          results.set(use.id, this.errorResult(use.id, `Not proposed: ${text}`))
          this.add({ kind: 'step', id: newId('step'), label: `Could not propose ${use.name}`, status: 'error', detail: text })
        }
      }
    }

    if (changes.length) {
      for (const [id, result] of await this.propose(ctx, changes, signal)) results.set(id, result)
    }
    return uses.map((use) => results.get(use.id) ?? this.errorResult(use.id, 'Not run.'))
  }

  private async propose(ctx: ToolContext, changes: Change[], signal: AbortSignal): Promise<Map<string, ToolResult>> {
    const auto = this.state.autoApply
    const proposal: Proposal = { id: newId('proposal'), changes, status: 'pending', auto, outcome: {} }
    const itemId = newId('item')
    this.add({ kind: 'proposal', id: itemId, proposal })
    const setProposal = (patch: Partial<Proposal>) => {
      Object.assign(proposal, patch)
      this.update(itemId, () => ({ kind: 'proposal', id: itemId, proposal: { ...proposal } }))
    }

    let decision: Decision | 'stopped'
    if (auto) decision = { approved: changes.map((c) => c.id) }
    else {
      const stopped = new Promise<'stopped'>((resolve) => {
        if (signal.aborted) resolve('stopped')
        signal.addEventListener('abort', () => resolve('stopped'), { once: true })
      })
      decision = await Promise.race([this.options.decide(proposal), stopped])
    }

    const results = new Map<string, ToolResult>()
    if (decision === 'stopped') {
      for (const change of changes) {
        results.set(change.id, this.errorResult(change.id, JSON.stringify({ status: 'rejected', reason: 'The user pressed Stop before deciding. Nothing was changed.' })))
      }
      setProposal({ status: 'stopped', outcome: Object.fromEntries(changes.map((c) => [c.id, 'Not applied (stopped)'])) })
      return results
    }

    const approved = new Set(decision.approved)
    const chosen = changes.filter((c) => approved.has(c.id))
    if (chosen.length) this.options.hooks?.beforeApply?.(proposal)
    const outcomes = chosen.length ? await applyChanges(ctx, chosen) : []
    if (chosen.length) this.options.hooks?.afterApply?.(proposal)
    if (chosen.length) await settle(ctx.univerAPI)
    const outcome: Record<string, string> = {}
    for (const change of changes) {
      const done = outcomes.find((o) => o.id === change.id)
      if (!done) {
        outcome[change.id] = 'Rejected'
        results.set(change.id, this.errorResult(change.id, JSON.stringify({
          status: 'rejected',
          change: change.summary,
          ...(decision.note ? { user_note: decision.note } : {}),
          note: 'The user rejected this change. Nothing was changed.',
        })))
      } else if (!done.ok) {
        outcome[change.id] = done.message
        results.set(change.id, this.errorResult(change.id, JSON.stringify({ status: 'failed', change: change.summary, message: done.message })))
      } else {
        outcome[change.id] = 'Applied'
        const values = resultingValues(ctx, change)
        results.set(change.id, {
          type: 'tool_result',
          tool_use_id: change.id,
          content: JSON.stringify({ status: 'applied', change: change.summary, message: done.message, ...(auto ? { auto_applied: true } : {}), ...(values ? { result: values } : {}) }),
        })
      }
    }
    const appliedCount = outcomes.filter((o) => o.ok).length
    if (appliedCount) this.appliedProposals++
    setProposal({ status: appliedCount === changes.length ? 'applied' : appliedCount ? 'partial' : 'rejected', outcome })
    if (appliedCount) await this.afterApply(ctx, changes.filter((c) => outcomes.some((o) => o.id === c.id && o.ok)), results)
    return results
  }

  /** The guided action's check after an applied proposal (the model check for a build); its report joins the last tool result. */
  private async afterApply(ctx: ToolContext, applied: Change[], results: Map<string, ToolResult>): Promise<void> {
    const check = this.options.mode ? this.options.mode.afterApply : this.state.action ? ACTIONS[this.state.action].afterApply : undefined
    if (!check) return
    const id = newId('step')
    this.add({ kind: 'step', id, label: 'Running the model check', status: 'running' })
    try {
      const report = await check(ctx, applied)
      if (!report) {
        this.set({ items: this.state.items.filter((item) => item.id !== id) })
        return
      }
      this.update(id, (item) => ({ ...item, label: report.label, status: report.ok ? 'done' : 'error' }) as Item)
      const last = applied[applied.length - 1]
      const result = results.get(last.id)
      if (result && typeof result.content === 'string') {
        results.set(last.id, { ...result, content: JSON.stringify({ ...JSON.parse(result.content), ...report.result }) })
      }
    } catch (error) {
      this.update(id, (item) => ({ ...item, label: 'The model check could not run', status: 'error', detail: error instanceof Error ? error.message : String(error) }) as Item)
    }
  }
}
