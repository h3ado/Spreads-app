/**
 * "Audit this model": an AI task over the whole workbook. Claude calls the app's
 * read-only checks (src/ai/review/audit-tools.ts: model check, error checking, the
 * formula linter, spreadsheet tests, hard-coded and unused inputs), groups and
 * prioritises the findings, explains them with cell references (links in the panel),
 * proposes fixes as normal proposals, and ends with report_audit.
 *
 * Every fix is a proposal the user approves (never auto-applied here) and is applied
 * as one undo step, named in the Undo History panel with `nameUndoEntry`. The task
 * runner's budgets apply (budget.ts): fixes count as steps, plus tool calls and tokens;
 * reaching one pauses the audit and asks. The final report's counts come from the
 * checks themselves, not from Claude; it can be exported to a notebook page.
 */
import type Anthropic from '@anthropic-ai/sdk'
import { AssistantSession, type Decision, type Item, type Proposal } from '../loop'
import { AUDIT_PROMPT } from '../prompts/audit'
import type { Effort, WorkbookContext } from '../request'
import { AUDIT_TOOL_SOURCES, AUDIT_TOOLS, type AuditFinding, type AuditSeverity, type AuditSource, severityCounts } from '../review/audit-tools'
import { conversationRefs, rememberRefs } from '../review/links'
import type { ToolContext } from '../tools/read'
import { READ_TOOLS, type ToolName } from '../tools/schemas'
import type { AiTransport } from '../transport'
import { activeWorkbook } from '../tools/workbook'
import { EMPTY_USAGE, type UsageTotals } from '../usage'
import { nameUndoEntry } from '../../history/undo/recorder'
import { type Block, newBlock, newNotebook, type Notebook } from '../../notebook/model'
import { type BudgetKind, BUDGET_LABELS, exceeded, type Limits, normalizeLimits, NO_USE, raise, tokensOf, type Used } from './budget'
import { beginBoundary, type Boundary, endBoundary } from './undo'

export type AuditPhase = 'idle' | 'running' | 'paused' | 'done' | 'stopped' | 'failed'

export const AUDIT_CHECK_TOOLS = ['audit_error_checks', 'audit_inputs', 'audit_lint', 'audit_model_check', 'audit_tests'] as const
/** Write tools a fix may use. */
export const AUDIT_FIX_TOOLS = ['fix_formula', 'write_range'] as const
export const AUDIT_TOOLS_ALLOWED: readonly ToolName[] = [...READ_TOOLS, ...AUDIT_FIX_TOOLS, ...AUDIT_CHECK_TOOLS, 'report_audit']

export const SOURCE_LABELS: Record<AuditSource, string> = {
  model_check: 'Model check',
  error_checks: 'Error checking',
  lint: 'Formula lint',
  tests: 'Spreadsheet tests',
  inputs: 'Inputs',
}

const MAX_REPORT_FINDINGS = 30
const MAX_CELLS = 10

export interface ReportFinding {
  severity: AuditSeverity
  title: string
  cells: string[]
  explanation: string
  fix?: string
}

export interface AuditReport {
  summary: string
  findings: ReportFinding[]
  /** Claude's grouped findings by severity. */
  grouped: Record<AuditSeverity, number>
  /** What the checks found, by severity (from the app's own results, not Claude's). */
  checks: Record<AuditSeverity, number>
  /** Per check: how many findings. */
  bySource: Array<{ source: AuditSource; total: number }>
  /** Fixes applied (one undo step each). */
  fixes: string[]
  /** Claude ended without calling report_audit: the report is the checks' own. */
  fallback: boolean
}

export interface AuditFix {
  summary: string
  boundary: Boundary
}

export interface AuditPause {
  kind: BudgetKind
  message: string
}

export interface AuditState {
  phase: AuditPhase
  session: AssistantSession | null
  limits: Limits
  used: Used
  /** Findings per check run, in the order the checks ran. */
  checks: Array<{ source: AuditSource; findings: AuditFinding[] }>
  fixes: AuditFix[]
  pause: AuditPause | null
  report: AuditReport | null
  notice: { tone: 'info' | 'error'; text: string } | null
}

export interface AuditRunnerOptions {
  transport: AiTransport
  tools: () => ToolContext
  context?: () => WorkbookContext | null
  decide: (proposal: Proposal) => Promise<Decision>
  effort?: () => Effort
}

const IDLE: AuditState = { phase: 'idle', session: null, limits: normalizeLimits(), used: NO_USE, checks: [], fixes: [], pause: null, report: null, notice: null }

const clip = (value: unknown, max: number): string => {
  const text = typeof value === 'string' ? value.replace(/[\u0000-\u0008\u000b-\u001f\u007f]/g, '').trim() : ''
  return text.length > max ? `${text.slice(0, max)}…` : text
}

/** report_audit's input, checked and capped. Pure. */
export function readReport(input: Record<string, unknown>): { ok: true; summary: string; findings: ReportFinding[] } | { ok: false; problems: string[] } {
  const problems: string[] = []
  const summary = clip(input.summary, 1_000)
  if (!summary) problems.push('summary is empty.')
  if (!Array.isArray(input.findings)) problems.push('findings must be a list.')
  const findings: ReportFinding[] = []
  for (const [i, raw] of (Array.isArray(input.findings) ? input.findings : []).slice(0, MAX_REPORT_FINDINGS).entries()) {
    const item = raw as Record<string, unknown>
    const severity = item?.severity
    if (severity !== 'high' && severity !== 'medium' && severity !== 'low') {
      problems.push(`findings[${i}].severity must be high, medium or low.`)
      continue
    }
    const title = clip(item.title, 200)
    if (!title) {
      problems.push(`findings[${i}].title is empty.`)
      continue
    }
    const cells = (Array.isArray(item.cells) ? item.cells : []).map((c) => clip(c, 80)).filter(Boolean).slice(0, MAX_CELLS)
    const fix = clip(item.fix, 300)
    findings.push({ severity, title, cells, explanation: clip(item.explanation, 600), ...(fix ? { fix } : {}) })
  }
  return problems.length ? { ok: false, problems } : { ok: true, summary, findings }
}

const ORDER: Record<AuditSeverity, number> = { high: 0, medium: 1, low: 2 }

/** The report as a notebook page: a text block of counts, then per finding a text block and a range block for its first cell. Pure. */
export function auditNotebook(report: AuditReport, title = 'Model audit'): Notebook {
  const blocks: Block[] = []
  const count = (c: Record<AuditSeverity, number>) => `${c.high} high, ${c.medium} medium, ${c.low} low`
  const lines = [
    `## ${title}`,
    '',
    report.summary,
    '',
    `- Findings: ${count(report.grouped)}`,
    `- Raw results from the checks: ${count(report.checks)}`,
    ...(report.fixes.length ? [`- Fixes applied: ${report.fixes.length}`] : []),
  ]
  blocks.push(newBlock('text', { text: lines.join('\n') } as Partial<Block>))
  let ranges = 0
  for (const finding of [...report.findings].sort((a, b) => ORDER[a.severity] - ORDER[b.severity])) {
    const text = [
      `**${finding.severity[0].toUpperCase()}${finding.severity.slice(1)}: ${finding.title}**`,
      '',
      finding.explanation,
      ...(finding.cells.length ? ['', `Cells: ${finding.cells.join(', ')}`] : []),
      ...(finding.fix ? ['', `Fix: ${finding.fix}`] : []),
    ].join('\n')
    blocks.push(newBlock('text', { text } as Partial<Block>))
    if (finding.cells[0] && ranges < 10) {
      ranges++
      blocks.push(newBlock('range', { ref: finding.cells[0], title: finding.title, maxRows: 10 } as Partial<Block>))
    }
  }
  return newNotebook(title, blocks)
}

export class AuditRunner {
  private state: AuditState = IDLE
  private listeners = new Set<() => void>()
  private resume: ((go: boolean) => void) | null = null
  private stopRequested = false
  private applyStart: ReturnType<typeof beginBoundary> | null = null
  private reported: { summary: string; findings: ReportFinding[] } | null = null
  private generation = 0

  constructor(private readonly options: AuditRunnerOptions) {}

  subscribe = (listener: () => void): (() => void) => {
    this.listeners.add(listener)
    return () => this.listeners.delete(listener)
  }

  getState = (): AuditState => this.state

  private set(patch: Partial<AuditState>): void {
    this.state = { ...this.state, ...patch }
    this.listeners.forEach((listener) => listener())
  }

  get active(): boolean {
    return this.state.phase !== 'idle'
  }

  get busy(): boolean {
    return this.state.phase === 'running' || this.state.phase === 'paused'
  }

  usage(): UsageTotals {
    return this.state.session?.getState().usage ?? EMPTY_USAGE
  }

  private usedNow(): Used {
    const usage = this.usage()
    return { ...this.state.used, tokens: tokensOf(usage), cost: usage.cost }
  }

  /** The user's answer to a budget pause: raise the limit and go on, or stop. */
  answer(go: boolean): void {
    const pause = this.state.pause
    if (!pause || !this.resume) return
    if (go) this.set({ limits: raise(this.state.limits, pause.kind) })
    else this.stopRequested = true
    const resume = this.resume
    this.resume = null
    this.set({ phase: 'running', pause: null })
    resume(go)
  }

  private async within(adding: { steps?: number; toolCalls?: number }): Promise<boolean> {
    for (;;) {
      if (this.stopRequested) return false
      this.set({ used: this.usedNow() })
      const kind = exceeded(this.state.limits, this.state.used, adding)
      if (!kind) return true
      const what = kind === 'steps' ? `The audit has proposed ${this.state.used.steps} of its ${this.state.limits.maxSteps} fixes.` : `The audit has reached its ${BUDGET_LABELS[kind]} limit.`
      this.set({ phase: 'paused', pause: { kind, message: `${what} Raise the limit to go on, or stop here (applied fixes stay).` } })
      const go = await new Promise<boolean>((resolve) => {
        this.resume = resolve
      })
      if (!go) return false
    }
  }

  /** Starts the audit of the open workbook. */
  async start(options: { limits?: Partial<Limits> } = {}): Promise<void> {
    if (this.busy) return
    this.reset()
    const generation = this.generation
    const ctx = this.options.tools()
    const unitId = activeWorkbook(ctx.univerAPI).getId()
    conversationRefs.clear()
    conversationRefs.unitId = unitId
    const session = new AssistantSession({
      transport: this.options.transport,
      tools: this.options.tools,
      context: this.options.context,
      decide: this.options.decide,
      mode: {
        title: 'Model audit',
        system: AUDIT_PROMPT,
        tools: AUDIT_TOOLS_ALLOWED,
        control: {
          ...Object.fromEntries(AUDIT_CHECK_TOOLS.map((name) => [name, async () => this.runCheck(name)])),
          report_audit: (input) => {
            const read = readReport(input)
            if (!read.ok) return { isError: true, content: JSON.stringify({ status: 'invalid_report', problems: read.problems.slice(0, 20), note: 'Nothing was shown. Correct the report and call report_audit again.' }) }
            this.reported = { summary: read.summary, findings: read.findings }
            return { content: JSON.stringify({ status: 'shown_to_user', note: 'The report is shown. Stop here.' }), end: true }
          },
        },
      },
      hooks: {
        beforeRequest: () => this.within({}),
        beforeTools: async (uses: readonly Anthropic.Beta.BetaToolUseBlock[]) => {
          const fixes = uses.some((use) => (AUDIT_FIX_TOOLS as readonly string[]).includes(use.name)) ? 1 : 0
          if (!(await this.within({ toolCalls: uses.length, steps: fixes }))) return false
          const used = this.usedNow()
          this.set({ used: { ...used, toolCalls: this.state.used.toolCalls + uses.length, steps: this.state.used.steps + fixes } })
          return true
        },
        beforeApply: () => {
          this.applyStart = beginBoundary(this.options.tools())
        },
        afterApply: (proposal) => {
          if (!this.applyStart) return
          const boundary = endBoundary(this.options.tools(), this.applyStart)
          this.applyStart = null
          if (!boundary.entries) return
          const n = this.state.fixes.length + 1
          const summary = proposal.changes[0]?.summary ?? 'fix'
          // The Undo History panel lists the fix by this name (src/history/undo).
          nameUndoEntry(boundary.after, `AI audit fix ${n}: ${summary.length > 80 ? `${summary.slice(0, 80)}…` : summary}`)
          this.set({ fixes: [...this.state.fixes, { summary, boundary }] })
        },
      },
    })
    session.setEffort(this.options.effort?.() ?? 'medium')
    // Never auto-apply: every fix waits for the user.
    session.setAutoApply(false)
    const unsubscribe = session.subscribe(() => this.set({ used: this.usedNow() }))
    this.set({ ...IDLE, phase: 'running', session, limits: normalizeLimits(options.limits) })
    try {
      await session.send('Audit this workbook as a financial model: run the audit checks, group and prioritise what they find, explain the top issues with cell references, propose fixes for the high-priority ones (one per turn), then call report_audit.', { display: 'Audit this model' })
    } finally {
      unsubscribe()
    }
    if (generation !== this.generation) return
    this.finish(session)
  }

  private async runCheck(name: string): Promise<{ content: string; isError?: boolean }> {
    const run = AUDIT_TOOLS[name]
    const source = AUDIT_TOOL_SOURCES[name]
    if (!run || !source) return { isError: true, content: `There is no check named ${name}.` }
    const ctx = this.options.tools()
    const output = await run(ctx)
    const unitId = activeWorkbook(ctx.univerAPI).getId()
    rememberRefs(unitId, null, output.findings.map((f) => ({ sheetName: f.sheetName, target: f.target })))
    this.set({ checks: [...this.state.checks.filter((c) => c.source !== source), { source, findings: output.findings }] })
    return { content: JSON.stringify(output.result) }
  }

  private finish(session: AssistantSession): void {
    const items = session.getState().items
    const failed = items.some((item: Item) => item.kind === 'notice' && (item.tone === 'error' || item.tone === 'refusal'))
    const all = this.state.checks.flatMap((c) => c.findings)
    const fixes = this.state.fixes.map((f) => f.summary)
    const reported = this.reported
    const fallback = !reported
    const findings = reported?.findings ?? this.fallbackFindings()
    const grouped = { high: 0, medium: 0, low: 0 }
    for (const f of findings) grouped[f.severity]++
    const report: AuditReport | null = this.state.checks.length || reported ? {
      summary: reported?.summary ?? 'Claude ended without a report; these are the checks\' own results.',
      findings,
      grouped,
      checks: severityCounts(all),
      bySource: this.state.checks.map((c) => ({ source: c.source, total: c.findings.length })),
      fixes,
      fallback,
    } : null
    const phase: AuditPhase = this.stopRequested ? 'stopped' : failed && !reported ? 'failed' : 'done'
    this.set({
      phase,
      report,
      pause: null,
      used: this.usedNow(),
      notice: phase === 'stopped' ? { tone: 'info', text: `Stopped. ${fixes.length ? `${fixes.length} applied fix${fixes.length === 1 ? '' : 'es'} stay${fixes.length === 1 ? 's' : ''} (each one undo step).` : 'Nothing was changed.'}` }
        : fallback && report ? { tone: 'info', text: 'Claude did not send a final report; the counts below are the checks\' own.' } : null,
    })
  }

  /** Without Claude's report: one finding per rule from the checks, most severe first. */
  private fallbackFindings(): ReportFinding[] {
    const byRule = new Map<string, ReportFinding>()
    for (const finding of this.state.checks.flatMap((c) => c.findings)) {
      const id = `${finding.source}|${finding.rule}`
      const entry = byRule.get(id) ?? { severity: finding.severity, title: finding.label, cells: [], explanation: finding.reason }
      if (entry.cells.length < MAX_CELLS) entry.cells.push(finding.cell)
      byRule.set(id, entry)
    }
    return [...byRule.values()].sort((a, b) => ORDER[a.severity] - ORDER[b.severity]).slice(0, MAX_REPORT_FINDINGS)
  }

  /** Stops the audit; applied fixes stay, a waiting proposal is not applied. */
  stop(): void {
    if (!this.busy) return
    this.stopRequested = true
    this.state.session?.stop()
    if (this.resume) {
      const resume = this.resume
      this.resume = null
      resume(false)
    }
  }

  /** Forgets the audit (End audit, New conversation, another workbook). */
  reset(): void {
    this.stop()
    this.generation++
    this.stopRequested = false
    this.resume = null
    this.applyStart = null
    this.reported = null
    this.set({ ...IDLE })
  }
}
