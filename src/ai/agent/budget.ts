/**
 * Task budgets: hard caps on steps, tool calls and tokens. Reaching one pauses the
 * task and asks the user, who may raise it (by the default amount) or stop. Pure.
 */
import type { UsageTotals } from '../usage'

export interface Limits {
  /** Steps run, fix steps included. */
  maxSteps: number
  /** Tool calls of every kind across the task, planning included. */
  maxToolCalls: number
  /** Tokens processed (input, cache reads and writes, and output) across the task. */
  maxTokens: number
}

export const DEFAULT_LIMITS: Readonly<Limits> = Object.freeze({ maxSteps: 12, maxToolCalls: 60, maxTokens: 2_000_000 })

export type BudgetKind = 'steps' | 'toolCalls' | 'tokens'

export interface Used {
  steps: number
  toolCalls: number
  tokens: number
  cost: number
}

export const NO_USE: Readonly<Used> = Object.freeze({ steps: 0, toolCalls: 0, tokens: 0, cost: 0 })

export function tokensOf(usage: UsageTotals): number {
  return usage.input + usage.output + usage.cacheRead + usage.cacheWrite
}

/** Limits as given by the user: whole numbers of at least 1, the defaults for anything missing. */
export function normalizeLimits(limits: Partial<Limits> = {}): Limits {
  const pick = (value: number | undefined, fallback: number, max: number) =>
    typeof value === 'number' && Number.isFinite(value) && value >= 1 ? Math.min(max, Math.floor(value)) : fallback
  return {
    maxSteps: pick(limits.maxSteps, DEFAULT_LIMITS.maxSteps, 100),
    maxToolCalls: pick(limits.maxToolCalls, DEFAULT_LIMITS.maxToolCalls, 2000),
    maxTokens: pick(limits.maxTokens, DEFAULT_LIMITS.maxTokens, 100_000_000),
  }
}

/** The first cap that `adding` would cross, or null. */
export function exceeded(limits: Limits, used: Used, adding: { steps?: number; toolCalls?: number } = {}): BudgetKind | null {
  if (adding.steps && used.steps + adding.steps > limits.maxSteps) return 'steps'
  if (adding.toolCalls && used.toolCalls + adding.toolCalls > limits.maxToolCalls) return 'toolCalls'
  if (used.tokens >= limits.maxTokens) return 'tokens'
  return null
}

/** The limits with one cap raised by its default amount. */
export function raise(limits: Limits, kind: BudgetKind): Limits {
  switch (kind) {
    case 'steps': return { ...limits, maxSteps: limits.maxSteps + Math.max(1, Math.ceil(DEFAULT_LIMITS.maxSteps / 2)) }
    case 'toolCalls': return { ...limits, maxToolCalls: limits.maxToolCalls + Math.ceil(DEFAULT_LIMITS.maxToolCalls / 2) }
    case 'tokens': return { ...limits, maxTokens: limits.maxTokens + Math.ceil(DEFAULT_LIMITS.maxTokens / 2) }
  }
}

/** A count in short form: 950, 12k, 2M, 1.5M. */
export const compactCount = (n: number): string => (n >= 1e6 ? `${(n / 1e6).toFixed(n % 1e6 ? 1 : 0)}M` : n >= 1e3 ? `${Math.round(n / 1e3)}k` : String(n))

export const BUDGET_LABELS: Record<BudgetKind, string> = { steps: 'steps', toolCalls: 'tool calls', tokens: 'tokens' }

export function budgetMessage(kind: BudgetKind, limits: Limits, used: Used): string {
  switch (kind) {
    case 'steps': return `The task has run ${used.steps} of its ${limits.maxSteps} steps.`
    case 'toolCalls': return `The task has made ${used.toolCalls} of its ${limits.maxToolCalls} tool calls.`
    case 'tokens': return `The task has used ${compactCount(used.tokens)} of its ${compactCount(limits.maxTokens)} tokens (about $${used.cost.toFixed(2)}).`
  }
}

export function raiseLabel(kind: BudgetKind, limits: Limits): string {
  const next = raise(limits, kind)
  switch (kind) {
    case 'steps': return `Allow ${next.maxSteps} steps and continue`
    case 'toolCalls': return `Allow ${next.maxToolCalls} tool calls and continue`
    case 'tokens': return `Allow ${compactCount(next.maxTokens)} tokens and continue`
  }
}

export function formatBudget(limits: Limits, used: Used): string {
  return `Steps ${used.steps}/${limits.maxSteps} · Tool calls ${used.toolCalls}/${limits.maxToolCalls} · Tokens ${compactCount(used.tokens)}/${compactCount(limits.maxTokens)}`
}
