/**
 * Task plans: what Claude proposes with propose_plan (and propose_fix_step), checked
 * in code before the user sees it. Pure: no workbook, no engine.
 */
import { isControlTool, isReadTool, isWriteTool, READ_TOOLS, type ToolName, type WriteToolName } from '../tools/schemas'

export interface PlanStep {
  id: string
  title: string
  /** Write tools the step may use; read tools are always available. */
  tools: WriteToolName[]
  expected: string
  details?: string
  /** A fix step was added after a self-check found problems in the step `fixFor`. */
  kind: 'step' | 'fix'
  fixFor?: string
  /** Fix steps: Claude's explanation of what went wrong. */
  explanation?: string
}

export interface Plan {
  summary: string
  steps: PlanStep[]
}

export type PlanCheck = { ok: true; plan: Plan } | { ok: false; problems: string[] }
export type FixCheck = { ok: true; step: PlanStep } | { ok: false; problems: string[] }

const MAX_TITLE = 120
const MAX_EXPECTED = 400
const MAX_DETAILS = 2000
const MAX_SUMMARY = 300

let seq = 0
export const newStepId = (): string => `task-step-${++seq}`

/** The tools a step's conversation gets: every read tool plus the step's writes. */
export function stepTools(step: Pick<PlanStep, 'tools'>): ToolName[] {
  return [...READ_TOOLS, ...step.tools]
}

const text = (value: unknown): string => (typeof value === 'string' ? value.trim() : '')

function checkTools(value: unknown, where: string, problems: string[]): WriteToolName[] {
  if (!Array.isArray(value)) {
    problems.push(`${where}.tools must be a list of tool names.`)
    return []
  }
  const out: WriteToolName[] = []
  for (const name of value) {
    if (typeof name !== 'string') problems.push(`${where}.tools must hold tool names.`)
    else if (isControlTool(name)) problems.push(`${where}.tools: ${name} is not a step tool.`)
    else if (isWriteTool(name)) {
      if (!out.includes(name)) out.push(name)
    } else if (!isReadTool(name)) problems.push(`${where}.tools: there is no tool named ${name}.`)
    // Read tools are always available; listing one is harmless.
  }
  return out
}

function checkStep(raw: unknown, where: string, problems: string[]): Omit<PlanStep, 'id' | 'kind'> | null {
  if (typeof raw !== 'object' || raw === null || Array.isArray(raw)) {
    problems.push(`${where} must be an object.`)
    return null
  }
  const record = raw as Record<string, unknown>
  const title = text(record.title)
  const expected = text(record.expected_result)
  const details = text(record.details)
  if (!title) problems.push(`${where}.title is empty.`)
  else if (title.length > MAX_TITLE) problems.push(`${where}.title is longer than ${MAX_TITLE} characters.`)
  if (!expected) problems.push(`${where}.expected_result is empty.`)
  else if (expected.length > MAX_EXPECTED) problems.push(`${where}.expected_result is longer than ${MAX_EXPECTED} characters.`)
  if (details.length > MAX_DETAILS) problems.push(`${where}.details is longer than ${MAX_DETAILS} characters.`)
  const tools = checkTools(record.tools, where, problems)
  return { title, expected, tools, ...(details ? { details } : {}) }
}

/** Checks a propose_plan input. Every problem is reported at once, for Claude to correct the call. */
export function validatePlan(input: unknown, limits: { maxSteps: number }): PlanCheck {
  const problems: string[] = []
  const record = (typeof input === 'object' && input !== null ? input : {}) as Record<string, unknown>
  const summary = text(record.summary)
  if (!summary) problems.push('summary is empty.')
  else if (summary.length > MAX_SUMMARY) problems.push(`summary is longer than ${MAX_SUMMARY} characters.`)
  const raw = record.steps
  if (!Array.isArray(raw) || !raw.length) {
    problems.push('steps must list at least one step.')
    return { ok: false, problems }
  }
  if (raw.length > limits.maxSteps) problems.push(`The plan has ${raw.length} steps; the task allows at most ${limits.maxSteps}. Combine steps.`)
  const steps: PlanStep[] = []
  raw.forEach((item, i) => {
    const step = checkStep(item, `steps[${i}]`, problems)
    if (step) steps.push({ ...step, id: newStepId(), kind: 'step' })
  })
  return problems.length ? { ok: false, problems } : { ok: true, plan: { summary, steps } }
}

/** Checks a propose_fix_step input; the fix belongs to the step `fixFor`. */
export function validateFixStep(input: unknown, fixFor: string): FixCheck {
  const problems: string[] = []
  const record = (typeof input === 'object' && input !== null ? input : {}) as Record<string, unknown>
  const explanation = text(record.explanation)
  if (!explanation) problems.push('explanation is empty: say what went wrong.')
  else if (explanation.length > 600) problems.push('explanation is longer than 600 characters.')
  const step = checkStep(record, 'input', problems)
  if (step && !step.tools.length) problems.push('A fix step needs at least one write tool.')
  return problems.length || !step ? { ok: false, problems } : { ok: true, step: { ...step, id: newStepId(), kind: 'fix', fixFor, explanation } }
}
