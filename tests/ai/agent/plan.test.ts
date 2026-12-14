import { describe, expect, it } from 'vitest'
import { DEFAULT_LIMITS, exceeded, normalizeLimits, raise } from '../../../src/ai/agent/budget'
import { stepTools, validateFixStep, validatePlan } from '../../../src/ai/agent/plan'
import { AUDIT_TOOLS_ALLOWED } from '../../../src/ai/agent/audit'
import { CONTROL_TOOLS, READ_TOOLS, schemaOf, TOOLS, toolsFor, WRITE_TOOLS } from '../../../src/ai/tools/schemas'

const step = (title: string, tools: string[] = ['write_range'], expected = 'Something exists.') => ({ title, tools, expected_result: expected })

describe('plan proposals', () => {
  it('accepts a plan and keeps only write tools on each step', () => {
    const check = validatePlan({ summary: 'Clean and chart.', steps: [step('Clean', ['create_query', 'load_query', 'read_range']), step('Chart', ['create_chart']), step('Explain', [])] }, { maxSteps: 12 })
    expect(check.ok).toBe(true)
    if (!check.ok) return
    expect(check.plan.steps.map((s) => [s.title, s.tools, s.kind])).toEqual([
      ['Clean', ['create_query', 'load_query'], 'step'],
      ['Chart', ['create_chart'], 'step'],
      ['Explain', [], 'step'],
    ])
    expect(new Set(check.plan.steps.map((s) => s.id)).size).toBe(3)
    // A step's conversation gets every read tool plus its writes, never the control tools.
    expect(stepTools(check.plan.steps[1])).toEqual([...READ_TOOLS, 'create_chart'])
  })

  it('reports every problem at once', () => {
    const check = validatePlan({
      summary: '',
      steps: [
        { title: '', tools: ['write_range'], expected_result: 'x' },
        { title: 'Bad tools', tools: ['delete_everything', 'propose_plan', 7], expected_result: '' },
        'not an object',
      ],
    }, { maxSteps: 12 })
    expect(check.ok).toBe(false)
    if (check.ok) return
    expect(check.problems).toEqual([
      'summary is empty.',
      'steps[0].title is empty.',
      'steps[1].expected_result is empty.',
      'steps[1].tools: there is no tool named delete_everything.',
      'steps[1].tools: propose_plan is not a step tool.',
      'steps[1].tools must hold tool names.',
      'steps[2] must be an object.',
    ])
  })

  it('refuses a plan longer than the step budget or with no steps', () => {
    const long = validatePlan({ summary: 'Too much.', steps: [step('A'), step('B'), step('C')] }, { maxSteps: 2 })
    expect(long).toEqual({ ok: false, problems: ['The plan has 3 steps; the task allows at most 2. Combine steps.'] })
    expect(validatePlan({ summary: 'Nothing.', steps: [] }, { maxSteps: 12 }).ok).toBe(false)
    expect(validatePlan(null, { maxSteps: 12 }).ok).toBe(false)
  })

  it('checks fix steps: an explanation and at least one write tool', () => {
    expect(validateFixStep({ explanation: '', title: 'Fix', tools: [], expected_result: 'ok' }, 's1')).toEqual({
      ok: false,
      problems: ['explanation is empty: say what went wrong.', 'A fix step needs at least one write tool.'],
    })
    const fix = validateFixStep({ explanation: 'Divides by zero.', title: 'Guard it', tools: ['write_range'], expected_result: 'No errors.', details: 'D2:D5' }, 's1')
    expect(fix).toMatchObject({ ok: true, step: { kind: 'fix', fixFor: 's1', explanation: 'Divides by zero.', tools: ['write_range'], details: 'D2:D5' } })
  })
})

describe('tool registry', () => {
  it('keeps the control tools out of the free conversation and the total within the server cap', () => {
    const names = TOOLS.map((t) => t.name)
    for (const name of CONTROL_TOOLS) {
      expect(names).not.toContain(name)
      expect(schemaOf(name)).toBeTruthy()
    }
    expect(names).toEqual(expect.arrayContaining(['create_query', 'add_query_steps', 'load_query']))
    // server/validate.mjs refuses more than 40 tools per request: the free conversation and every mode's set stay within it.
    expect(TOOLS.length).toBeLessThanOrEqual(40)
    expect(toolsFor(AUDIT_TOOLS_ALLOWED).length).toBeLessThanOrEqual(40)
    expect(toolsFor([...READ_TOOLS, ...WRITE_TOOLS, 'propose_fix_step']).length).toBeLessThanOrEqual(40)
    expect(toolsFor([...READ_TOOLS, 'propose_plan']).map((t) => t.name)).toContain('propose_plan')
  })
})

describe('budgets', () => {
  it('normalises limits and finds the cap that would be crossed', () => {
    expect(normalizeLimits({ maxSteps: 0, maxToolCalls: 5.7 })).toEqual({ ...DEFAULT_LIMITS, maxToolCalls: 5 })
    const limits = normalizeLimits({ maxSteps: 2, maxToolCalls: 4, maxTokens: 1000 })
    const used = { steps: 2, toolCalls: 3, tokens: 10, cost: 0 }
    expect(exceeded(limits, used, { steps: 1 })).toBe('steps')
    expect(exceeded(limits, used, { toolCalls: 1 })).toBeNull()
    expect(exceeded(limits, used, { toolCalls: 2 })).toBe('toolCalls')
    expect(exceeded(limits, { ...used, tokens: 1000 })).toBe('tokens')
    expect(raise(limits, 'toolCalls').maxToolCalls).toBe(4 + DEFAULT_LIMITS.maxToolCalls / 2)
  })
})
