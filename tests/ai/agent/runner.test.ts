/**
 * TaskRunner behaviour with recorded replies: step tool constraints, one proposal and
 * one undo step per step, Undo task order and its refusals, self-check feeding into a
 * required fix step, budget pauses, and Stop mid-task.
 */
import { IUndoRedoService, type Injector } from '@univerjs/presets'
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest'
import type { AiRequestBody } from '../../../src/ai/request'
import type { HeadlessEngine } from '../../parity/engine'
import { type Reply, text, tools } from '../fake-transport'
import { cell, harness, taskEngine } from './helpers'

let engine: HeadlessEngine
beforeEach(() => {
  engine = taskEngine()
})
afterEach(() => engine.dispose())

type Phase = 'plan' | 'step' | 'fix'
type Block = { type: string; text?: string; content?: unknown; is_error?: boolean; tool_use_id?: string }

/** Replies chosen by phase, step title and turn (assistant turns so far in that conversation). */
function routed(route: (phase: Phase, title: string, turn: number, body: AiRequestBody) => Reply) {
  return (body: AiRequestBody): Reply => {
    const system = JSON.stringify(body.system)
    const phase: Phase = system.includes('Task mode: planning') ? 'plan' : system.includes('Task mode: fix') ? 'fix' : 'step'
    const first = (body.messages[0].content as Block[]).map((b) => b.text ?? '').join('\n')
    const info = /<task_step>\s*([\s\S]*?)\s*<\/task_step>/.exec(first)
    const title = info ? String(JSON.parse(info[1]).title) : ''
    const turn = body.messages.filter((m) => m.role === 'assistant').length
    return route(phase, title, turn, body)
  }
}

const planOf = (...steps: Array<[title: string, tools: string[]]>): Reply => tools(['plan', 'propose_plan', {
  summary: 'A test plan.',
  steps: steps.map(([title, names]) => ({ title, tools: names, expected_result: `${title} done.` })),
}])

let seq = 0
const write = (range: string, values: unknown[][]): [string, string, unknown] => [`w${++seq}`, 'write_range', { range, values }]

const lastResults = (body: AiRequestBody) => (body.messages.at(-1)!.content as Block[]).filter((b) => b.type === 'tool_result')

async function until<T>(get: () => T | null | undefined | false, ms = 5000): Promise<T> {
  const start = Date.now()
  for (;;) {
    const value = get()
    if (value) return value
    if (Date.now() - start > ms) throw new Error('Timed out waiting.')
    await new Promise((resolve) => setTimeout(resolve, 5))
  }
}

const undoService = () => (engine.univerAPI as unknown as { _injector: Injector })._injector.get(IUndoRedoService)
const undos = () => undoService().getUndoRedoStatus('ai-task-book').undos

describe('step tool constraints', () => {
  it('a step only gets the read tools and its own writes; anything else is refused, and so is a second change', async () => {
    const { runner, bodies, proposals } = harness(engine, {
      replies: [routed((phase, _title, turn) => {
        if (phase === 'plan') return planOf(['Fill A1', ['write_range']])
        if (turn === 0) return tools(['c1', 'create_chart', { chart_type: 'column', source_range: 'A1:A2' }], write('Sheet1!A1', [[5]]))
        if (turn === 1) return tools(write('Sheet1!B1', [[6]]))
        return text('Done.')
      })],
    })
    await runner.plan('Fill a cell.')
    await runner.approve()
    const stepBodies = bodies.filter((b) => JSON.stringify(b.system).includes('Task mode: one step'))
    const offered = (stepBodies[0].tools ?? []).map((t) => (t as { name: string }).name)
    expect(offered).toContain('write_range')
    expect(offered).toContain('read_range')
    expect(offered).not.toContain('create_chart')
    expect(offered).not.toContain('propose_plan')
    // The chart call was refused; the write went into the step's one proposal.
    const first = lastResults(stepBodies[1])
    expect(first.find((r) => r.tool_use_id === 'c1')).toMatchObject({ is_error: true, content: expect.stringContaining('create_chart is not available in this mode (Step 1)') })
    expect(proposals).toHaveLength(1)
    expect(cell(engine, 'Sheet1', 'A1')).toBe(5)
    // A second change in the same step is refused, not proposed.
    expect(JSON.stringify(lastResults(stepBodies[2]))).toContain('already applied')
    expect(cell(engine, 'Sheet1', 'B1')).toBeNull()
    expect(runner.getState().runs[0].status).toBe('done')
  })

  it('planning offers no write tools, and an invalid plan goes back to Claude', async () => {
    const { runner, bodies } = harness(engine, {
      replies: [routed((phase, _title, turn) => {
        if (phase === 'plan' && turn === 0) return tools(['bad', 'propose_plan', { summary: 'x', steps: [{ title: 'Write', tools: ['format_disk'], expected_result: 'y' }] }])
        if (phase === 'plan') return planOf(['Write', ['write_range']])
        return text('Done.')
      })],
    })
    await runner.plan('Something.')
    expect(runner.getState().phase).toBe('review')
    expect((bodies[0].tools ?? []).map((t) => (t as { name: string }).name).filter((n) => ['write_range', 'build_sheet', 'create_query'].includes(n))).toEqual([])
    expect(JSON.stringify(lastResults(bodies[1]))).toContain('there is no tool named format_disk')
  })
})

describe('undo boundaries', () => {
  const twoSteps = () => routed((phase, title, turn) => {
    if (phase === 'plan') return planOf(['First', ['write_range']], ['Second', ['write_range']])
    if (turn > 0) return text('Done.')
    return title === 'First' ? tools(write('Sheet1!A1:B1', [[1, 'one']])) : tools(write('Sheet1!A1', [[2]]))
  })

  it('each step is one undo step, and Undo task reverts them newest first', async () => {
    const { runner } = harness(engine, { replies: [twoSteps()] })
    await runner.plan('Two writes.')
    const before = undos()
    await runner.approve()
    expect(undos()).toBe(before + 2)
    expect(runner.getState().runs.map((r) => r.boundary?.entries)).toEqual([1, 1])
    expect(cell(engine, 'Sheet1', 'A1')).toBe(2)

    const seen: unknown[] = []
    const original = engine.univerAPI.undo.bind(engine.univerAPI)
    vi.spyOn(engine.univerAPI, 'undo').mockImplementation(async () => {
      const result = await original()
      seen.push(cell(engine, 'Sheet1', 'A1') ?? null)
      return result
    })
    expect(await runner.undoTask()).toBe(true)
    // Step 2 went first (A1 back to step 1's value), then step 1 (A1 empty).
    expect(seen).toEqual([1, null])
    expect(cell(engine, 'Sheet1', 'B1')).toBeNull()
    expect(runner.getState().runs.map((r) => r.status)).toEqual(['undone', 'undone'])
    // Once undone, it cannot be undone again.
    expect(await runner.undoTask()).toBe(false)
  })

  it('refuses when the user changed the workbook after the task, and undoes once that change is undone', async () => {
    const { runner } = harness(engine, { replies: [twoSteps()] })
    await runner.plan('Two writes.')
    await runner.approve()
    engine.univerAPI.getActiveWorkbook()!.getActiveSheet().getRange('D4').setValue('mine')
    expect(await runner.undoTask()).toBe(false)
    expect(runner.getState().notice?.text).toMatch(/changed \(or something was undone\) after step 2/)
    expect(cell(engine, 'Sheet1', 'A1')).toBe(2)
    await engine.univerAPI.undo()
    expect(await runner.undoTask()).toBe(true)
    expect(cell(engine, 'Sheet1', 'A1')).toBeNull()
  })

  it('refuses when the user changed the workbook between two steps', async () => {
    const { runner } = harness(engine, {
      replies: [twoSteps()],
      decide: (proposal) => {
        // While step 2 waits for approval the user types somewhere else.
        if (proposal.changes[0].summary.includes('1 value to Sheet1!A1') && !proposal.changes[0].summary.includes('B1')) {
          engine.univerAPI.getActiveWorkbook()!.getActiveSheet().getRange('F9').setValue('typed meanwhile')
        }
        return { approved: proposal.changes.map((c) => c.id) }
      },
    })
    await runner.plan('Two writes.')
    await runner.approve()
    expect(cell(engine, 'Sheet1', 'F9')).toBe('typed meanwhile')
    expect(await runner.undoTask()).toBe(false)
    expect(runner.getState().notice?.text).toMatch(/changed between step 1 \(First\) and step 2 \(Second\)/)
    // Nothing was undone.
    expect(cell(engine, 'Sheet1', 'A1')).toBe(2)
    expect(cell(engine, 'Sheet1', 'B1')).toBe('one')
  })
})

describe('self-checks', () => {
  it('an error cell after a step requires a fix step before the next step runs', async () => {
    const order: string[] = []
    const { runner, bodies } = harness(engine, {
      replies: [routed((phase, title, turn, body) => {
        order.push(`${phase}:${title}:${turn}`)
        if (phase === 'plan') return planOf(['Divide', ['write_range']], ['Label', ['write_range']])
        if (phase === 'fix') {
          return turn === 0
            ? tools(['fx', 'propose_fix_step', { explanation: 'B1 is zero.', title: 'Guard the division', tools: ['write_range'], expected_result: 'No errors.' }])
            : text('Added.')
        }
        if (turn > 0) return text('Done.')
        if (title === 'Divide') return tools(write('Sheet1!A1:C1', [[10, 0, '=A1/B1']]))
        if (title === 'Guard the division') {
          expect(JSON.stringify(body.messages[0])).toContain('B1 is zero.')
          return tools(write('Sheet1!C1', [['=IF(B1=0,0,A1/B1)']]))
        }
        return tools(write('Sheet1!D1', [['ok']]))
      })],
    })
    await runner.plan('Divide and label.')
    await runner.approve()
    // The fix conversation and the fix step ran before "Label".
    expect(order.filter((o) => o.endsWith(':0'))).toEqual(['plan::0', 'step:Divide:0', 'fix::0', 'step:Guard the division:0', 'step:Label:0'])
    const fixBody = bodies.find((b) => JSON.stringify(b.system).includes('Task mode: fix'))!
    const fixText = JSON.stringify(fixBody.messages[0])
    expect(fixText).toContain('Sheet1!C1')
    expect(fixText).toContain('#DIV/0!')
    const state = runner.getState()
    expect(state.runs.map((r) => [r.step.title, r.status])).toEqual([['Divide', 'problems'], ['Guard the division', 'done'], ['Label', 'done']])
    expect(state.used.steps).toBe(3)
    // The step after the fix was told what the self-check found.
    const labelBody = bodies.find((b) => JSON.stringify(b.messages[0]).includes('"title\\":\\"Label'))!
    expect(JSON.stringify(labelBody.messages[0])).toContain('Self-check passed')
  })

  it('pauses when Claude proposes no fix, and errors the workbook already had do not count', async () => {
    await engine.set({ E5: '=1/0' })
    const { runner } = harness(engine, {
      replies: [routed((phase, title, turn) => {
        if (phase === 'plan') return planOf(['Break', ['write_range']])
        if (phase === 'fix') return text('I do not know how to fix this.')
        if (turn > 0) return text('Done.')
        return tools(write('Sheet1!A1', [['=NOSUCHFN()']]))
      })],
    })
    await runner.plan('Break something.')
    const run = runner.approve()
    const pause = await until(() => runner.getState().pause)
    expect(pause.kind).toBe('failed')
    expect(pause.options).toEqual(['continue', 'stop'])
    const v = runner.getState().runs[0].verification!
    expect(v.newErrors.map((e) => e.cell)).toEqual(['Sheet1!A1'])
    runner.answer('stop')
    await run
    expect(runner.getState().phase).toBe('stopped')
  })
})

describe('budgets', () => {
  it('reaching the tool-call cap pauses; continuing raises the cap', async () => {
    const { runner } = harness(engine, {
      replies: [routed((phase, _title, turn) => {
        if (phase === 'plan') return planOf(['Read a lot', ['write_range']])
        if (turn === 0) return tools(['r1', 'read_range', { range: 'A1' }], ['r2', 'read_range', { range: 'B1' }], ['r3', 'read_range', { range: 'C1' }])
        if (turn === 1) return tools(write('Sheet1!A1', [[1]]))
        return text('Done.')
      })],
    })
    await runner.plan('Read.', { limits: { maxToolCalls: 3 } })
    const run = runner.approve()
    const pause = await until(() => runner.getState().pause)
    expect(pause.kind).toBe('toolCalls')
    expect(runner.getState().phase).toBe('paused')
    expect(runner.getState().used.toolCalls).toBe(1)
    runner.answer('continue')
    await run
    const state = runner.getState()
    expect(state.limits.maxToolCalls).toBe(33)
    expect(state.phase).toBe('done')
    expect(state.used.toolCalls).toBe(5)
    expect(cell(engine, 'Sheet1', 'A1')).toBe(1)
  })

  it('reaching the token cap pauses before the next request; stopping leaves nothing half-done', async () => {
    const { runner } = harness(engine, {
      replies: [routed((phase) => (phase === 'plan' ? planOf(['Write', ['write_range']]) : tools(write('Sheet1!A1', [[1]]))))],
    })
    await runner.plan('Write.')
    // Planning already used more than this: the first step's first request waits.
    runner.setLimits({ maxTokens: 100 })
    const run = runner.approve()
    const pause = await until(() => runner.getState().pause)
    expect(pause.kind).toBe('tokens')
    expect(pause.message).toMatch(/of its 100 tokens/)
    runner.answer('stop')
    await run
    expect(runner.getState().phase).toBe('stopped')
    expect(runner.getState().runs[0].status).toBe('stopped')
    expect(cell(engine, 'Sheet1', 'A1')).toBeNull()
  })

  it('reaching the step cap pauses before the next step', async () => {
    const { runner } = harness(engine, {
      replies: [routed((phase, title, turn) => {
        if (phase === 'plan') return planOf(['One', ['write_range']], ['Two', ['write_range']])
        if (turn > 0) return text('Done.')
        return tools(write(title === 'One' ? 'Sheet1!A1' : 'Sheet1!A2', [[1]]))
      })],
    })
    await runner.plan('Two steps.')
    runner.setLimits({ maxSteps: 1 })
    const run = runner.approve()
    const pause = await until(() => runner.getState().pause)
    expect(pause.kind).toBe('steps')
    expect(cell(engine, 'Sheet1', 'A1')).toBe(1)
    runner.answer('continue')
    await run
    expect(runner.getState().limits.maxSteps).toBe(7)
    expect(cell(engine, 'Sheet1', 'A2')).toBe(1)
  })
})

describe('stop', () => {
  it('stopping while a step waits for approval keeps the finished steps applied and undoable', async () => {
    let runnerRef: { stop(): void } | null = null
    const { runner } = harness(engine, {
      replies: [routed((phase, title, turn) => {
        if (phase === 'plan') return planOf(['First', ['write_range']], ['Second', ['write_range']], ['Third', ['write_range']])
        if (turn > 0) return text('Done.')
        return tools(write(title === 'First' ? 'Sheet1!A1' : title === 'Second' ? 'Sheet1!A2' : 'Sheet1!A3', [[title]]))
      })],
      decide: (proposal) => {
        if (proposal.changes[0].summary.includes('A2')) {
          // The user presses Stop instead of deciding.
          setTimeout(() => runnerRef?.stop(), 0)
          return new Promise(() => {})
        }
        return { approved: proposal.changes.map((c) => c.id) }
      },
    })
    runnerRef = runner
    await runner.plan('Three writes.')
    await runner.approve()
    const state = runner.getState()
    expect(state.phase).toBe('stopped')
    expect(state.runs.map((r) => r.status)).toEqual(['done', 'stopped', 'stopped'])
    expect(cell(engine, 'Sheet1', 'A1')).toBe('First')
    expect(cell(engine, 'Sheet1', 'A2')).toBeNull()
    expect(state.report!.title).toBe('Stopped after 1 of 3 steps')
    expect(await runner.undoTask()).toBe(true)
    expect(cell(engine, 'Sheet1', 'A1')).toBeNull()
  })

  it('a rejected step pauses with retry, skip and stop', async () => {
    let calls = 0
    const { runner } = harness(engine, {
      replies: [routed((phase, title, turn) => {
        if (phase === 'plan') return planOf(['Only', ['write_range']], ['After', ['write_range']])
        if (turn > 0) return text('Done.')
        return tools(write(title === 'Only' ? 'Sheet1!A1' : 'Sheet1!A2', [[1]]))
      })],
      decide: (proposal) => ({ approved: proposal.changes[0].summary.includes('A1') && calls++ === 0 ? [] : proposal.changes.map((c) => c.id) }),
    })
    await runner.plan('Write.')
    const run = runner.approve()
    const pause = await until(() => runner.getState().pause)
    expect(pause).toMatchObject({ kind: 'rejected', options: ['retry', 'skip', 'stop'] })
    runner.answer('retry')
    await run
    expect(runner.getState().runs.map((r) => r.status)).toEqual(['done', 'done'])
    expect(cell(engine, 'Sheet1', 'A1')).toBe(1)
  })
})
