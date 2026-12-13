/**
 * Task mode end to end with the fake provider's scripted tasks (server/fake-tasks.mjs),
 * on the headless engine: plan → approve → steps (one proposal and one undo step each)
 * → self-checks → fix steps → report → Undo task.
 */
import { afterEach, beforeEach, describe, expect, it } from 'vitest'
import type { HeadlessEngine } from '../../parity/engine'
import { cell, formula, harness, sheetNames, stubFeatures, taskEngine } from './helpers'

let engine: HeadlessEngine
beforeEach(() => {
  engine = taskEngine()
})
afterEach(() => engine.dispose())

describe('a step that causes an error gets a fix step', () => {
  it('plans, runs, detects #DIV/0!, inserts and runs a fix, charts, reports, and undoes in reverse', async () => {
    const features = stubFeatures()
    const { runner, proposals, bodies } = harness(engine, { features })
    await runner.plan('Add sample unit data, work out revenue per unit, and chart revenue by item.')
    let state = runner.getState()
    expect(state.phase).toBe('review')
    expect(state.plan!.steps.map((s) => s.title)).toEqual(['Add the sample data', 'Add revenue per unit', 'Chart revenue by item'])
    // Nothing changed while planning, and planning offered only reads plus propose_plan.
    expect(sheetNames(engine)).toEqual(['Sheet1'])
    const planTools = (bodies[0].tools ?? []).map((t) => (t as { name: string }).name)
    expect(planTools).toContain('propose_plan')
    expect(planTools).not.toContain('write_range')

    await runner.approve()
    state = runner.getState()
    expect(state.phase).toBe('done')
    expect(state.runs.map((r) => [r.step.kind, r.step.title, r.status])).toEqual([
      ['step', 'Add the sample data', 'done'],
      ['step', 'Add revenue per unit', 'problems'],
      ['fix', 'Guard revenue per unit against zero units', 'done'],
      ['step', 'Chart revenue by item', 'done'],
    ])
    // One proposal per step that writes; the fix step is its own.
    expect(proposals).toHaveLength(4)
    expect(proposals.every((p) => p.status === 'applied')).toBe(true)
    const problems = state.runs[1].verification!
    expect(problems.ok).toBe(false)
    expect(problems.newErrors.map((e) => [e.cell, e.value])).toEqual([['Units!D4', '#DIV/0!']])
    expect(state.runs[2].step.explanation).toMatch(/divides by zero/)
    expect(state.runs[2].verification!.ok).toBe(true)
    expect(state.runs[2].verification!.fixedErrors).toBe(1)
    expect(formula(engine, 'Units', 'D4')).toBe('=IF(C4=0,0,B4/C4)')
    expect(cell(engine, 'Units', 'D2')).toBe(30)
    expect(features.created).toHaveLength(1)

    // The fix conversation got the self-check, and the step after it got the fix step's result.
    const fixBody = bodies.find((b) => JSON.stringify(b.system).includes('Task mode: fix'))!
    expect(JSON.stringify(fixBody.messages[0])).toContain('#DIV/0!')
    const chartBody = bodies.filter((b) => JSON.stringify(b.messages[0]).includes('Chart revenue by item')).at(-1)!
    expect(JSON.stringify(chartBody.messages[0])).toContain('previous_steps')
    expect(JSON.stringify(chartBody.messages[0])).toContain('Self-check passed')

    // Budgets counted every step (the fix included) and tool call.
    expect(state.used.steps).toBe(4)
    expect(state.used.toolCalls).toBeGreaterThanOrEqual(7)
    expect(state.used.tokens).toBeGreaterThan(0)

    // The report lists every step and links the new sheet and the chart.
    expect(state.report!.title).toBe('Done: 4 of 4 steps applied')
    expect(state.report!.links.map((l) => l.label)).toEqual(['Sheet: Units', 'Chart: Revenue by item (on Units)'])
    expect(state.report!.problems).toEqual([])

    // Undo task: the fix, the formulas and the sheet go, newest first.
    expect(await runner.undoTask()).toBe(true)
    await engine.set({})
    state = runner.getState()
    expect(state.undone).toBe(true)
    expect(sheetNames(engine)).toEqual(['Sheet1'])
    expect(state.runs.filter((r) => r.status === 'undone')).toHaveLength(3)
  })
})

describe('build a model, then fix a failing check', () => {
  it('flags the FALSE check row, proposes and applies the corrected formulas', async () => {
    const { runner } = harness(engine)
    await runner.plan('Build a three-year profit model with a check row, then chart it.')
    expect(runner.getState().plan!.steps).toHaveLength(2)
    await runner.approve()
    const state = runner.getState()
    expect(state.runs.map((r) => r.status)).toEqual(['problems', 'done', 'done'])
    const check = state.runs[0].verification!
    expect(check.failingChecks.map((c) => c.cell)).toEqual(['Model!B12', 'Model!C12', 'Model!D12'])
    expect(check.failingChecks[0].label).toMatch(/^Check/)
    expect(state.runs[1].step).toMatchObject({ kind: 'fix', title: 'Correct the profit formulas', fixFor: state.runs[0].step.id })
    // Booleans read back through the facade as 1/0.
    expect(cell(engine, 'Model', 'B12')).toBeTruthy()
    expect(state.runs[1].verification).toMatchObject({ ok: true, failingChecks: [] })
    expect(cell(engine, 'Model', 'B11')).toBe(1200 * 30 - 1200 * 18)
  })
})
