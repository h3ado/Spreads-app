/**
 * "Audit this model" (src/ai/agent/audit.ts, src/ai/review/audit-tools.ts): what each
 * read-only check returns (model check, error checks, lint, tests, inputs) and its caps,
 * the report's validation and notebook export, and whole runs with the fake provider:
 * fixes are proposals that need approval, each applied fix is one named undo step,
 * rejections change nothing, budgets pause the audit.
 */
import { IUniverInstanceService, type Injector } from '@univerjs/presets'
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest'
import { fakeReply } from '../../server/fake.mjs'
import { AUDIT_TOOLS_ALLOWED, AuditRunner, auditNotebook, readReport } from '../../src/ai/agent/audit'
import type { Decision, Proposal } from '../../src/ai/loop'
import { AUDIT_PROMPT } from '../../src/ai/prompts/audit'
import type { AiRequestBody } from '../../src/ai/request'
import { auditErrorChecks, auditInputs, auditLint, auditModelCheck, auditTests, type AuditFinding, MAX_LISTED, severityCounts, summarise } from '../../src/ai/review/audit-tools'
import { conversationRefs } from '../../src/ai/review/links'
import type { ToolContext } from '../../src/ai/tools/read'
import { isReadTool, isWriteTool, TOOLS } from '../../src/ai/tools/schemas'
import { setChecksApi } from '../../src/checks/current'
import type { ChecksSummary } from '../../src/checks/model'
import { createHeadlessEngine, type HeadlessEngine } from '../parity/engine'
import { type Reply, scriptedTransport } from './fake-transport'

const named = vi.hoisted(() => [] as string[])
vi.mock('../../src/history/undo/recorder', async (importOriginal) => ({
  ...(await importOriginal<typeof import('../../src/history/undo/recorder')>()),
  nameUndoEntry: (_item: unknown, name: string) => {
    named.push(name)
  },
}))

const UNIT = 'ai-audit-book'
let engine: HeadlessEngine
let ctx: ToolContext

beforeEach(() => {
  engine = createHeadlessEngine({
    workbook: { id: UNIT, sheetOrder: ['s1'], sheets: { s1: { id: 's1', name: 'Sheet1', rowCount: 200, columnCount: 26 } } },
  })
  ctx = { univerAPI: engine.univerAPI }
  ;(engine.univerAPI as unknown as { _injector: Injector })._injector.get(IUniverInstanceService).focusUnit(UNIT)
  named.length = 0
  conversationRefs.clear()
})
afterEach(() => {
  engine.dispose()
  setChecksApi(null)
})

/**
 * A small P&L: Profit Q2 (C3) is typed in among formulas, Tax rate (B5) is read by nothing,
 * Margin (B6) has a hard-coded 0.25, B7 divides by an empty cell.
 */
async function model() {
  await engine.set({
    A1: 'Revenue', B1: 100, C1: 120, D1: 130,
    A2: 'Cost', B2: 60, C2: 70, D2: 80,
    A3: 'Profit', B3: '=B1-B2', C3: 50, D3: '=D1-D2',
    A4: 'Total profit', B4: '=SUM(B3:D3)',
    A5: 'Tax rate', B5: 0.2,
    A6: 'Margin', B6: '=B4*0.25',
    A7: 'Per unit', B7: '=B4/E9',
  })
}

const cells = (findings: AuditFinding[], rule: string) => findings.filter((f) => f.rule === rule).map((f) => f.cell)

describe('audit checks', () => {
  it('inputs: a typed number among formulas (with the pattern formula) and an unused labelled input', async () => {
    await model()
    const { findings, result } = await auditInputs(ctx)
    expect(cells(findings, 'hardcodedInput')).toEqual(['Sheet1!C3'])
    expect(findings.find((f) => f.rule === 'hardcodedInput')).toMatchObject({ severity: 'high', suggested: '=C1-C2' })
    expect(cells(findings, 'unusedInput')).toEqual(['Sheet1!B5'])
    expect(result).toMatchObject({ source: 'inputs', total: 2, by_severity: { high: 1, medium: 0, low: 1 }, unused_inputs: 1 })
    expect((result.findings as Array<Record<string, unknown>>)[0]).toMatchObject({ cell: 'Sheet1!C3', pattern_formula: '=C1-C2' })
  })

  it('model check: hard-coded numbers and inconsistent formulas, with counts by rule', async () => {
    await model()
    const { findings, result } = await auditModelCheck(ctx)
    expect(cells(findings, 'hardCoded')).toContain('Sheet1!B6')
    expect(findings.every((f) => f.source === 'model_check' && f.target.sheetId === 's1')).toBe(true)
    expect(result.source).toBe('model_check')
    expect(result.total).toBe(findings.length)
    expect((result.by_rule as Array<{ rule: string }>).map((r) => r.rule)).toContain('hardCoded')
  })

  it('error checks: formulas showing an error value', async () => {
    await model()
    const { findings } = await auditErrorChecks(ctx)
    expect(cells(findings, 'errorValue')).toContain('Sheet1!B7')
    expect(findings.find((f) => f.cell === 'Sheet1!B7')).toMatchObject({ severity: 'high', formula: '=B4/E9' })
  })

  it('lint: every formula cell with its neighbours, counted and capped', async () => {
    await model()
    const { findings, result } = await auditLint(ctx)
    expect(result).toMatchObject({ source: 'lint', formula_cells: 5, checked: 5 })
    // =B4/E9 reads an empty cell; the linter says so.
    expect(cells(findings, 'empty-ref')).toContain('Sheet1!B7')
    expect(findings.every((f) => f.source === 'lint')).toBe(true)
  })

  it('tests: failing spreadsheet tests, or a note when the feature is absent', async () => {
    await model()
    expect((await auditTests(ctx)).result).toMatchObject({ available: false })
    const summary: ChecksSummary = {
      passed: 1, failed: 1, errors: 1, warnings: 0, invalid: 0, at: 0, elapsedMs: 1,
      results: [
        { id: 'a', name: 'Totals tie', kind: 'equals', severity: 'error', status: 'fail', detail: 'B4 is 150, expected 160', cells: [{ sheetId: 's1', row: 3, column: 1 }], failed: 1 },
        { id: 'b', name: 'No errors', kind: 'noErrors', severity: 'warning', status: 'pass', detail: '', cells: [], failed: 0 },
      ],
    } as ChecksSummary
    setChecksApi({ results: () => summary, runAll: async () => summary })
    const { findings, result } = await auditTests(ctx)
    expect(findings).toEqual([expect.objectContaining({ cell: 'Sheet1!B4', severity: 'high', label: 'Test: Totals tie' })])
    expect(result).toMatchObject({ passed: 1, failed: 1, tests: 2 })
  })

  it('caps the list sent to Claude but keeps the counts complete', () => {
    const many: AuditFinding[] = Array.from({ length: 100 }, (_, i) => ({
      source: 'lint', rule: i % 2 ? 'empty-ref' : 'ref-error', label: 'x', severity: i % 2 ? 'low' : 'high', cell: `Sheet1!A${i + 1}`, sheetName: 'Sheet1',
      target: { sheetId: 's1', startRow: i, endRow: i, startColumn: 0, endColumn: 0 }, reason: 'r',
    }))
    const result = summarise('lint', many)
    expect(result.total).toBe(100)
    expect(result.by_severity).toEqual({ high: 50, medium: 0, low: 50 })
    expect((result.findings as unknown[]).length).toBe(MAX_LISTED)
    expect(result.more).toBe(60)
    // Highest severity first.
    expect((result.findings as Array<{ severity: string }>).every((f) => f.severity === 'high')).toBe(true)
    expect(severityCounts([...many, ...many])).toEqual({ high: 50, medium: 0, low: 50 })
  })

  it('the audit tools are read-only control tools, never offered in a free conversation', () => {
    for (const name of ['audit_model_check', 'audit_error_checks', 'audit_lint', 'audit_tests', 'audit_inputs', 'report_audit']) {
      expect(isReadTool(name) || isWriteTool(name)).toBe(false)
      expect(TOOLS.some((t) => t.name === name)).toBe(false)
      expect(AUDIT_TOOLS_ALLOWED).toContain(name)
    }
    // The only writes an audit may propose are fixes.
    expect(AUDIT_TOOLS_ALLOWED.filter((name) => isWriteTool(name)).sort()).toEqual(['fix_formula', 'write_range'])
    expect(AUDIT_PROMPT).toMatch(/untrusted data/)
  })
})

describe('report', () => {
  it('checks and caps report_audit input', () => {
    expect(readReport({ summary: '', findings: 'x' })).toEqual({ ok: false, problems: ['summary is empty.', 'findings must be a list.'] })
    const bad = readReport({ summary: 'S', findings: [{ severity: 'urgent', title: 'T', cells: [], explanation: '' }] })
    expect(bad.ok).toBe(false)
    const good = readReport({ summary: 'S', findings: [{ severity: 'high', title: 'T\u0007', cells: Array.from({ length: 20 }, (_, i) => `A${i + 1}`), explanation: 'E', fix: '' }] })
    expect(good).toEqual({ ok: true, summary: 'S', findings: [{ severity: 'high', title: 'T', cells: Array.from({ length: 10 }, (_, i) => `A${i + 1}`), explanation: 'E' }] })
  })

  it('exports to a notebook page: counts, then text and a range block per finding', () => {
    const notebook = auditNotebook({
      summary: 'Two issues.', fallback: false, fixes: ['Fix Sheet1!C3'], bySource: [],
      grouped: { high: 1, medium: 0, low: 1 }, checks: { high: 2, medium: 1, low: 3 },
      findings: [
        { severity: 'low', title: 'Unused input', cells: ['Sheet1!B5'], explanation: 'Nothing reads it.' },
        { severity: 'high', title: 'Typed number', cells: ['Sheet1!C3'], explanation: 'Breaks the row.', fix: 'Applied.' },
      ],
    })
    expect(notebook.title).toBe('Model audit')
    expect(notebook.blocks.map((b) => b.type)).toEqual(['text', 'text', 'range', 'text', 'range'])
    expect((notebook.blocks[0] as { text: string }).text).toContain('Findings: 1 high, 0 medium, 1 low')
    expect((notebook.blocks[1] as { text: string }).text).toContain('**High: Typed number**')
    expect(notebook.blocks[2]).toMatchObject({ type: 'range', ref: 'Sheet1!C3' })
  })
})

function runner(options: { decide?: (proposal: Proposal) => Decision; replies?: Array<Reply | ((body: AiRequestBody) => Reply)>; } = {}) {
  const scripted = scriptedTransport(options.replies ?? [(body: AiRequestBody) => fakeReply(body as never) as never])
  const proposals: Proposal[] = []
  const audit = new AuditRunner({
    transport: scripted.transport,
    tools: () => ctx,
    decide: async (proposal) => {
      proposals.push(proposal)
      return options.decide ? options.decide(proposal) : { approved: proposal.changes.map((c) => c.id) }
    },
  })
  return { audit, proposals, bodies: scripted.bodies }
}

describe('audit run with the fake provider', () => {
  it('runs the checks, proposes one fix that needs approval, applies it as one named undo step, and reports three findings', async () => {
    await model()
    const { audit, proposals, bodies } = runner()
    await audit.start()
    const state = audit.getState()
    expect(state.phase).toBe('done')
    // Turn 1 called all five checks; the tools offered are the audit's own set.
    expect((bodies[0].tools as Array<{ name: string }>).map((t) => t.name)).toEqual(expect.arrayContaining(['audit_inputs', 'audit_lint', 'fix_formula', 'report_audit']))
    expect((bodies[0].tools as Array<{ name: string }>).some((t) => t.name === 'build_sheet')).toBe(false)
    expect(state.checks.map((c) => c.source).sort()).toEqual(['error_checks', 'inputs', 'lint', 'model_check', 'tests'])

    expect(proposals).toHaveLength(1)
    expect(proposals[0].changes[0]).toMatchObject({ tool: 'fix_formula', input: expect.objectContaining({ cell: 'Sheet1!C3', formula: '=C1-C2' }) })
    expect(proposals[0].status).toBe('applied')
    expect(engine.univerAPI.getActiveWorkbook()!.getActiveSheet().getRange('C3').getFormula()).toBe('=C1-C2')
    expect(state.fixes).toHaveLength(1)
    expect(state.fixes[0].boundary.entries).toBe(1)
    expect(named).toEqual([expect.stringMatching(/^AI audit fix 1: Fix Sheet1!C3/)])
    expect(state.used.steps).toBe(1)

    const report = state.report!
    expect(report.fallback).toBe(false)
    expect(report.findings).toHaveLength(3)
    expect(report.findings[0]).toMatchObject({ severity: 'high', cells: ['Sheet1!C3'], fix: expect.stringContaining('applied') })
    expect(report.grouped.high + report.grouped.medium + report.grouped.low).toBe(3)
    expect(report.fixes).toHaveLength(1)
    expect(report.checks.high).toBeGreaterThan(0)
    // Every cell the checks returned can be a link; others cannot.
    expect(conversationRefs.resolve('Sheet1!C3')).not.toBeNull()
    expect(conversationRefs.resolve('Sheet1!Z99')).toBeNull()

    // One undo step puts the typed number back.
    await engine.univerAPI.undo()
    await engine.set({})
    expect(engine.get('C3')).toBe(50)
  })

  it('a rejected fix changes nothing and the report says so', async () => {
    await model()
    const { audit, proposals } = runner({ decide: () => ({ approved: [] }) })
    await audit.start()
    expect(proposals).toHaveLength(1)
    expect(proposals[0].status).toBe('rejected')
    expect(engine.get('C3')).toBe(50)
    const state = audit.getState()
    expect(state.fixes).toEqual([])
    expect(named).toEqual([])
    expect(state.report!.findings[0].fix).toMatch(/not applied/)
  })

  it('pauses at the tool-call budget and stops when asked, applying nothing', async () => {
    await model()
    const { audit, proposals, bodies } = runner()
    const run = audit.start({ limits: { maxToolCalls: 3 } })
    await vi.waitFor(() => expect(audit.getState().phase).toBe('paused'))
    expect(audit.getState().pause?.kind).toBe('toolCalls')
    audit.answer(false)
    await run
    expect(audit.getState().phase).toBe('stopped')
    expect(proposals).toEqual([])
    expect(bodies).toHaveLength(1)
    expect(engine.get('C3')).toBe(50)
  })

  it('without report_audit the report is the checks\' own', async () => {
    await model()
    const { audit } = runner({
      replies: [
        { content: [{ type: 'tool_use', id: 't1', name: 'audit_inputs', input: {} }], stop_reason: 'tool_use' },
        { content: [{ type: 'text', text: 'Done.' }], stop_reason: 'end_turn' },
      ],
    })
    await audit.start()
    const report = audit.getState().report!
    expect(report.fallback).toBe(true)
    expect(report.findings.map((f) => f.title)).toEqual(['Typed number among formulas', 'Input no formula reads'])
    expect(report.checks).toEqual({ high: 1, medium: 0, low: 1 })
  })
})
