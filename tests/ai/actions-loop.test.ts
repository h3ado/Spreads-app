/**
 * The guided actions end to end with the fake provider's scripts (server/fake-actions.mjs):
 * the same tool-call sequences the dev server plays with AI_FAKE=1, run through the real
 * agent loop against the headless engine.
 */
import { IUniverInstanceService, type Injector } from '@univerjs/presets'
import { afterEach, beforeEach, describe, expect, it } from 'vitest'
import { fakeReply } from '../../server/fake.mjs'
import { ACTIONS } from '../../src/ai/actions'
import { gatherErrorContext } from '../../src/ai/actions/context'
import { generateFormula, insertFormula } from '../../src/ai/actions/formula'
import { insertNoteSheet, noteLines } from '../../src/ai/actions/notes'
import { AssistantSession, type Decision, type Proposal } from '../../src/ai/loop'
import { BUILD_MODEL_PROMPT } from '../../src/ai/prompts/build-model'
import type { AiRequestBody } from '../../src/ai/request'
import type { ToolContext } from '../../src/ai/tools/read'
import { toolsFor, TOOLS } from '../../src/ai/tools/schemas'
import { type CellValue, createHeadlessEngine, type HeadlessEngine } from '../parity/engine'
import { scriptedTransport } from './fake-transport'

let engine: HeadlessEngine
let ctx: ToolContext
const UNIT = 'ai-actions-loop'

beforeEach(() => {
  engine = createHeadlessEngine({
    workbook: {
      id: UNIT,
      sheetOrder: ['s1', 's2'],
      sheets: { s1: { id: 's1', name: 'Inputs', rowCount: 200, columnCount: 26 }, s2: { id: 's2', name: 'Model', rowCount: 200, columnCount: 26 } },
    },
  })
  ctx = { univerAPI: engine.univerAPI }
  ;(engine.univerAPI as unknown as { _injector: Injector })._injector.get(IUniverInstanceService).focusUnit(UNIT)
})
afterEach(() => engine.dispose())

async function put(sheetName: string, cells: Record<string, CellValue>) {
  const sheet = engine.univerAPI.getActiveWorkbook()!.getSheetByName(sheetName)!
  for (const [address, value] of Object.entries(cells)) sheet.getRange(address).setValue(value ?? '')
  await engine.set({})
}

const value = (sheetName: string, address: string) => engine.univerAPI.getActiveWorkbook()!.getSheetByName(sheetName)!.getRange(address).getValue()
const formulaOf = (sheetName: string, address: string) => engine.univerAPI.getActiveWorkbook()!.getSheetByName(sheetName)!.getRange(address).getFormula()

/** A session answered by the fake provider; proposals are approved after `inspect` sees them. */
function fakeSession(inspect: (proposal: Proposal) => void = () => {}, approve = true) {
  const scripted = scriptedTransport([(body: AiRequestBody) => fakeReply(body as never) as never])
  const proposals: Proposal[] = []
  const session = new AssistantSession({
    transport: scripted.transport,
    tools: () => ctx,
    context: () => ({ activeSheet: 'Inputs', selection: 'A1', usedRange: null, sheets: ['Inputs', 'Model'] }),
    decide: async (proposal): Promise<Decision> => {
      proposals.push(proposal)
      inspect(proposal)
      return { approved: approve ? proposal.changes.map((c) => c.id) : [] }
    },
  })
  return { session, proposals, bodies: scripted.bodies }
}

type Block = Record<string, any>
const toolResultsOf = (body: AiRequestBody) => (body.messages.at(-1)!.content as Block[]).filter((b) => b.type === 'tool_result')

describe('build a model', () => {
  it('plans, proposes every sheet in one proposal, builds formulas (not numbers), runs the model check, and undoes in one step', async () => {
    const { session, proposals, bodies } = fakeSession()
    await session.startAction('build-model', 'Build a five-year unit sales model with price, cost and growth assumptions.')
    // Constrained tools and the action's system text, on every request.
    expect(bodies[0].tools).toEqual(toolsFor(ACTIONS['build-model'].tools) as unknown)
    expect(bodies[0].tools!.length).toBeLessThan(TOOLS.length)
    expect(JSON.stringify(bodies[0].system)).toContain(JSON.stringify(BUILD_MODEL_PROMPT).slice(1, 60))
    // The plan came first, then ONE proposal holding both sheets.
    const items = session.getState().items
    expect(items.find((i) => i.kind === 'text')).toMatchObject({ text: expect.stringContaining('Plan:') })
    expect(proposals).toHaveLength(1)
    expect(proposals[0].changes.map((c) => c.summary)).toEqual([
      'Create sheet "Assumptions": 4 inputs, 4 names',
      'Create sheet "Forecast": 22 formulas, a chart',
    ])
    expect(proposals[0].status).toBe('applied')

    const workbook = engine.univerAPI.getActiveWorkbook()!
    expect(workbook.getSheets().map((s) => s.getSheetName())).toEqual(['Inputs', 'Model', 'Assumptions', 'Forecast'])
    // Every calculated cell is a formula; the numbers live only in the input block.
    for (const column of ['B', 'C', 'D', 'E', 'F']) {
      for (const row of [5, 6, 7, 8]) expect(formulaOf('Forecast', `${column}${row}`)).toMatch(/^=/)
    }
    expect(formulaOf('Forecast', 'C2')).toBe('=SUM(B8:F8)')
    expect(value('Forecast', 'B6')).toBe(25000)
    expect(value('Forecast', 'C5')).toBeCloseTo(1080)
    expect(value('Forecast', 'B8')).toBe(11000)
    expect(workbook.getSheetByName('Assumptions')!.getSheet().getCellStyle(2, 1)?.cl?.rgb).toBe('#0000FF')

    // The model check ran and its report went back to Claude with the last change's result.
    const check = session.getState().items.find((i) => i.kind === 'step' && i.label.startsWith('Model check'))
    expect(check).toBeTruthy()
    const results = toolResultsOf(bodies[1])
    const last = JSON.parse(results.at(-1)!.content)
    expect(last.status).toBe('applied')
    expect(last.model_check).toMatchObject({ sheets: ['Assumptions', 'Forecast'], issues: 0 })
    expect(JSON.parse(results[0].content).result.errors).toEqual([])
    expect(session.getState().items.at(-1)).toMatchObject({ kind: 'text', text: expect.stringContaining('Built **Assumptions**') })

    // One undo step removes the whole build.
    await engine.univerAPI.undo()
    await engine.set({})
    expect(workbook.getSheets().map((s) => s.getSheetName())).toEqual(['Inputs', 'Model'])
  })

  it('a refused build changes nothing', async () => {
    const { session, proposals } = fakeSession(() => {}, false)
    await session.startAction('build-model', 'Build a sales model.')
    expect(proposals[0].status).toBe('rejected')
    expect(engine.univerAPI.getActiveWorkbook()!.getSheets()).toHaveLength(2)
    expect(session.getState().items.at(-1)).toMatchObject({ kind: 'text', text: expect.stringContaining('Nothing was built') })
  })

  it('a tool outside the action\'s set is refused', async () => {
    const scripted = scriptedTransport([
      { content: [{ type: 'tool_use', id: 't1', name: 'delete_rows', input: { start_row: 1, count: 1 } }], stop_reason: 'tool_use' },
      { content: [{ type: 'text', text: 'ok' }], stop_reason: 'end_turn' },
    ])
    const session = new AssistantSession({ transport: scripted.transport, tools: () => ctx, decide: async () => ({ approved: [] }) })
    await session.startAction('explain', 'Explain')
    expect(toolResultsOf(scripted.bodies[1])[0]).toMatchObject({ is_error: true, content: expect.stringContaining('not available in this mode') })
  })

  it('a typed number in a calculation section is refused with the reason, before any proposal', async () => {
    const scripted = scriptedTransport([
      { content: [{ type: 'tool_use', id: 't1', name: 'build_sheet', input: { sheet: 'X', sections: [{ range: 'A1:B1', role: 'calculation', values: [['=1+1', 0.07]] }] } }], stop_reason: 'tool_use' },
      { content: [{ type: 'text', text: 'ok' }], stop_reason: 'end_turn' },
    ])
    const proposals: Proposal[] = []
    const session = new AssistantSession({ transport: scripted.transport, tools: () => ctx, decide: async (p) => (proposals.push(p), { approved: [] }) })
    await session.startAction('build-model', 'Build')
    expect(proposals).toHaveLength(0)
    expect(JSON.parse(toolResultsOf(scripted.bodies[1])[0].content).problems[0]).toContain('B1 holds the constant 0.07')
  })
})

describe('explain', () => {
  it('walks through the model from summarize_model with read-only tools, and inserts it as a note sheet', async () => {
    await put('Inputs', { A2: 'Units', B2: 1000, A3: 'Price', B3: 25, A4: 'Cost per unit', B4: 15, A5: 'Tax rate', B5: 0.25 })
    await put('Model', { A2: 'Revenue', B2: '=Inputs!B2*Inputs!B3', A3: 'Costs', B3: '=Inputs!B2*Inputs!B4', A4: 'Profit', B4: '=B2-B3', A5: 'Tax', B5: '=B4*Inputs!B5', A6: 'Net income', B6: '=B4-B5' })
    const { session, proposals, bodies } = fakeSession()
    await session.startAction('explain', 'Explain this workbook')
    expect(bodies[0].tools!.map((t) => (t as { name: string }).name)).not.toContain('write_range')
    expect(bodies[0].tools!.every((t) => !['build_sheet', 'fix_formula', 'write_range', 'format_range'].includes((t as { name: string }).name))).toBe(true)
    expect(proposals).toHaveLength(0)
    expect(session.getState().items.some((i) => i.kind === 'step' && i.label === 'Summarised the model')).toBe(true)
    const summary = JSON.parse(toolResultsOf(bodies[1])[0].content)
    expect(summary.inputs.blocks[0].range).toBe('Inputs!B2:B5')
    const answer = session.getState().items.at(-1) as { kind: string; text: string }
    expect(answer.text).toContain('Inputs!B2:B5')
    expect(answer.text).toContain('Model!B6 (Net income): `=B4-B5` = 7500')
    expect(answer.text).toContain('Inputs feeds Model through 5 reference(s)')

    // Insert as a note sheet: a new sheet of text, one undo step.
    const lines = noteLines(answer.text)
    expect(lines[0]).toEqual(['What it is', 'header'])
    const name = await insertNoteSheet(ctx, answer.text)
    expect(name).toBe('Notes')
    expect(value('Notes', 'A1')).toBe('Workbook notes')
    expect(value('Notes', 'A3')).toBe('What it is')
    expect(formulaOf('Notes', 'A3')).toBeFalsy()
    await engine.univerAPI.undo()
    expect(engine.univerAPI.getActiveWorkbook()!.getSheetByName('Notes')).toBeNull()
  })

  it('note lines never become formulas', () => {
    expect(noteLines('```\n=SUM(A1:A3)\n```')).toEqual([[' =SUM(A1:A3)', 'label']])
  })
})

describe('fix this error', () => {
  async function fix(cell: string) {
    const context = await gatherErrorContext(ctx, cell)
    let seen: Proposal | null = null
    const { session, bodies } = fakeSession((p) => {
      seen = JSON.parse(JSON.stringify(p))
    })
    await session.startAction('fix-error', `Fix the ${context.problem} error in ${context.cell}.`, { attachments: [context.block], display: `Fix ${context.problem} in ${context.cell}` })
    return { context, proposal: seen as Proposal | null, session, bodies }
  }

  it('#DIV/0!: context names the zero divisor; the preview shows the cell and its dependents before approval', async () => {
    await put('Model', { A1: 100, B1: 0, C1: '=A1/B1', D1: '=C1+5' })
    const { context, proposal, session, bodies } = await fix('Model!C1')
    expect(context.block).toContain('Possible zero divisors: B1 is 0')
    // The context travels in the first user message; the conversation shows the short label.
    expect(JSON.stringify(bodies[0].messages[0].content)).toContain('<error_context>')
    expect(session.getState().items[0]).toMatchObject({ kind: 'user', text: 'Fix #DIV/0! in Model!C1', action: 'fix-error' })
    expect(proposal!.changes[0].input.formula).toBe('=IF(B1=0,0,A1/B1)')
    expect(proposal!.changes[0].values).toEqual([
      { address: 'C1', before: '#DIV/0!', after: '0', kind: 'cell' },
      { address: 'D1', before: '#DIV/0!', after: '5', kind: 'dependent' },
    ])
    expect(value('Model', 'D1')).toBe(5)
  })

  it('#N/A from XLOOKUP with a missing key: the context finds the key missing; the preview shows the fallback', async () => {
    await put('Model', { A1: 'North', B1: 10, A2: 'South', B2: 20, D1: 'West', E1: '=XLOOKUP(D1,A1:A2,B1:B2)' })
    const { context, proposal } = await fix('Model!E1')
    expect(context.block).toContain('the lookup value \\"West\\" (D1) is not in A1:A2')
    expect(proposal!.changes[0].input.formula).toBe('=XLOOKUP(D1,A1:A2,B1:B2,"Not found")')
    expect(proposal!.changes[0].values![0]).toEqual({ address: 'E1', before: '#N/A', after: 'Not found', kind: 'cell' })
    expect(value('Model', 'E1')).toBe('Not found')
  })

  it('#SPILL!: the context lists the blocker; the fix clears it and the preview shows the spilled values', async () => {
    await put('Model', { A1: 1, A2: 2, A3: 3, C1: '=A1:A3*10', C3: 'note' })
    const { context, proposal } = await fix('Model!C1')
    expect(JSON.parse(context.block.replace(/<\/?error_context>/g, '')).spill).toMatchObject({ size: '3×1', area: 'C1:C3', blockers: ['C3="note"'] })
    expect(proposal!.changes[0].input).toMatchObject({ formula: '=A1:A3*10', clear: 'C3:C3' })
    expect(proposal!.changes[0].values).toEqual([
      { address: 'C1', before: '#SPILL!', after: '10', kind: 'cell' },
      { address: 'C2', before: '', after: '20', kind: 'spill' },
      { address: 'C3', before: 'note', after: '30', kind: 'spill' },
    ])
    expect(value('Model', 'C1')).toBe(10)
  })

  it('a cell without an error is refused before calling Claude', async () => {
    await put('Model', { A1: 1 })
    await expect(gatherErrorContext(ctx, 'Model!A1')).rejects.toThrow('does not show an error')
  })

  it('circular references are recognised', async () => {
    await put('Model', { A1: '=B1+1', B1: '=A1+1' })
    const context = await gatherErrorContext(ctx, 'Model!A1')
    expect(context.problem).toBe('circular')
    expect(context.block).toContain('circular reference')
  })
})

describe('formula from a description', () => {
  beforeEach(async () => {
    await put('Inputs', {
      A1: 'Region', B1: 'Quarter', C1: 'Sales',
      A2: 'West', B2: 'Q1', C2: 100,
      A3: 'West', B3: 'Q2', C3: 150,
      A4: 'East', B4: 'Q2', C4: 70,
      A5: 'West', B5: 'Q2', C5: 30,
      A6: 'East', B6: 'Q1', C6: 90,
    })
  })

  it('proposes one formula from the headers around the selection, and previews its value without writing', async () => {
    const { transport, bodies } = scriptedTransport([(body: AiRequestBody) => fakeReply(body as never) as never])
    const outcome = await generateFormula({ transport, ctx, target: 'Inputs!E2', description: 'sum sales for West in Q2' })
    expect(outcome).toMatchObject({ ok: true, formula: '=SUMIFS($C$2:$C$6,$A$2:$A$6,"West",$B$2:$B$6,"Q2")', preview: { value: '180', kind: 'value' }, repairs: 0, target: 'Inputs!E2' })
    // Bounded context and the supported-function list went with the request.
    const first = JSON.stringify(bodies[0].messages[0].content)
    expect(first).toContain('<sheet_context>')
    expect(first).toContain('C2:C6')
    expect(JSON.stringify(bodies[0].system)).toContain('<supported_functions>')
    expect(JSON.stringify(bodies[0].system)).toContain(' SUMIFS ')
    expect(bodies[0].tools!.map((t) => (t as { name: string }).name)).toEqual(['read_range', 'propose_formula'])
    expect(value('Inputs', 'E2')).toBeNull()

    await insertFormula(ctx, (outcome as { target: string }).target, (outcome as { formula: string }).formula)
    expect(value('Inputs', 'E2')).toBe(180)
    await engine.univerAPI.undo()
    expect(value('Inputs', 'E2')).toBeNull()
  })

  it('rejects an unsupported function and accepts the repaired formula', async () => {
    const { transport, bodies } = scriptedTransport([(body: AiRequestBody) => fakeReply(body as never) as never])
    const outcome = await generateFormula({ transport, ctx, target: 'Inputs!E3', description: 'sumx of sales for East' })
    expect(bodies).toHaveLength(2)
    const refusal = toolResultsOf(bodies[1])[0]
    expect(refusal.is_error).toBe(true)
    expect(refusal.content).toContain('Unknown function SUMX')
    expect(outcome).toMatchObject({ ok: true, formula: '=SUMIFS($C$2:$C$6,$A$2:$A$6,"East")', preview: { value: '160' }, repairs: 1 })
  })

  it('gives up after repeated unsupported functions', async () => {
    const bad = { content: [{ type: 'tool_use' as const, id: 'x', name: 'propose_formula', input: { formula: '=SUMX(C2:C6)', explanation: 'x' } }], stop_reason: 'tool_use' }
    const { transport } = scriptedTransport([bad])
    const outcome = await generateFormula({ transport, ctx, target: 'Inputs!E3', description: 'anything' })
    expect(outcome).toMatchObject({ ok: false, message: expect.stringContaining('not support') })
  })
})
