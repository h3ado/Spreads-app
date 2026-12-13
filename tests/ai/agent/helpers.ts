/**
 * Shared set-up for the task-mode tests: a headless workbook, a stand-in for the app's
 * features (charts are recorded, nothing else is needed), and a TaskRunner answered by
 * the fake provider's scripts or by recorded replies.
 */
import { IUniverInstanceService, type Injector } from '@univerjs/presets'
import { fakeReply } from '../../../server/fake.mjs'
import { TaskRunner } from '../../../src/ai/agent/runner'
import type { Decision, Proposal } from '../../../src/ai/loop'
import type { AiRequestBody } from '../../../src/ai/request'
import type { Features, SheetRange } from '../../../src/ai/tools/features'
import type { ToolContext } from '../../../src/ai/tools/read'
import { createHeadlessEngine, type HeadlessEngine } from '../../parity/engine'
import { type Reply, scriptedTransport } from '../fake-transport'

export const UNIT = 'ai-task-book'

export function taskEngine(): HeadlessEngine {
  const engine = createHeadlessEngine({
    workbook: {
      id: UNIT,
      sheetOrder: ['s1'],
      sheets: { s1: { id: 's1', name: 'Sheet1', rowCount: 200, columnCount: 26 } },
    },
  })
  ;(engine.univerAPI as unknown as { _injector: Injector })._injector.get(IUniverInstanceService).focusUnit(UNIT)
  return engine
}

/** Charts are recorded (the chart feature needs a browser); pivots and data tables are absent. */
export function stubFeatures(extra: Partial<Features> = {}): Features & { created: Array<{ type: string; source: SheetRange; title: string | null }> } {
  const created: Array<{ type: string; source: SheetRange; title: string | null }> = []
  return {
    created,
    charts: () => created.map((c) => ({ sheetId: c.source.sheetId, type: c.type, title: c.title ?? '', source: c.source })),
    pivots: () => [],
    tables: () => [],
    dataTables: async () => [],
    query: async () => ({ columns: [], rows: [] }),
    related: async () => [],
    evaluateSteps: async () => ({ steps: [], text: '' }),
    createChart: async (type, source, title) => {
      created.push({ type, source, title })
      return `chart-${created.length}`
    },
    createPivot: async () => {
      throw new Error('Pivot tables are not available in this test.')
    },
    ...extra,
  }
}

export interface Harness {
  runner: TaskRunner
  proposals: Proposal[]
  bodies: AiRequestBody[]
  ctx: ToolContext
}

/**
 * A runner whose proposals are decided by `decide` (all approved by default). Replies come
 * from the fake provider unless `replies` is given.
 */
export function harness(engine: HeadlessEngine, options: {
  features?: Features
  decide?: (proposal: Proposal) => Decision | Promise<Decision>
  replies?: Array<Reply | ((body: AiRequestBody) => Reply)>
} = {}): Harness {
  const scripted = scriptedTransport(options.replies ?? [(body: AiRequestBody) => fakeReply(body as never) as never])
  const proposals: Proposal[] = []
  const ctx: ToolContext = { univerAPI: engine.univerAPI, features: options.features ?? stubFeatures() }
  const runner = new TaskRunner({
    transport: scripted.transport,
    tools: () => ctx,
    context: () => {
      const workbook = engine.univerAPI.getActiveWorkbook()!
      return { activeSheet: workbook.getActiveSheet().getSheetName(), selection: 'A1', usedRange: null, sheets: workbook.getSheets().map((s) => s.getSheetName()) }
    },
    decide: async (proposal) => {
      proposals.push(proposal)
      return options.decide ? options.decide(proposal) : { approved: proposal.changes.map((c) => c.id) }
    },
  })
  return { runner, proposals, bodies: scripted.bodies, ctx }
}

export const sheetNames = (engine: HeadlessEngine) => engine.univerAPI.getActiveWorkbook()!.getSheets().map((s) => s.getSheetName())
export const cell = (engine: HeadlessEngine, sheet: string, address: string) => engine.univerAPI.getActiveWorkbook()!.getSheetByName(sheet)?.getRange(address).getValue()
export const formula = (engine: HeadlessEngine, sheet: string, address: string) => engine.univerAPI.getActiveWorkbook()!.getSheetByName(sheet)?.getRange(address).getFormula()
