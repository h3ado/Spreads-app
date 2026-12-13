/**
 * The query tools (create_query, add_query_steps, load_query) through the agent loop,
 * against src/query's controller on the Node build of DuckDB: previews before approval,
 * refusal of steps that cannot run, and one undo step for the whole proposal.
 */
import type { FUniver, Injector, IWorkbookData, Univer } from '@univerjs/presets'
import { IUniverInstanceService } from '@univerjs/presets'
import { afterAll, afterEach, beforeAll, beforeEach, describe, expect, it } from 'vitest'
import { createRangeTableSql, rangeTable } from '../../../src/data/db/range-table'
import { ident } from '../../../src/data/db/sql'
import { AssistantSession, type Proposal } from '../../../src/ai/loop'
import { tableRows } from '../../../src/query/compile'
import { QueryController } from '../../../src/query/controller'
import type { QueryBackend } from '../../../src/query/backend'
import { QueryStore } from '../../../src/query/store'
import { openTestDb, type TestDb } from '../../data/helpers'
import { createHeadlessEngine, type HeadlessEngine } from '../../parity/engine'
import { scriptedTransport, text, tools } from '../fake-transport'
import { stubFeatures } from './helpers'

let db: TestDb
beforeAll(async () => {
  db = await openTestDb()
})
afterAll(() => db.close())

function backend(): QueryBackend {
  let seq = 0
  return {
    query: async (_unitId, statement) => db.run(statement),
    dataTable: async () => 'No data tables in this test.',
    dataTables: async () => [],
    dataTableName: () => null,
    cellsTable: async (_unitId, _key, rows, isDate) => {
      const name = `__ai_query_src_${++seq}`
      const table = rangeTable(rows, isDate)
      const file = `ai_cells_${seq}_${Date.now()}.csv`
      db.registerText(file, table.csv)
      db.run(createRangeTableSql(ident(name), table, file, true))
      return { rows: tableRows(ident(name)), columns: table.columns }
    },
    saveTable: async () => {
      throw new Error('Not used here.')
    },
  }
}

const workbook = (): Partial<IWorkbookData> => ({
  id: 'qbook',
  sheetOrder: ['s1'],
  sheets: {
    s1: {
      id: 's1', name: 'Sales', rowCount: 50, columnCount: 10,
      cellData: {
        0: { 0: { v: 'Region', t: 1 }, 1: { v: 'Revenue', t: 1 } },
        1: { 0: { v: ' east', t: 1 }, 1: { v: 10, t: 2 } },
        2: { 0: { v: 'WEST ', t: 1 }, 1: { v: 20, t: 2 } },
        3: { 0: { v: ' east', t: 1 }, 1: { v: 10, t: 2 } },
        4: { 0: { v: 'north', t: 1 }, 1: { v: 5, t: 2 } },
      },
    },
  },
})

describe('query tools', () => {
  let engine: HeadlessEngine
  let store: QueryStore
  let controller: QueryController

  beforeEach(() => {
    engine = createHeadlessEngine({ workbook: workbook() })
    const injector = (engine.univerAPI as unknown as { _injector: Injector })._injector
    injector.get(IUniverInstanceService).focusUnit('qbook')
    store = new QueryStore(injector)
    controller = new QueryController({ univer: { __getInjector: () => injector } as unknown as Univer, univerAPI: engine.univerAPI as unknown as FUniver }, store, {
      backend: backend(),
      confirm: () => true,
      notify: () => {},
    })
  })
  afterEach(() => {
    controller.dispose()
    store.dispose()
    engine.dispose()
  })

  function session(replies: Parameters<typeof scriptedTransport>[0], decide: (p: Proposal) => string[] = (p) => p.changes.map((c) => c.id)) {
    const scripted = scriptedTransport(replies)
    const proposals: Proposal[] = []
    const s = new AssistantSession({
      transport: scripted.transport,
      tools: () => ({ univerAPI: engine.univerAPI, features: stubFeatures({ queries: () => controller }) }),
      decide: async (proposal) => {
        proposals.push(proposal)
        return { approved: decide(proposal) }
      },
    })
    return { session: s, proposals, bodies: scripted.bodies }
  }

  const sheetNames = () => engine.univerAPI.getActiveWorkbook()!.getSheets().map((s) => s.getSheetName())
  const value = (sheet: string, address: string) => engine.univerAPI.getActiveWorkbook()!.getSheetByName(sheet)!.getRange(address).getValue()

  it('creates and loads a query in one proposal, previewed before approval, undone in one step', async () => {
    const { session: s, proposals, bodies } = session([
      tools(
        ['q1', 'create_query', {
          name: 'Clean sales',
          source_range: 'Sales!A1:B5',
          steps: [
            { type: 'transform', columns: ['Region'], op: 'trim' },
            { type: 'transform', columns: ['Region'], op: 'proper' },
            { type: 'removeDuplicates', columns: [] },
            { type: 'sort', keys: [{ column: 'Revenue', descending: true }] },
          ],
        }],
        ['q2', 'load_query', { query: 'Clean sales', destination: 'new_sheet', sheet_name: 'Clean' }],
      ),
      text('Loaded.'),
    ])
    await s.send('Clean the sales data.')
    expect(proposals).toHaveLength(1)
    const [create, load] = proposals[0].changes
    expect(create.summary).toBe('Create the query "Clean sales" (4 steps)')
    expect(create.lines).toEqual(expect.arrayContaining(['Source: Sales!A1:B5', '1. Trim [Region]', 'Result: 3 rows × 2 columns (Region, Revenue)']))
    expect(load.summary).toBe('Load the query "Clean sales" into a new sheet "Clean"')
    expect(proposals[0].status).toBe('applied')

    expect(sheetNames()).toEqual(['Sales', 'Clean'])
    expect([value('Clean', 'A1'), value('Clean', 'A2'), value('Clean', 'B2'), value('Clean', 'A4')]).toEqual(['Region', 'West', 20, 'North'])
    expect(controller.list().map((q) => [q.name, q.destination.kind, q.rowCount])).toEqual([['Clean sales', 'sheet', 3]])
    // Claude reads back the result.
    const results = (bodies[1].messages.at(-1)!.content as Array<{ content: string }>).map((r) => JSON.parse(r.content))
    expect(results[0]).toMatchObject({ status: 'applied', result: { rows: 3, columns: ['Region', 'Revenue'] } })
    expect(results[1].message).toMatch(/3 rows loaded/)

    // One undo removes the load, the new sheet and the query.
    await engine.univerAPI.undo()
    expect(sheetNames()).toEqual(['Sales'])
    expect(controller.list()).toEqual([])
  })

  it('refuses a query whose steps cannot run, so Claude can correct it', async () => {
    const { session: s, proposals, bodies } = session([
      tools(['bad', 'create_query', { name: 'Broken', source_range: 'Sales!A1:B5', steps: [{ type: 'transform', columns: ['Regoin'], op: 'trim' }] }]),
      tools(['typo', 'create_query', { name: 'Typo', source_range: 'Sales!A1:B5', steps: [{ type: 'explode' }] }]),
      text('Sorry.'),
    ])
    await s.send('Clean it.')
    expect(proposals).toHaveLength(0)
    const first = (bodies[1].messages.at(-1)!.content as Array<{ content: string; is_error: boolean }>)[0]
    expect(first.is_error).toBe(true)
    expect(first.content).toMatch(/^Not proposed: The query cannot run: .*Regoin/)
    const second = (bodies[2].messages.at(-1)!.content as Array<{ content: string }>)[0]
    expect(second.content).toMatch(/"explode" is not a step type/)
    expect(controller.list()).toEqual([])
  })

  it('adds steps to a saved query and reloads it', async () => {
    controller.save({ id: 'q0', name: 'Base', source: { kind: 'range', sheetId: 's1', area: { row: 0, column: 0, rows: 5, columns: 2 } }, steps: [], destination: { kind: 'none' } })
    const { session: s, proposals } = session([
      tools(
        ['a1', 'add_query_steps', { query: 'base', steps: [{ type: 'filter', group: { join: 'and', items: [{ column: 'Revenue', op: 'gte', value: 10 }] } }] }],
        ['a2', 'load_query', { query: 'Base', destination: 'cell', cell: 'Sales!E1' }],
      ),
      text('Done.'),
    ])
    await s.send('Keep the big rows.')
    expect(proposals[0].changes.map((c) => c.summary)).toEqual(['Add 1 step to the query "Base"', 'Load the query "Base" into Sales!E1'])
    expect(proposals[0].changes[0].lines.at(-1)).toBe('Result: 3 rows × 2 columns (Region, Revenue)')
    expect(controller.get('q0')!.steps).toHaveLength(1)
    expect([value('Sales', 'E1'), value('Sales', 'F2'), value('Sales', 'E5')]).toEqual(['Region', 10, null])
  })
})
