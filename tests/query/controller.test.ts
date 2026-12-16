import type { FUniver, Injector, IWorkbookData, Univer } from '@univerjs/presets'
import { ICommandService, IUniverInstanceService } from '@univerjs/presets'
import { afterAll, afterEach, beforeAll, beforeEach, describe, expect, it } from 'vitest'
import type { RefreshedEvent } from '../../src/connections/controller'
import { createRangeTableSql, rangeTable } from '../../src/data/db/range-table'
import { ident, sql } from '../../src/data/db/sql'
import type { QueryBackend } from '../../src/query/backend'
import { tableRows } from '../../src/query/compile'
import { type ConnectionsLike, QueryController } from '../../src/query/controller'
import type { Query } from '../../src/query/model'
import { QueryEditor } from '../../src/query/editor'
import { combineAsNew, combineTargets, mergeReport, refColumns } from '../../src/query/combine'
import { QueryStore, SET_QUERY_MUTATION } from '../../src/query/store'
import { openTestDb, type TestDb } from '../data/helpers'
import { createHeadlessEngine, type HeadlessEngine } from '../parity/engine'
import { describeTable, PEOPLE_FIXTURE, step } from './helpers'

let db: TestDb
beforeAll(async () => {
  db = await openTestDb()
  db.script(PEOPLE_FIXTURE)
})
afterAll(() => db.close())

/** The query backend over the Node DuckDB, recording what it ran. */
function testBackend(log: string[]): QueryBackend {
  const names = new Map<string, string>()
  let seq = 0
  return {
    query: async (_unitId, statement) => db.run(statement),
    dataTable: async (_unitId, tableId) => {
      try {
        return { rows: tableRows(ident(tableId)), columns: describeTable(db, tableId) }
      } catch {
        return `There is no data table "${tableId}".`
      }
    },
    dataTables: async () => [{ id: 'people', name: 'people' }],
    dataTableName: (_unitId, tableId) => tableId,
    cellsTable: async (unitId, key, rows, isDate) => {
      let name = names.get(`${unitId}|${key}`)
      if (!name) names.set(`${unitId}|${key}`, (name = `__query_src_${++seq}`))
      const table = rangeTable(rows, isDate)
      const file = `cells_${seq}_${Date.now()}.csv`
      db.registerText(file, table.csv)
      db.run(createRangeTableSql(ident(name), table, file, true))
      log.push(`read cells ${rows.length - 1} rows`)
      return { rows: tableRows(ident(name)), columns: table.columns }
    },
    saveTable: async (_unitId, name, statement) => {
      db.run(sql`CREATE OR REPLACE TABLE ${ident(name)} AS ${statement}`)
      log.push(`saved ${name}`)
      return { id: `id_${name}`, rowCount: Number(db.run(sql`SELECT count(*) FROM ${ident(name)}`).rows[0][0]) }
    },
  }
}

const workbookData = (): Partial<IWorkbookData> => ({
  id: 'book',
  name: 'Book',
  sheetOrder: ['s1', 's2'],
  sheets: {
    s1: {
      id: 's1', name: 'Data', rowCount: 60, columnCount: 12,
      cellData: {
        0: { 0: { v: 'Region', t: 1 }, 1: { v: 'Units', t: 1 }, 2: { v: 'Rep', t: 1 } },
        1: { 0: { v: 'East', t: 1 }, 1: { v: 5, t: 2 }, 2: { v: ' ann ', t: 1 } },
        2: { 0: { v: 'West', t: 1 }, 1: { v: 7, t: 2 }, 2: { v: 'bob', t: 1 } },
        3: { 0: { v: 'East', t: 1 }, 1: { v: 1, t: 2 }, 2: { v: 'cy', t: 1 } },
      },
    },
    s2: { id: 's2', name: 'Out', rowCount: 50, columnCount: 10 },
  },
})

describe('query controller', () => {
  let engine: HeadlessEngine
  let injector: Injector
  let store: QueryStore
  let controller: QueryController
  let log: string[]
  let confirmAnswer: boolean
  let hook: ((event: RefreshedEvent) => Promise<{ refreshed: number; failed: number }>) | null
  let connectionRefreshes: string[]
  let remoteChanges: string[]

  const cell = (sheet: string, address: string) => engine.univerAPI.getActiveWorkbook()!.getSheetBySheetId(sheet)!.getRange(address).getValue()
  const setCell = (sheet: string, address: string, value: string | number) => engine.univerAPI.getActiveWorkbook()!.getSheetBySheetId(sheet)!.getRange(address).setValue(value)

  const rangeQuery = (patch: Partial<Query> = {}): Query => ({
    id: 'q1', name: 'Clean', source: { kind: 'range', sheetId: 's1', area: { row: 0, column: 0, rows: 4, columns: 3 } },
    steps: [step({ type: 'transform', columns: ['Rep'], op: 'trim' }), step({ type: 'sort', keys: [{ column: 'Units', descending: true }] })],
    destination: { kind: 'sheet', sheetId: 's2', row: 0, column: 0, table: false },
    ...patch,
  })

  beforeEach(() => {
    engine = createHeadlessEngine({ workbook: workbookData() })
    injector = (engine.univerAPI as unknown as { _injector: Injector })._injector
    injector.get(IUniverInstanceService).focusUnit('book')
    store = new QueryStore(injector)
    log = []
    confirmAnswer = true
    hook = null
    connectionRefreshes = []
    remoteChanges = []
    const connections: ConnectionsLike = {
      remoteChange: (unitId, what, id) => remoteChanges.push(`${unitId}/${what}/${id}`),
      store: { list: () => [{ id: 'conn1', name: 'Feed', destination: { kind: 'duckdb' }, tableId: 'people', area: null }] },
      refresh: async (id) => {
        connectionRefreshes.push(id)
        return true
      },
      onRefreshed: (h) => {
        hook = h
        return () => { hook = null }
      },
    }
    const fakeEngine = { univer: { __getInjector: () => injector } as unknown as Univer, univerAPI: engine.univerAPI as unknown as FUniver }
    controller = new QueryController(fakeEngine, store, {
      backend: testBackend(log),
      connections: () => connections,
      confirm: () => confirmAnswer,
      notify: () => {},
      now: () => new Date('2026-12-10T12:00:00Z'),
    })
  })

  afterEach(() => {
    controller.dispose()
    store.dispose()
    engine.dispose()
  })

  it('saves queries as undoable resource mutations', async () => {
    expect(controller.save(rangeQuery())).toBeNull()
    expect(store.list('book').map((q) => q.name)).toEqual(['Clean'])
    controller.save({ ...rangeQuery(), name: 'Renamed', steps: [] })
    expect(store.query('book', 'q1')).toMatchObject({ name: 'Renamed', steps: [] })
    await engine.univerAPI.undo()
    expect(store.query('book', 'q1')?.name).toBe('Clean')
    expect(store.query('book', 'q1')?.steps).toHaveLength(2)
    await engine.univerAPI.undo()
    expect(store.list('book')).toEqual([])
    await engine.univerAPI.redo()
    expect(store.query('book', 'q1')?.name).toBe('Clean')
    const saved = engine.univerAPI.getActiveWorkbook()!.save()
    expect(JSON.parse(saved.resources!.find((r) => r.name === 'SHEET_QUERIES_PLUGIN')!.data).queries[0]).toMatchObject({ id: 'q1', name: 'Clean' })
    expect(controller.save({ ...rangeQuery({ id: 'q2' }) })).toMatch(/already a query named "Clean"/)
    expect(controller.save({ ...rangeQuery({ id: 'q2', name: 'X', destination: { kind: 'duckdb', table: 'bad name' } }) })).toMatch(/letters, digits/)
  })

  it('tells the connections feature when a collaborator changes what a query runs (not its status)', () => {
    const commands = injector.get(ICommandService)
    controller.save(rangeQuery())
    expect(remoteChanges).toEqual([])
    commands.syncExecuteCommand(SET_QUERY_MUTATION, { unitId: 'book', id: 'q1', query: { ...store.query('book', 'q1')!, rowCount: 3, lastRefreshed: 'x' } }, { fromCollab: true })
    expect(remoteChanges).toEqual([])
    commands.syncExecuteCommand(SET_QUERY_MUTATION, { unitId: 'book', id: 'q1', query: { ...rangeQuery(), steps: [] } }, { fromCollab: true })
    expect(remoteChanges).toEqual(['book/query/q1'])
  })

  it('previews the rows at any step from cells', async () => {
    const query = rangeQuery()
    const source = await controller.preview(query, -1)
    expect(source.columns.map((c) => `${c.name}:${c.type}`)).toEqual(['Region:VARCHAR', 'Units:DOUBLE', 'Rep:VARCHAR'])
    expect(source.rows).toEqual([['East', 5, ' ann '], ['West', 7, 'bob'], ['East', 1, 'cy']])
    const last = await controller.preview(query)
    expect(last.rows).toEqual([['West', 7, 'bob'], ['East', 5, 'ann'], ['East', 1, 'cy']])
    expect(await controller.count(last.compiled, 1)).toBe(3)
    // Source rows are read once and reused until asked to read them again.
    expect(log.filter((l) => l.startsWith('read cells'))).toHaveLength(1)
    setCell('s1', 'B4', 100)
    expect((await controller.preview(query)).rows[0]).toEqual(['West', 7, 'bob'])
    expect((await controller.preview(query, 1, { fresh: true })).rows[0]).toEqual(['East', 100, 'cy'])
  })

  it('loads into cells as one undo step and clears the old area on the next refresh', async () => {
    controller.save(rangeQuery())
    expect(await controller.refresh('q1')).toBe(true)
    expect([cell('s2', 'A1'), cell('s2', 'B1'), cell('s2', 'A2'), cell('s2', 'B2'), cell('s2', 'C3')]).toEqual(['Region', 'Units', 'West', 7, 'ann'])
    expect(store.query('book', 'q1')).toMatchObject({ rowCount: 3, lastError: null, area: { sheetId: 's2', row: 0, column: 0, rows: 4, columns: 3 } })
    // Fewer rows and columns next time: the rest of the old area is cleared.
    controller.save({ ...rangeQuery(), steps: [...rangeQuery().steps, step({ type: 'keepRows', mode: 'top', count: 1 }), step({ type: 'keepColumns', columns: ['Rep'] })] })
    setCell('s2', 'F9', 'keep')
    expect(await controller.refresh('q1')).toBe(true)
    expect([cell('s2', 'A1'), cell('s2', 'A2'), cell('s2', 'A3'), cell('s2', 'B1'), cell('s2', 'C3'), cell('s2', 'F9')]).toEqual(['Rep', 'bob', null, null, null, 'keep'])
    await engine.univerAPI.undo()
    expect([cell('s2', 'A1'), cell('s2', 'C3')]).toEqual(['Region', 'ann'])
    expect(store.query('book', 'q1')?.area?.columns).toBe(3)
  })

  it('asks before overwriting other cells', async () => {
    controller.save(rangeQuery())
    setCell('s2', 'B2', 'mine')
    confirmAnswer = false
    expect(await controller.refresh('q1', { interactive: true })).toBe(false)
    expect(cell('s2', 'B2')).toBe('mine')
    expect(store.query('book', 'q1')?.lastError).toMatch(/overwritten other cells/)
    expect(await controller.refresh('q1', { interactive: false })).toBe(false)
    expect(store.query('book', 'q1')?.lastError).toMatch(/would overwrite 1 cell/)
  })

  it('loads into DuckDB and as connection only', async () => {
    controller.save(rangeQuery({ destination: { kind: 'duckdb', table: 'clean_reps' } }))
    expect(await controller.refresh('q1')).toBe(true)
    expect(db.run(sql`SELECT * FROM clean_reps`).rows).toEqual([['West', 7, 'bob'], ['East', 5, 'ann'], ['East', 1, 'cy']])
    expect(store.query('book', 'q1')).toMatchObject({ tableId: 'id_clean_reps', rowCount: 3 })
    controller.save(rangeQuery({ id: 'q2', name: 'Only', destination: { kind: 'none' } }))
    expect(await controller.refresh('q2')).toBe(true)
    expect(store.query('book', 'q2')?.rowCount).toBe(3)
    expect(cell('s2', 'A1')).toBeNull()
  })

  it('records a step error instead of loading', async () => {
    controller.save(rangeQuery({ steps: [step({ type: 'keepColumns', columns: ['Nope'] }, 'Pick')] }))
    expect(await controller.refresh('q1')).toBe(false)
    expect(store.query('book', 'q1')?.lastError).toBe('Pick: Column "Nope" not found.')
    expect(cell('s2', 'A1')).toBeNull()
  })

  it('refreshes the connection a query reads first, and dependents after it, in order', async () => {
    const order: string[] = []
    const base: Query = { id: 'base', name: 'Base', source: { kind: 'connection', connectionId: 'conn1' }, steps: [step({ type: 'keepColumns', columns: ['id', 'city'] })], destination: { kind: 'none' } }
    const mid: Query = { id: 'mid', name: 'Mid', source: { kind: 'query', queryId: 'base' }, steps: [step({ type: 'keepRows', mode: 'top', count: 2 })], destination: { kind: 'duckdb', table: 'mid_out' } }
    const top: Query = { id: 'top', name: 'Top', source: { kind: 'data-table', tableId: 'people' }, steps: [step({ type: 'keepColumns', columns: ['id'] }), step({ type: 'append', queryIds: ['mid'] })], destination: { kind: 'duckdb', table: 'top_out' } }
    const other: Query = { id: 'other', name: 'Other', source: { kind: 'data-table', tableId: 'people' }, steps: [], destination: { kind: 'none' } }
    for (const q of [top, mid, base, other]) expect(controller.save(q)).toBeNull()
    store.subscribe((event) => {
      if (event.type === 'changed') {
        const q = store.query('book', event.id)
        if (q?.lastRefreshed && !order.includes(event.id)) order.push(event.id)
      }
    })
    expect(await controller.refresh('base')).toBe(true)
    expect(connectionRefreshes).toEqual(['conn1'])
    expect(order).toEqual(['base', 'mid', 'top'])
    expect(db.run(sql`SELECT * FROM top_out`).rows).toEqual([[1, null], [2, null], [3, null], [4, null], [5, null], [1, 'Paris'], [2, 'london']])

    // A connection refresh re-runs the queries that read it (here through references), once each.
    order.length = 0
    log.length = 0
    for (const id of ['base', 'mid', 'top']) store.update('book', id, { lastRefreshed: null }, { undoable: false })
    const result = await hook!({ unitId: 'book', connectionIds: ['conn1'], all: false, interactive: false })
    expect(result).toEqual({ refreshed: 3, failed: 0 })
    expect(order).toEqual(['base', 'mid', 'top'])
    expect(log).toEqual(['saved mid_out', 'saved top_out'])

    // Refresh All covers every query.
    const all = await hook!({ unitId: 'book', connectionIds: [], all: true, interactive: false })
    expect(all.refreshed).toBe(4)
  })

  it('refuses circles of references and reports them on refresh', async () => {
    const a: Query = { id: 'a', name: 'A', source: { kind: 'data-table', tableId: 'people' }, steps: [], destination: { kind: 'none' } }
    const b: Query = { id: 'b', name: 'B', source: { kind: 'query', queryId: 'a' }, steps: [], destination: { kind: 'none' } }
    controller.save(a)
    controller.save(b)
    expect(controller.save({ ...a, steps: [step({ type: 'append', queryIds: ['b'] })] })).toMatch(/refer to itself/)
    // A file could still contain one: refresh refuses it with a message instead of hanging.
    store.set('book', 'a', { ...a, steps: [step({ type: 'append', queryIds: ['b'] })] })
    const result = await controller.refreshAll({ interactive: false })
    expect(result).toEqual({ refreshed: 0, failed: 2 })
    expect(store.query('book', 'a')?.lastError).toMatch(/circle/)
  })

  it('will not delete a query other queries use; duplicates and references', async () => {
    controller.save(rangeQuery())
    const ref = controller.reference('q1')!
    expect(ref.source).toEqual({ kind: 'query', queryId: 'q1' })
    expect(ref.name).toBe('Clean (2)')
    expect(controller.remove('q1')).toMatch(/used by "Clean \(2\)"/)
    const copy = controller.duplicate('q1')!
    expect(copy.steps.map((s) => s.type)).toEqual(['transform', 'sort'])
    expect(copy.steps[0].id).not.toBe(rangeQuery().steps[0].id)
    expect(controller.remove(ref.id)).toBeNull()
    expect(controller.remove('q1')).toBeNull()
    await engine.univerAPI.undo()
    expect(store.query('book', 'q1')).not.toBeNull()
  })

  it('makes a source from the selection: a single cell grows to its block', () => {
    const sheet = engine.univerAPI.getActiveWorkbook()!.getSheetBySheetId('s1')!
    engine.univerAPI.getActiveWorkbook()!.setActiveSheet(sheet)
    sheet.getRange('B3').activate()
    expect(controller.selectionSource()).toEqual({ kind: 'range', sheetId: 's1', area: { row: 0, column: 0, rows: 4, columns: 3 } })
  })

  it('merges a range query with a data table: match report, undoable save, refresh after the source cells change', async () => {
    // Data!A1:C4 (Region, Units, Rep) merged with people on Rep = name (ignoring case and spaces).
    const merged = rangeQuery({
      steps: [step({ type: 'merge', queryId: '@data-table:people', join: 'left', keys: [{ left: 'Rep', right: 'name' }], expand: ['city'], match: { ignoreCase: true, trim: true } })],
    })
    expect(controller.refName('@data-table:people')).toBe('people')
    expect((await refColumns(controller, '@data-table:people')).map((c) => c.name)).toEqual(['id', 'name', 'city', 'amount', 'joined', 'code'])
    expect((await combineTargets(controller, 'q1')).map((t) => `${t.group}:${t.name}`)).toEqual(['Data tables:people', 'Connections:Feed'])
    const compiled = await controller.compile(merged)
    expect(await mergeReport(controller, compiled, 0)).toEqual({ leftRows: 3, leftMatched: 2, rightRows: 5, rightMatched: 3, fuzzy: null })
    expect(controller.save(merged)).toBeNull()
    expect(await controller.refresh('q1')).toBe(true)
    expect([0, 1, 2, 3, 4].map((r) => [cell('s2', `A${r + 1}`), cell('s2', `C${r + 1}`), cell('s2', `D${r + 1}`)])).toEqual([
      ['Region', 'Rep', 'city'], ['East', ' ann ', 'Paris'], ['West', 'bob', 'london'], ['West', 'bob', 'london'], ['East', 'cy', null],
    ])
    // The source changes: a refresh reads it again.
    setCell('s1', 'C4', 'CARA')
    expect(await controller.refresh('q1')).toBe(true)
    expect(cell('s2', 'D5')).toBe('Berlin')
    // Saving the step was one undo step.
    controller.save({ ...merged, steps: [] })
    await engine.univerAPI.undo()
    expect(store.query('book', 'q1')?.steps.map((s) => s.type)).toEqual(['merge'])
  })

  it('Merge as New / Append as New open a new query on the first table with the form open', () => {
    const opened: Array<{ draft: Query; isNew: boolean; form?: string }> = []
    const withEditor = new QueryController({ univer: { __getInjector: () => injector } as unknown as Univer, univerAPI: engine.univerAPI as unknown as FUniver }, store, {
      backend: testBackend(log),
      openEditor: (draft, isNew, form) => opened.push({ draft, isNew, form }),
    })
    controller.save(rangeQuery())
    expect(combineAsNew(withEditor, 'merge', 'q1')!.name).toBe('Merge1')
    expect(combineAsNew(withEditor, 'append', '@data-table:people')!.source).toEqual({ kind: 'data-table', tableId: 'people' })
    expect(combineAsNew(withEditor, 'merge', 'missing')).toBeNull()
    expect(opened.map((o) => [o.draft.source, o.isNew, o.form])).toEqual([[{ kind: 'query', queryId: 'q1' }, true, 'merge'], [{ kind: 'data-table', tableId: 'people' }, true, 'append']])
    // Nothing is saved until the editor saves it.
    expect(store.list('book').map((q) => q.id)).toEqual(['q1'])
    withEditor.dispose()
  })

  it('the editor previews what a merge would match, and reports it when the merge step is selected', async () => {
    const editor = new QueryEditor(controller, rangeQuery({ steps: [] }), true, () => {})
    await editor.refreshPreview(false)
    const body = { type: 'merge' as const, queryId: '@data-table:people', join: 'inner' as const, keys: [{ left: 'Rep', right: 'name' }], expand: [], match: { fuzzy: { threshold: 0.55 } } }
    const report = await editor.previewMerge(body)
    expect(report).toMatchObject({ leftRows: 3, leftMatched: 3, fuzzy: { total: 1, pairs: [{ left: 'cy', right: 'Cara' }] } })
    expect(editor.state.draft.steps).toEqual([])
    expect(await editor.previewMerge({ ...body, keys: [{ left: 'Nope', right: 'name' }] })).toMatch(/Column "Nope" not found/)
    editor.addStep(body)
    await editor.refreshPreview(false)
    expect(editor.state.mergeReport).toMatchObject({ leftMatched: 3 })
    editor.close()
  })
})
