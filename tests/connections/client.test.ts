import type { FUniver, Injector, IWorkbookData, Univer } from '@univerjs/presets'
import { CommandType, ICommandService, IUniverInstanceService } from '@univerjs/presets'
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest'
import type { FetchedTable } from '../../src/connections/client'
import { ConnectionsController } from '../../src/connections/controller'
import { cellOf, serialFromIso, tableToCsv, withColumnTypes } from '../../src/connections/convert'
import { type Connection, fetchRequestOf, readResource, settingsProblem, suggestName } from '../../src/connections/model'
import { backoffDelay, RefreshScheduler, type SchedulerHost } from '../../src/connections/scheduler'
import { ConnectionStore, SET_CONNECTION_MUTATION } from '../../src/connections/store'
import { createHeadlessEngine, type HeadlessEngine } from '../parity/engine'

const workbookData = (): Partial<IWorkbookData> => ({
  id: 'book',
  name: 'Book',
  sheetOrder: ['s1', 's2'],
  sheets: {
    s1: { id: 's1', name: 'Data', rowCount: 50, columnCount: 10 },
    s2: { id: 's2', name: 'Other', rowCount: 50, columnCount: 10 },
  },
})

const csvConnection = (patch: Partial<Connection> = {}): Connection => ({
  id: 'c1',
  name: 'Sales',
  kind: 'url-csv',
  settings: { url: 'https://example.com/sales.csv' },
  destination: { kind: 'sheet', sheetId: 's1', row: 1, column: 1, table: false },
  refresh: { mode: 'manual' },
  ...patch,
})

function respond(table: FetchedTable | { error: string; status?: number }): Response {
  if ('error' in table) return new Response(JSON.stringify({ ok: false, error: { code: 'upstream', message: table.error } }), { status: table.status ?? 502, headers: { 'content-type': 'application/json' } })
  return new Response(JSON.stringify({ ok: true, ...table }), { status: 200, headers: { 'content-type': 'application/json' } })
}

describe('connection model', () => {
  it('reads stored connections, dropping damaged entries and duplicates', () => {
    const resource = readResource({
      version: 1,
      connections: [
        csvConnection({ refresh: { mode: 'interval', minutes: 0.2 }, columnTypes: { a: 'number', b: 'nonsense' as never } }),
        csvConnection(),
        { id: 'x', kind: 'ftp' },
        null,
        { id: 'p', kind: 'postgres', settings: { source: 'warehouse', sql: 'select 1', params: [1, 'a', null, { bad: 1 }] }, destination: { kind: 'duckdb', table: 'sales' } },
      ],
    })
    expect(resource.connections.map((c) => c.id)).toEqual(['c1', 'p'])
    expect(resource.connections[0].refresh).toEqual({ mode: 'interval', minutes: 1 })
    expect(resource.connections[0].columnTypes).toEqual({ a: 'number' })
    expect(resource.connections[1].settings.params).toEqual([1, 'a', null, '[object Object]'])
    expect(resource.connections[1].destination).toEqual({ kind: 'duckdb', table: 'sales' })
    expect(readResource('garbage')).toEqual({ version: 1, connections: [] })
  })

  it('builds server requests without anything secret, and names connections', () => {
    expect(fetchRequestOf(csvConnection({ settings: { url: 'https://x/a.csv', csv: { delimiter: ';', header: false } } }), 100)).toEqual({ kind: 'url-csv', url: 'https://x/a.csv', csv: { delimiter: ';', header: false }, maxRows: 100 })
    expect(fetchRequestOf({ kind: 'rest', settings: { source: 'crm', path: '/orders', jsonPath: 'data' } })).toEqual({ kind: 'rest', source: 'crm', path: '/orders', method: 'GET', format: 'json', jsonPath: 'data' })
    expect(fetchRequestOf({ kind: 'postgres', settings: { source: 'wh', sql: 'select $1', params: [3] } })).toEqual({ kind: 'postgres', source: 'wh', sql: 'select $1', params: [3] })
    expect(suggestName('url-csv', { url: 'https://example.com/data/sales%202024.csv' })).toBe('sales 2024')
    expect(settingsProblem('url-csv', { url: 'https://u:p@x.example/a.csv' })).toMatch(/credentials/)
    expect(settingsProblem('url-csv', { url: 'file:///etc/passwd' })).toMatch(/http/)
    expect(settingsProblem('postgres', { source: 'wh' })).toMatch(/query/)
  })

  it('converts values: date serials, chosen types, CSV for DuckDB', () => {
    expect(serialFromIso('1900-01-01')).toBe(2) // Excel's 1900 leap-year quirk is not reproduced for dates after Feb 1900
    expect(serialFromIso('2024-01-01')).toBe(45292)
    expect(serialFromIso('2024-01-01T12:00:00')).toBe(45292.5)
    expect(cellOf('2024-01-01', 'date')).toEqual({ v: 45292, t: 2, pattern: 'yyyy-mm-dd' })
    expect(cellOf(true, 'boolean')).toEqual({ v: 1, t: 3 })
    expect(cellOf('n/a', 'number')).toEqual({ v: 'n/a', t: 1 })
    const typed = withColumnTypes({ columns: [{ name: 'code', type: 'number' }], rows: [[7], [12]], truncated: false }, { code: 'text' })
    expect(typed).toEqual({ columns: [{ name: 'code', type: 'text' }], rows: [['7'], ['12']], truncated: false })
    expect(tableToCsv({ columns: [{ name: 'a,b', type: 'text' }, { name: 'ok', type: 'boolean' }], rows: [['x"y', true], [null, false]], truncated: false })).toBe('"a,b",ok\n"x""y",true\n,false\n')
  })
})

describe('connection store and refresh into cells', () => {
  let engine: HeadlessEngine
  let injector: Injector
  let store: ConnectionStore
  let controller: ConnectionsController
  let dirty: boolean
  let off: { dispose(): void }
  let answers: Array<FetchedTable | { error: string }>
  let confirmAnswer: boolean
  let confirms: string[]
  let requests: unknown[]

  const cell = (sheet: string, address: string) => engine.univerAPI.getActiveWorkbook()!.getSheetBySheetId(sheet)!.getRange(address).getValue()
  const setCell = (sheet: string, address: string, value: string | number) => engine.univerAPI.getActiveWorkbook()!.getSheetBySheetId(sheet)!.getRange(address).setValue(value)

  beforeEach(() => {
    engine = createHeadlessEngine({ workbook: workbookData() })
    injector = (engine.univerAPI as unknown as { _injector: Injector })._injector
    injector.get(IUniverInstanceService).focusUnit('book')
    store = new ConnectionStore(injector)
    answers = []
    requests = []
    confirms = []
    confirmAnswer = true
    const fetchImpl = (async (_url: string, init?: RequestInit) => {
      requests.push(JSON.parse(String(init?.body ?? 'null')))
      const next = answers.shift()
      if (!next) throw new Error('no answer queued')
      return respond(next)
    }) as unknown as typeof fetch
    const fakeEngine = { univer: { __getInjector: () => injector } as unknown as Univer, univerAPI: engine.univerAPI as unknown as FUniver }
    controller = new ConnectionsController(fakeEngine, store, {
      fetchImpl,
      confirm: (message) => {
        confirms.push(message)
        return confirmAnswer
      },
      notify: () => {},
      now: () => new Date('2026-12-10T12:00:00Z'),
      schedulerHost: (refresh) => ({ refresh, now: () => 0, setTimeout: () => 0, clearTimeout: () => {}, visible: () => true, onVisibilityChange: () => () => {} }),
    })
    dirty = false
    const api = engine.univerAPI
    off = api.addEvent(api.Event.CommandExecuted, ({ type, params, options }) => {
      if (type !== CommandType.MUTATION || options?.onlyLocal) return
      if ((params as { unitId?: string } | undefined)?.unitId === 'book') dirty = true
    })
  })

  afterEach(() => {
    off.dispose()
    controller.dispose()
    store.dispose()
    engine.dispose()
  })

  it('saves connections as undoable mutations that mark the workbook unsaved', async () => {
    expect(controller.save(csvConnection())).toBeNull()
    expect(dirty).toBe(true)
    expect(store.list('book').map((c) => c.name)).toEqual(['Sales'])
    controller.save({ ...csvConnection(), name: 'Renamed' })
    expect(store.connection('book', 'c1')?.name).toBe('Renamed')
    await engine.univerAPI.undo()
    expect(store.connection('book', 'c1')?.name).toBe('Sales')
    await engine.univerAPI.undo()
    expect(store.list('book')).toEqual([])
    await engine.univerAPI.redo()
    expect(store.connection('book', 'c1')?.name).toBe('Sales')
    controller.remove('c1')
    expect(store.list('book')).toEqual([])
    await engine.univerAPI.undo()
    expect(store.list('book')).toHaveLength(1)
    expect(controller.save({ ...csvConnection(), settings: { url: '' } })).toMatch(/URL/)
  })

  it('round-trips through the workbook snapshot', () => {
    controller.save(csvConnection())
    const saved = engine.univerAPI.getActiveWorkbook()!.save()
    const resource = saved.resources?.find((r) => r.name === 'SHEET_CONNECTIONS_PLUGIN')
    expect(JSON.parse(resource!.data).connections[0]).toMatchObject({ id: 'c1', name: 'Sales' })
  })

  it('writes the result with a header, typed values and date formats, as one undo step', async () => {
    controller.save(csvConnection())
    answers.push({ columns: [{ name: 'Region', type: 'text' }, { name: 'Amount', type: 'number' }, { name: 'Day', type: 'date' }, { name: 'Paid', type: 'boolean' }], rows: [['North', 10.5, '2024-01-01', true], ['South', null, '2024-01-02', false]], truncated: false })
    expect(await controller.refresh('c1')).toBe(true)
    expect(requests[0]).toEqual({ kind: 'url-csv', url: 'https://example.com/sales.csv' })
    expect(cell('s1', 'B2')).toBe('Region')
    expect(cell('s1', 'C3')).toBe(10.5)
    expect(cell('s1', 'D3')).toBe(45292)
    const sheet = engine.univerAPI.getActiveWorkbook()!.getSheetBySheetId('s1')!
    expect(sheet.getRange('D3').getCellStyleData()?.n?.pattern).toBe('yyyy-mm-dd')
    expect(sheet.getRange('B2').getCellStyleData()?.bl).toBe(1)
    expect(cell('s1', 'C4')).toBeNull()
    const saved = store.connection('book', 'c1')!
    expect(saved).toMatchObject({ rowCount: 2, lastError: null, lastRefreshed: '2026-12-10T12:00:00.000Z', area: { sheetId: 's1', row: 1, column: 1, rows: 3, columns: 4 } })
    await engine.univerAPI.undo()
    expect(cell('s1', 'B2')).toBeNull()
    expect(store.connection('book', 'c1')?.area).toBeUndefined()
    await engine.univerAPI.redo()
    expect(cell('s1', 'B2')).toBe('Region')
    expect(store.connection('book', 'c1')?.rowCount).toBe(2)
  })

  it('clears the previous result where the new one is smaller and touches nothing else', async () => {
    controller.save(csvConnection())
    setCell('s1', 'A1', 'keep left-top')
    setCell('s1', 'G9', 'keep far')
    answers.push({ columns: [{ name: 'a', type: 'number' }, { name: 'b', type: 'number' }, { name: 'c', type: 'number' }], rows: [[1, 2, 3], [4, 5, 6], [7, 8, 9]], truncated: false })
    await controller.refresh('c1')
    expect(cell('s1', 'D5')).toBe(9)
    answers.push({ columns: [{ name: 'a', type: 'number' }], rows: [[100]], truncated: false })
    await controller.refresh('c1')
    expect(cell('s1', 'B3')).toBe(100)
    for (const gone of ['C2', 'D2', 'B4', 'B5', 'C3', 'D5']) expect(cell('s1', gone), gone).toBeNull()
    expect(cell('s1', 'A1')).toBe('keep left-top')
    expect(cell('s1', 'G9')).toBe('keep far')
    expect(store.connection('book', 'c1')?.area).toMatchObject({ rows: 2, columns: 1 })
    await engine.univerAPI.undo()
    expect(cell('s1', 'D5')).toBe(9)
  })

  it('asks before overwriting other cells, and leaves everything alone when declined', async () => {
    controller.save(csvConnection())
    setCell('s1', 'C3', 'mine')
    answers.push({ columns: [{ name: 'a', type: 'number' }, { name: 'b', type: 'number' }], rows: [[1, 2]], truncated: false })
    confirmAnswer = false
    expect(await controller.refresh('c1', { interactive: true })).toBe(false)
    expect(confirms[0]).toMatch(/overwrite 1 cell .*C3/)
    expect(cell('s1', 'C3')).toBe('mine')
    expect(cell('s1', 'B2')).toBeNull()
    // A timed refresh never overwrites: it records why instead.
    answers.push({ columns: [{ name: 'a', type: 'number' }, { name: 'b', type: 'number' }], rows: [[1, 2]], truncated: false })
    expect(await controller.refresh('c1', { interactive: false })).toBe(false)
    expect(store.connection('book', 'c1')?.lastError).toMatch(/would overwrite 1 cell/)
    expect(cell('s1', 'C3')).toBe('mine')
    // Confirmed: written.
    confirmAnswer = true
    answers.push({ columns: [{ name: 'a', type: 'number' }, { name: 'b', type: 'number' }], rows: [[1, 2]], truncated: false })
    expect(await controller.refresh('c1', { interactive: true })).toBe(true)
    expect(cell('s1', 'C3')).toBe(2)
    // Its own cells are not "other" cells on the next refresh.
    confirms.length = 0
    answers.push({ columns: [{ name: 'a', type: 'number' }, { name: 'b', type: 'number' }], rows: [[3, 4]], truncated: false })
    expect(await controller.refresh('c1', { interactive: true })).toBe(true)
    expect(confirms).toEqual([])
  })

  it('grows the sheet for a large result', async () => {
    controller.save(csvConnection())
    answers.push({ columns: [{ name: 'n', type: 'number' }], rows: Array.from({ length: 120 }, (_, i) => [i]), truncated: false })
    await controller.refresh('c1')
    expect(cell('s1', 'B122')).toBe(119)
    expect(engine.univerAPI.getActiveWorkbook()!.getSheetBySheetId('s1')!.getMaxRows()).toBeGreaterThanOrEqual(122)
  })

  it('records errors without an undo step, keeps the cells, and shares a refresh already running', async () => {
    controller.save(csvConnection())
    answers.push({ columns: [{ name: 'a', type: 'number' }], rows: [[1]], truncated: false })
    await controller.refresh('c1')
    answers.push({ error: 'The server answered 404 Not Found.' })
    expect(await controller.refresh('c1')).toBe(false)
    expect(store.connection('book', 'c1')?.lastError).toBe('The server answered 404 Not Found.')
    expect(cell('s1', 'B3')).toBe(1)
    answers.push({ columns: [{ name: 'a', type: 'number' }], rows: [[2]], truncated: false })
    const first = controller.refresh('c1')
    const second = controller.refresh('c1')
    expect(second).toBe(first)
    await first
    expect(requests).toHaveLength(3)
    expect(store.connection('book', 'c1')?.lastError).toBeNull()
  })

  it('applies the column types chosen in the preview', async () => {
    controller.save(csvConnection({ columnTypes: { code: 'text' } }))
    answers.push({ columns: [{ name: 'code', type: 'number' }], rows: [[7]], truncated: false })
    await controller.refresh('c1')
    expect(cell('s1', 'B3')).toBe('7')
  })

  it('moves the result to another sheet, clearing the old place', async () => {
    controller.save(csvConnection())
    answers.push({ columns: [{ name: 'a', type: 'number' }], rows: [[1]], truncated: false })
    await controller.refresh('c1')
    controller.save({ ...store.connection('book', 'c1')!, destination: { kind: 'sheet', sheetId: 's2', row: 0, column: 0, table: false } })
    answers.push({ columns: [{ name: 'a', type: 'number' }], rows: [[2]], truncated: false })
    await controller.refresh('c1')
    expect(cell('s1', 'B2')).toBeNull()
    expect(cell('s2', 'A2')).toBe(2)
  })

  it('loads into DuckDB through the data feature', async () => {
    const imported: Array<{ name?: string; replaceId?: string; text: string }> = []
    const duck = {
      importFile: async (file: File, options: { name?: string; replaceId?: string }) => {
        imported.push({ ...options, text: await file.text() })
        return { id: 'tbl-1', name: options.name ?? 'x', rowCount: 1 }
      },
      table: (id: string) => (id === 'tbl-1' ? { id, name: 'sales' } : null),
    }
    const fakeEngine = { univer: { __getInjector: () => injector } as unknown as Univer, univerAPI: engine.univerAPI as unknown as FUniver }
    const duckController = new ConnectionsController(fakeEngine, store, {
      fetchImpl: (async () => respond({ columns: [{ name: 'day', type: 'date' }, { name: 'n', type: 'number' }], rows: [['2024-01-01', 5]], truncated: false })) as unknown as typeof fetch,
      duckdb: async () => duck,
      notify: () => {},
      schedulerHost: (refresh) => ({ refresh, now: () => 0, setTimeout: () => 0, clearTimeout: () => {}, visible: () => true, onVisibilityChange: () => () => {} }),
    })
    duckController.save(csvConnection({ destination: { kind: 'duckdb', table: 'sales' } }))
    expect(await duckController.refresh('c1')).toBe(true)
    expect(await duckController.refresh('c1')).toBe(true)
    expect(imported[0]).toEqual({ name: 'sales', replaceId: undefined, format: 'csv', text: 'day,n\n2024-01-01,5\n' })
    expect(imported[1].replaceId).toBe('tbl-1')
    expect(store.connection('book', 'c1')).toMatchObject({ tableId: 'tbl-1', rowCount: 1 })
    expect(cell('s1', 'B2')).toBeNull()
    duckController.dispose()
  })

  it('a collaborator\'s new or changed connection resets refresh consent and never runs before the owner approves it', async () => {
    const remote = (connection: Connection) => injector.get(ICommandService).syncExecuteCommand(SET_CONNECTION_MUTATION, { unitId: 'book', id: connection.id, connection }, { fromCollab: true })
    // The owner's own timed connection: allowed, scheduled.
    controller.save(csvConnection({ refresh: { mode: 'interval', minutes: 5 } }))
    expect(controller.awaitingConsent()).toBe(false)
    expect(Object.keys(controller.schedule())).toEqual(['c1'])

    // A refresh status written by a collaborator's copy is not a change that needs approval.
    remote({ ...store.connection('book', 'c1')!, lastRefreshed: '2026-12-10T11:00:00Z', rowCount: 3 })
    expect(controller.awaitingConsent()).toBe(false)

    // A collaborator points it somewhere else: paused, and it waits for approval.
    remote(csvConnection({ refresh: { mode: 'interval', minutes: 5 }, settings: { url: 'https://example.com/elsewhere.csv' } }))
    expect(controller.awaitingConsent()).toBe(true)
    expect(controller.schedule()).toEqual({})
    expect(controller.needsApproval('c1')).toBe(true)
    expect(await controller.refresh('c1')).toBe(false)
    expect(requests).toEqual([])

    // Refreshing it by hand asks first; declining runs nothing.
    confirmAnswer = false
    expect(await controller.refresh('c1', { interactive: true })).toBe(false)
    expect(confirms.at(-1)).toMatch(/changed by someone else/)
    expect(requests).toEqual([])
    confirmAnswer = true
    answers.push({ columns: [{ name: 'a', type: 'number' }], rows: [[1]], truncated: false })
    expect(await controller.refresh('c1', { interactive: true })).toBe(true)
    expect(controller.needsApproval('c1')).toBe(false)

    // A new connection from a collaborator, then Allow refresh: everything runs again.
    remote(csvConnection({ id: 'c2', name: 'Theirs', refresh: { mode: 'interval', minutes: 5 }, destination: { kind: 'sheet', sheetId: 's2', row: 0, column: 0, table: false } }))
    expect(controller.needsApproval('c2')).toBe(true)
    controller.allowAutomatic()
    expect(controller.needsApproval('c2')).toBe(false)
    expect(Object.keys(controller.schedule()).sort()).toEqual(['c1', 'c2'])

    // A collaborator's query change (src/query calls this) pauses automatic refresh too.
    controller.remoteChange('book', 'query', 'q1')
    expect(controller.awaitingConsent()).toBe(true)
    expect(controller.schedule()).toEqual({})
  })
})

describe('timed refresh', () => {
  function host(refresh: (id: string) => Promise<boolean>) {
    let hidden = false
    let onChange: (() => void) | null = null
    const h: SchedulerHost = {
      refresh,
      now: () => Date.now(),
      setTimeout: (fn, ms) => setTimeout(fn, ms),
      clearTimeout: (handle) => clearTimeout(handle as ReturnType<typeof setTimeout>),
      visible: () => !hidden,
      onVisibilityChange: (fn) => {
        onChange = fn
        return () => (onChange = null)
      },
    }
    return { host: h, setHidden: (value: boolean) => { hidden = value; onChange?.() } }
  }

  beforeEach(() => {
    vi.useFakeTimers()
    vi.setSystemTime(0)
  })
  afterEach(() => vi.useRealTimers())

  it('refreshes every N minutes', async () => {
    const calls: number[] = []
    const { host: h } = host(async () => (calls.push(Date.now()), true))
    const scheduler = new RefreshScheduler(h)
    scheduler.setItems([{ id: 'a', minutes: 5 }])
    await vi.advanceTimersByTimeAsync(4 * 60_000)
    expect(calls).toEqual([])
    await vi.advanceTimersByTimeAsync(60_000)
    expect(calls).toEqual([300_000])
    await vi.advanceTimersByTimeAsync(10 * 60_000)
    expect(calls).toEqual([300_000, 600_000, 900_000])
    scheduler.setItems([])
    await vi.advanceTimersByTimeAsync(60 * 60_000)
    expect(calls).toHaveLength(3)
    scheduler.dispose()
  })

  it('never overlaps a slow refresh and counts the next one from when it finished', async () => {
    let starts = 0
    let finish: ((ok: boolean) => void) | null = null
    const { host: h } = host(() => new Promise<boolean>((resolve) => {
      starts++
      finish = resolve
    }))
    const scheduler = new RefreshScheduler(h)
    scheduler.setItems([{ id: 'a', minutes: 1 }])
    await vi.advanceTimersByTimeAsync(60_000)
    expect(starts).toBe(1)
    await vi.advanceTimersByTimeAsync(5 * 60_000) // still running
    expect(starts).toBe(1)
    finish!(true)
    await vi.advanceTimersByTimeAsync(59_000)
    expect(starts).toBe(1)
    await vi.advanceTimersByTimeAsync(1_000)
    expect(starts).toBe(2)
    scheduler.dispose()
  })

  it('pauses while the tab is hidden and catches up when it is shown', async () => {
    const calls: number[] = []
    const { host: h, setHidden } = host(async () => (calls.push(Date.now()), true))
    const scheduler = new RefreshScheduler(h)
    scheduler.setItems([{ id: 'a', minutes: 2 }])
    setHidden(true)
    await vi.advanceTimersByTimeAsync(10 * 60_000)
    expect(calls).toEqual([])
    setHidden(false)
    await vi.advanceTimersByTimeAsync(0)
    expect(calls).toEqual([600_000])
    scheduler.dispose()
  })

  it('backs off after errors and resets after a success', async () => {
    expect(backoffDelay(5, 0)).toBe(300_000)
    expect(backoffDelay(5, 1)).toBe(600_000)
    expect(backoffDelay(5, 3)).toBe(2_400_000)
    expect(backoffDelay(5, 10)).toBe(2_400_000) // at most 8x
    expect(backoffDelay(60 * 24, 3)).toBe(24 * 60 * 60_000 * 1) // never past a day beyond the interval itself
    const results = [false, false, true]
    const calls: number[] = []
    const { host: h } = host(async () => (calls.push(Date.now()), results.shift() ?? true))
    const scheduler = new RefreshScheduler(h)
    scheduler.setItems([{ id: 'a', minutes: 1 }])
    await vi.advanceTimersByTimeAsync(60_000) // fails
    await vi.advanceTimersByTimeAsync(120_000) // fails (waited 2 min)
    await vi.advanceTimersByTimeAsync(240_000) // succeeds (waited 4 min)
    await vi.advanceTimersByTimeAsync(60_000) // back to 1 min
    expect(calls).toEqual([60_000, 180_000, 420_000, 480_000])
    scheduler.dispose()
  })
})
