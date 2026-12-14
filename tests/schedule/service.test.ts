import type { Injector, IWorkbookData } from '@univerjs/presets'
import { IUniverInstanceService } from '@univerjs/presets'
import { afterEach, describe, expect, it } from 'vitest'
import type { ScheduleDelegate } from '../../src/connections/controller'
import { onScheduledRun } from '../../src/schedule/events'
import { readSchedule, type Schedule, scheduleDefinition, SCHEDULES_RESOURCE, SET_SCHEDULE_MUTATION } from '../../src/schedule/model'
import { type ConnectionsPort, type PivotsPort, type QueriesPort, ScheduleService } from '../../src/schedule/service'
import { KeyedResourceStore } from '../../src/util/keyed-resource'
import { createHeadlessEngine, type HeadlessEngine } from '../parity/engine'
import { fakeHost } from './helpers'

const MIN = 60_000

/** The parts of the connections controller the service uses, with its consent rules. */
function fakeConnections(connections: Array<{ id: string; name: string; refresh: { mode: string; minutes?: number }; lastRefreshed?: string | null }>) {
  const allowed = new Set<string>()
  const pending = new Set<string>()
  const refreshed: string[] = []
  const remote: string[] = []
  let delegate: ScheduleDelegate | null = null
  let active = ''
  const port: ConnectionsPort & { setActive(id: string): void } = {
    setActive: (id) => {
      active = id
    },
    store: { list: () => connections },
    refresh: async (id) => {
      refreshed.push(id)
      return true
    },
    automaticAllowed: (unitId) => !!unitId && allowed.has(unitId) && !pending.has(unitId),
    awaitingConsentFor: (unitId) => !!unitId && pending.has(unitId),
    allowAutomatic: () => {
      allowed.add(active)
      pending.delete(active)
      delegate?.sync()
      delegate?.opened(active)
    },
    scheduleEdited: (unitId) => {
      if (pending.has(unitId)) return
      allowed.add(unitId)
      delegate?.sync()
    },
    requireConsent: (unitId) => {
      if (allowed.has(unitId)) return
      pending.add(unitId)
      delegate?.sync()
    },
    remoteChange: (unitId, what, id) => {
      remote.push(`${unitId}/${what}/${id}`)
      allowed.delete(unitId)
      pending.add(unitId)
      delegate?.sync()
    },
    setScheduleDelegate: (d) => {
      delegate = d
    },
    isRunning: () => false,
    subscribe: () => () => {},
  }
  return { port, refreshed, remote, allowed, pending }
}

let engine: HeadlessEngine | null = null
const disposers: Array<() => void> = []
afterEach(() => {
  disposers.splice(0).forEach((d) => d())
  engine?.dispose()
  engine = null
})

function open(options: { connections?: Parameters<typeof fakeConnections>[0]; resources?: Record<string, Schedule>; queries?: QueriesPort | null; pivots?: PivotsPort | null } = {}) {
  engine = createHeadlessEngine({ workbook: { id: 'start', sheetOrder: ['s1'], sheets: { s1: { id: 's1', name: 'Data' } } } as Partial<IWorkbookData> })
  const injector = (engine.univerAPI as unknown as { _injector: Injector })._injector
  const store = new KeyedResourceStore<Schedule>(injector, { resource: SCHEDULES_RESOURCE, mutation: SET_SCHEDULE_MUTATION, read: (raw) => readSchedule(raw), definition: scheduleDefinition })
  const clock = fakeHost(new Date(2026, 5, 10, 12, 0).getTime())
  const connections = fakeConnections(options.connections ?? [{ id: 'c1', name: 'Prices', refresh: { mode: 'interval', minutes: 5 } }])
  connections.port.setActive('book')
  const service = new ScheduleService(engine.univerAPI, store, {
    connections: () => connections.port,
    queries: () => options.queries ?? null,
    pivots: () => options.pivots ?? null,
    host: clock.host,
  })
  disposers.push(() => service.dispose(), () => store.dispose())
  // The workbook arrives after the feature is installed, as a file would.
  engine.univerAPI.createWorkbook({ id: 'book', sheetOrder: ['s1'], sheets: { s1: { id: 's1', name: 'Data' } }, resources: options.resources ? [{ name: SCHEDULES_RESOURCE, data: JSON.stringify({ version: 1, items: options.resources }) }] : [] } as Partial<IWorkbookData>)
  injector.get(IUniverInstanceService).focusUnit('book')
  service.sync()
  return { service, store, clock, connections }
}

describe('scheduled refresh service', () => {
  it('runs nothing for a workbook waiting for consent, then catches up once when allowed', async () => {
    const lastRun = new Date(2026, 5, 9, 9, 0).toISOString()
    const { service, clock, connections } = open({ resources: { 'connection:c1': { mode: 'daily', time: '09:00', lastRun } } })
    // The file's schedules asked for consent.
    expect(connections.pending.has('book')).toBe(true)
    expect(service.blocked()).toBe(true)
    expect(service.rows()).toMatchObject([{ key: 'connection:c1', blocked: true, nextRun: null }])
    await clock.advance(48 * 60 * MIN)
    expect(connections.refreshed).toEqual([])
    // Allowed: the missed 09:00 run happens once, not once per missed day.
    connections.port.allowAutomatic()
    await clock.flush()
    expect(connections.refreshed).toEqual(['c1'])
    await clock.advance(60 * MIN)
    expect(connections.refreshed).toEqual(['c1'])
    expect(service.rows()[0]).toMatchObject({ blocked: false, lastResult: 'ok' })
  })

  it('uses a connection’s own interval when it has no schedule entry', async () => {
    const { service, clock, connections } = open()
    expect(service.rows()).toMatchObject([{ key: 'connection:c1', fromConnection: true, schedule: { mode: 'interval', minutes: 5 } }])
    // A new workbook: nothing allowed yet, so nothing runs until a schedule is made here.
    await clock.advance(10 * MIN)
    expect(connections.refreshed).toEqual([])
    service.setSchedule('connection:c1', { mode: 'interval', minutes: 5 })
    await clock.advance(5 * MIN)
    expect(connections.refreshed).toEqual(['c1'])
  })

  it('a collaborator changing a schedule pauses scheduled refresh; recording a run does not', async () => {
    const { service, store, clock, connections } = open()
    service.setSchedule('connection:c1', { mode: 'interval', minutes: 5 })
    await clock.advance(5 * MIN)
    expect(connections.refreshed).toEqual(['c1'])
    expect(connections.remote).toEqual([])
    const api = engine!.univerAPI
    // Status written by another client's run: not a definition change.
    await api.executeCommand(SET_SCHEDULE_MUTATION, { unitId: 'book', id: 'connection:c1', value: { ...store.get('book', 'connection:c1'), lastRun: new Date().toISOString() } }, { fromCollab: true })
    expect(connections.remote).toEqual([])
    await api.executeCommand(SET_SCHEDULE_MUTATION, { unitId: 'book', id: 'connection:c1', value: { mode: 'interval', minutes: 1 } }, { fromCollab: true })
    expect(connections.remote).toEqual(['book/schedule/connection:c1'])
    await clock.advance(30 * MIN)
    expect(connections.refreshed).toEqual(['c1'])
  })

  it('runs a batch in dependency order and does not run a query twice after its connection', async () => {
    const order: string[] = []
    const queries: QueriesPort = {
      store: { list: () => [{ id: 'q1', name: 'Clean' }, { id: 'q2', name: 'Summary' }] },
      refresh: async (id) => {
        order.push(`query:${id}`)
        return true
      },
      isRunning: () => false,
      subscribe: () => () => {},
      order: () => ['q1', 'q2'],
      // q1 reads c1 (re-run by its refresh); q2 reads q1.
      dependentsOf: (_unit, { connections, queries: ids }) => (connections.includes('c1') ? ['q1', 'q2'] : ids.includes('q1') ? ['q2'] : []),
      readsConnections: (_unit, id, ids) => id === 'q1' && ids.includes('c1'),
    }
    const pivots: PivotsPort = {
      list: () => [{ id: 'p1', name: 'Pivot' }],
      refresh: async (id) => {
        order.push(`pivot:${id}`)
        return true
      },
      subscribe: () => () => {},
    }
    const { service, clock, connections } = open({ queries, pivots })
    const seen: string[] = []
    disposers.push(onScheduledRun((event) => seen.push(Object.keys(event.results).join(','))))
    for (const key of ['pivot:p1', 'query:q2', 'query:q1', 'connection:c1']) service.setSchedule(key, { mode: 'interval', minutes: 10 })
    await clock.advance(10 * MIN)
    expect(connections.refreshed).toEqual(['c1'])
    // Both queries ran through the connection's own refresh; only the pivot was left.
    expect(order).toEqual(['pivot:p1'])
    expect(seen).toEqual(['connection:c1,query:q1,query:q2,pivot:p1'])
    expect(service.rows().map((r) => r.key)).toEqual(['connection:c1', 'query:q1', 'query:q2', 'pivot:p1'])
  })

  it('pauses and resumes an item; Run now works while paused', async () => {
    const { service, clock, connections } = open()
    service.setSchedule('connection:c1', { mode: 'interval', minutes: 5 })
    service.setPaused('connection:c1', true)
    await clock.advance(20 * MIN)
    expect(connections.refreshed).toEqual([])
    expect(await service.runNow('connection:c1')).toBe(true)
    expect(connections.refreshed).toEqual(['c1'])
    service.setPaused('connection:c1', false)
    await clock.advance(5 * MIN)
    expect(connections.refreshed).toEqual(['c1', 'c1'])
  })
})
