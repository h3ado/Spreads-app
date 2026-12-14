import { describe, expect, it } from 'vitest'
import { dependencyOrder, type EngineItem, ScheduleEngine } from '../../src/schedule/engine'
import { fakeHost } from './helpers'

const MIN = 60_000

const item = (key: string, patch: Partial<EngineItem> = {}): EngineItem => ({ key, kind: key.split(':')[0] as EngineItem['kind'], schedule: { mode: 'interval', minutes: 5 }, lastRun: null, ...patch })

describe('schedule engine', () => {
  it('runs an interval item every N minutes', async () => {
    const t = fakeHost()
    const engine = new ScheduleEngine(t.host)
    engine.setItems([item('connection:c1')])
    await t.advance(4 * MIN)
    expect(t.runs).toEqual([])
    await t.advance(1 * MIN)
    expect(t.runs).toEqual([['connection:c1']])
    await t.advance(10 * MIN)
    expect(t.runs.length).toBe(3)
    engine.dispose()
  })

  it('runs items due together in dependency order: connections, queries (by rank), pivots', async () => {
    const t = fakeHost()
    const engine = new ScheduleEngine(t.host)
    engine.setItems([item('pivot:p1'), item('query:q2', { rank: 1 }), item('connection:c1'), item('query:q1', { rank: 0 })])
    await t.advance(5 * MIN)
    expect(t.runs).toEqual([['connection:c1', 'query:q1', 'query:q2', 'pivot:p1']])
    expect(dependencyOrder([item('pivot:a'), item('query:b', { rank: 2 }), item('query:c', { rank: 1 })]).map((i) => i.key)).toEqual(['query:c', 'query:b', 'pivot:a'])
    engine.dispose()
  })

  it('never starts an item that is still running; the next run counts from when it finished', async () => {
    const t = fakeHost()
    t.setAuto(null)
    const engine = new ScheduleEngine(t.host)
    engine.setItems([item('connection:slow', { schedule: { mode: 'interval', minutes: 1 } })])
    await t.advance(1 * MIN)
    expect(t.runs.length).toBe(1)
    expect(engine.state('connection:slow')!.running).toBe(true)
    // Ten more minutes while it is still running: not started again.
    await t.advance(10 * MIN)
    expect(t.runs.length).toBe(1)
    // Run now on a running item does nothing either.
    await engine.runNow([item('connection:slow')])
    expect(t.runs.length).toBe(1)
    t.pending[0].resolve(true)
    await t.flush()
    const finished = t.host.now()
    expect(engine.state('connection:slow')).toMatchObject({ running: false, dueAt: finished + MIN, lastOk: true })
    engine.dispose()
  })

  it('backs off after failures and recovers after a success', async () => {
    const t = fakeHost()
    t.setAuto(false)
    const engine = new ScheduleEngine(t.host)
    engine.setItems([item('connection:c', { schedule: { mode: 'interval', minutes: 1 } })])
    await t.advance(1 * MIN)
    expect(engine.state('connection:c')!.failures).toBe(1)
    expect(engine.state('connection:c')!.dueAt).toBe(t.host.now() + 2 * MIN)
    t.setAuto(true)
    await t.advance(2 * MIN)
    expect(engine.state('connection:c')).toMatchObject({ failures: 0, dueAt: t.host.now() + MIN })
    engine.dispose()
  })

  it('catches up a missed run once on open, never a burst', async () => {
    const t = fakeHost()
    const engine = new ScheduleEngine(t.host)
    // Last ran 3 days ago with a 5-minute interval: hundreds of runs missed.
    const lastRun = t.host.now() - 3 * 24 * 60 * MIN
    engine.setItems([item('connection:c', { lastRun }), item('query:q', { schedule: { mode: 'daily', time: '09:00' }, lastRun })], { opening: true })
    await t.flush()
    expect(t.runs).toEqual([['connection:c', 'query:q']])
    await t.advance(4 * MIN)
    expect(t.runs.length).toBe(1)
    await t.advance(1 * MIN)
    expect(t.runs).toEqual([['connection:c', 'query:q'], ['connection:c']])
    engine.dispose()
  })

  it('does not catch up when it is turned off, nor for items added mid-session', async () => {
    const t = fakeHost()
    const engine = new ScheduleEngine(t.host)
    const lastRun = t.host.now() - 24 * 60 * MIN
    engine.setItems([item('connection:off', { lastRun, schedule: { mode: 'interval', minutes: 5, catchUp: false } })], { opening: true })
    await t.flush()
    expect(t.runs).toEqual([])
    // Added later (no opening): waits a full interval.
    engine.setItems([item('connection:off', { lastRun, schedule: { mode: 'interval', minutes: 5, catchUp: false } }), item('query:late', { lastRun })])
    await t.flush()
    expect(t.runs).toEqual([])
    expect(engine.state('query:late')!.dueAt).toBe(t.host.now() + 5 * MIN)
    engine.dispose()
  })

  it('runs "on open" items when opened and never by the clock', async () => {
    const t = fakeHost()
    const engine = new ScheduleEngine(t.host)
    engine.setItems([item('pivot:p', { schedule: { mode: 'open' } })])
    await t.advance(60 * MIN)
    expect(t.runs).toEqual([])
    engine.setItems([item('pivot:p', { schedule: { mode: 'open' } })], { opening: true })
    await t.flush()
    expect(t.runs).toEqual([['pivot:p']])
    await t.advance(24 * 60 * MIN)
    expect(t.runs.length).toBe(1)
    engine.dispose()
  })

  it('skips paused items and keeps timings when the same items are set again', async () => {
    const t = fakeHost()
    const engine = new ScheduleEngine(t.host)
    engine.setItems([item('connection:a'), item('query:b', { schedule: { mode: 'interval', minutes: 5, paused: true } })])
    expect(engine.state('query:b')).toBeNull()
    await t.advance(3 * MIN)
    const due = engine.state('connection:a')!.dueAt
    engine.setItems([item('connection:a', { lastRun: 123 })])
    expect(engine.state('connection:a')!.dueAt).toBe(due)
    // A changed interval re-plans.
    engine.setItems([item('connection:a', { schedule: { mode: 'interval', minutes: 30 } })])
    expect(engine.state('connection:a')!.dueAt).toBeGreaterThan(due!)
    engine.dispose()
  })

  it('holds the timer while inactive (hidden tab) and runs what fell due once when back', async () => {
    const t = fakeHost()
    const engine = new ScheduleEngine(t.host)
    engine.setItems([item('connection:a', { schedule: { mode: 'interval', minutes: 1 } })])
    t.setActive(false)
    await t.advance(30 * MIN)
    expect(t.runs).toEqual([])
    t.setActive(true)
    await t.flush()
    expect(t.runs).toEqual([['connection:a']])
    engine.dispose()
  })

  it('daily schedules fire at their local time', async () => {
    const t = fakeHost(new Date(2026, 5, 10, 8, 0).getTime())
    const engine = new ScheduleEngine(t.host)
    engine.setItems([item('query:q', { schedule: { mode: 'daily', time: '09:00' } })])
    await t.advance(59 * MIN)
    expect(t.runs).toEqual([])
    await t.advance(1 * MIN)
    expect(t.runs).toEqual([['query:q']])
    expect(new Date(engine.state('query:q')!.dueAt!).getDate()).toBe(11)
    engine.dispose()
  })
})
