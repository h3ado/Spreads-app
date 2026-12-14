import { describe, expect, it, vi } from 'vitest'
import { createLogger, DEDUPE_MS, describeArgs, isUnseenKind, makeEntry, RATE_PER_MINUTE } from '../../src/diagnostics/log'
import { entrySize, idsToDrop, type LogStore, MAX_BYTES, MAX_ENTRIES, memoryStore } from '../../src/diagnostics/store'

function setup(context?: () => string) {
  let time = 1_000_000
  const store = memoryStore()
  const logger = createLogger({ store: () => store, now: () => time, context, appOrigin: 'http://localhost:5173' })
  return { logger, store, advance: (ms: number) => (time += ms) }
}

describe('entries', () => {
  it('have time, kind, scrubbed message and stack, version and context', () => {
    const error = new TypeError('bob@example.com cannot open /Users/alice/Q3.xlsx')
    error.stack = 'TypeError: x\n    at f (http://localhost:5173/src/a.ts?t=1:1:2)'
    const entry = makeEntry('error', error, { context: 'tab: Data' }, 42, 'http://localhost:5173')
    expect(entry).toEqual({
      time: 42,
      count: 1,
      kind: 'error',
      message: 'TypeError: <email> cannot open <path>',
      stack: 'TypeError: x\n    at f (http://localhost:5173/src/a.ts?<query>:1:2)',
      version: expect.stringMatching(/^\d+\.\d+\.\d+/),
      context: 'tab: Data',
    })
  })
  it('never stringify objects that are not errors (cells, workbook data)', () => {
    const cells = { A1: 'Salary', B1: 123456, formula: '=SUM(B2:B9)' }
    expect(makeEntry('rejection', cells).message).toBe('[object]')
    expect(makeEntry('rejection', [['Alice', 50000]]).message).toBe('[array]')
    const { message } = describeArgs(['Data feature', cells, new Error('boom')])
    expect(message).toBe('Data feature [object] boom')
    expect(message).not.toMatch(/Salary|123456|SUM/)
  })
  it('the version comes from package.json', async () => {
    const { version } = (await import('../../package.json')).default as { version: string }
    expect(makeEntry('test', 'x').version).toBe(version)
  })
})

describe('logger', () => {
  it('counts the same message within a minute on one entry', async () => {
    const { logger, store, advance } = setup()
    logger.record('console', new Error('same'))
    advance(1000)
    logger.record('console', new Error('same'))
    logger.record('console', new Error('other'))
    advance(DEDUPE_MS)
    logger.record('console', new Error('same'))
    await logger.flush()
    const all = await store.all()
    expect(all.map((e) => [e.message, e.count])).toEqual([['same', 2], ['other', 1], ['same', 1]])
    expect(all[0].lastTime).toBe(1_001_000)
  })
  it('counts repeats that arrive before the first write finished', async () => {
    const { logger, store } = setup()
    for (let i = 0; i < 5; i++) logger.record('error', new Error('loop'))
    await logger.flush()
    expect((await store.all()).map((e) => e.count)).toEqual([5])
  })
  it('different kinds are different entries', async () => {
    const { logger } = setup()
    logger.record('console', 'x')
    logger.record('error', 'x')
    expect(await logger.entries()).toHaveLength(2)
  })
  it(`stores at most ${RATE_PER_MINUTE} new entries a minute and counts the rest`, async () => {
    const { logger, advance } = setup()
    for (let i = 0; i < RATE_PER_MINUTE + 15; i++) logger.record('error', new Error(`e${i}`))
    expect(logger.dropped()).toBe(15)
    expect(await logger.entries()).toHaveLength(RATE_PER_MINUTE)
    advance(61_000)
    logger.record('error', new Error('later'))
    expect(await logger.entries()).toHaveLength(RATE_PER_MINUTE + 1)
  })
  it('adds the context of the moment', async () => {
    const { logger } = setup(() => 'tab: Formulas; a dialog was open')
    logger.record('error', new Error('x'))
    expect((await logger.entries())[0].context).toBe('tab: Formulas; a dialog was open')
  })
  it('never throws: a failing store, context or listener is ignored', async () => {
    const broken: LogStore = { add: () => Promise.reject(new Error('quota')), put: () => Promise.reject(new Error('x')), all: () => Promise.reject(new Error('x')), clear: () => Promise.reject(new Error('x')) }
    const logger = createLogger({ store: () => broken, context: () => { throw new Error('ctx') } })
    logger.subscribe(() => { throw new Error('listener') })
    expect(() => logger.record('error', new Error('a'))).not.toThrow()
    await expect(logger.flush()).resolves.toBeUndefined()
    // The session's entries are still listed.
    expect((await logger.entries()).map((e) => e.message)).toEqual(['a'])
  })
  it('an error raised while logging is not logged again', () => {
    const { logger } = setup()
    const listener = vi.fn(() => logger.record('console', new Error('from the listener')))
    logger.subscribe(listener)
    logger.record('error', new Error('first'))
    expect(listener).toHaveBeenCalled()
    expect(logger.sessionCount()).toBe(1)
  })
  it('session count: unseen problems only, cleared when seen', () => {
    const { logger, advance } = setup()
    logger.record('engine', new Error('SWITCH failed'))
    expect(logger.sessionCount()).toBe(0)
    logger.record('error', new Error('boom'))
    logger.record('error', new Error('boom'))
    expect(logger.sessionCount()).toBe(1)
    logger.markSeen()
    expect(logger.sessionCount()).toBe(0)
    // An error the app told the user about (just before or just after) is not news.
    advance(5000)
    logger.record('console', new Error('Could not open'))
    logger.markHandledAround(2000)
    logger.record('console', new Error('and one more'))
    expect(logger.sessionCount()).toBe(0)
    advance(3000)
    logger.record('error', new Error('later'))
    expect(logger.sessionCount()).toBe(1)
    expect(isUnseenKind({ kind: 'render' })).toBe(true)
    expect(isUnseenKind({ kind: 'error', handled: true })).toBe(false)
  })
  it('clear empties the log', async () => {
    const { logger } = setup()
    logger.record('error', new Error('x'))
    await logger.clear()
    expect(await logger.entries()).toEqual([])
    expect(logger.sessionCount()).toBe(0)
  })
})

describe('cap', () => {
  it(`keeps the newest ${MAX_ENTRIES} entries`, async () => {
    const store = memoryStore()
    for (let i = 0; i < MAX_ENTRIES + 20; i++) await store.add(makeEntry('error', `e${i}`, {}, i))
    const all = await store.all()
    expect(all).toHaveLength(MAX_ENTRIES)
    expect(all[0].message).toBe('e20')
  })
  it('keeps the newest entries within about 1 MB', async () => {
    const store = memoryStore()
    const big = (i: number) => ({ ...makeEntry('error', `big ${i}`, {}, i), stack: 'x'.repeat(4000) })
    for (let i = 0; i < 400; i++) await store.add(big(i))
    const all = await store.all()
    expect(all.reduce((sum, e) => sum + entrySize(e), 0)).toBeLessThanOrEqual(MAX_BYTES)
    expect(all.at(-1)!.message).toBe('big 399')
    expect(all.length).toBeLessThan(400)
  })
  it('idsToDrop drops the oldest first', () => {
    const entries = [1, 2, 3, 4].map((id) => ({ ...makeEntry('error', 'x'), id }))
    expect(idsToDrop(entries, 2)).toEqual([1, 2])
    expect(idsToDrop(entries, 10, entrySize(entries[0]) * 3)).toEqual([1])
    expect(idsToDrop(entries)).toEqual([])
  })
})
