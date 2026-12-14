import type { EngineHost } from '../../src/schedule/engine'

/** A clock and timers the test moves by hand; runs resolve when the test says so. */
export function fakeHost(start = Date.UTC(2026, 5, 10, 12)) {
  let now = start
  let timers: Array<{ at: number; fn: () => void; id: number }> = []
  let nextId = 1
  let active = true
  const activeListeners = new Set<() => void>()
  const runs: string[][] = []
  const pending: Array<{ keys: string[]; resolve: (ok: boolean) => void }> = []
  let auto: boolean | null = true
  const host: EngineHost = {
    now: () => now,
    setTimeout: (fn, ms) => {
      const id = nextId++
      timers.push({ at: now + ms, fn, id })
      return id
    },
    clearTimeout: (id) => {
      timers = timers.filter((t) => t.id !== id)
    },
    run: (items) => {
      const keys = items.map((i) => i.key)
      runs.push(keys)
      return new Promise((resolve) => {
        const done = (ok: boolean) => resolve(new Map(keys.map((k) => [k, ok])))
        if (auto !== null) queueMicrotask(() => done(auto!))
        else pending.push({ keys, resolve: done })
      })
    },
    active: () => active,
    onActiveChange: (fn) => {
      activeListeners.add(fn)
      return () => activeListeners.delete(fn)
    },
  }
  const flush = async () => {
    for (let i = 0; i < 10; i++) await Promise.resolve()
  }
  return {
    host,
    runs,
    pending,
    /** Moves the clock forward, firing timers as their times come. */
    async advance(ms: number) {
      const end = now + ms
      for (;;) {
        timers.sort((a, b) => a.at - b.at)
        const next = timers[0]
        if (!next || next.at > end) break
        timers.shift()
        now = next.at
        next.fn()
        await flush()
      }
      now = end
      await flush()
    },
    setNow(ms: number) {
      now = ms
    },
    setAuto(ok: boolean | null) {
      auto = ok
    },
    setActive(value: boolean) {
      active = value
      for (const fn of activeListeners) fn()
    },
    flush,
  }
}

