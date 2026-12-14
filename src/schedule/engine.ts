/**
 * The one scheduler for connections, queries and pivots (src/connections/scheduler.ts was the
 * connections-only interval timer it grew from).
 *
 * - Each item has a schedule and a time it is next due. One timer, set for the earliest item
 *   (re-checked at least every minute so a computer waking from sleep catches up promptly).
 * - Items due together run as one batch, in dependency order: connections, then queries (in
 *   their own dependency order, `rank`), then pivots.
 * - An item still running is never started again; its next time is planned from when it finished.
 * - Catch-up: when a workbook opens (`opening`), an item whose run fell due while the app was
 *   closed runs once, then continues on its schedule: never a burst. "On open" items run then.
 *   Items added later never catch up.
 * - Interval items back off after failures (next.ts).
 * - `active()` false (a hidden browser tab) holds the timer; due items run once when it is back.
 *
 * Pure apart from the host's timer, clock and run function, so tests drive it with fake timers.
 */
import type { ItemKind, Schedule } from './model'
import { missedRun, nextAfterRun, nextRunAfter } from './next'
import { scheduleDefinition } from './model'

export interface EngineItem {
  key: string
  kind: ItemKind
  schedule: Schedule
  /** When it last ran (ms), from the workbook. */
  lastRun: number | null
  /** Order among items of the same kind (query dependencies); lower first. */
  rank?: number
}

export interface EngineHost {
  now(): number
  setTimeout(fn: () => void, ms: number): unknown
  clearTimeout(handle: unknown): void
  /** Runs the items in the order given; resolves which succeeded (by key). */
  run(items: EngineItem[]): Promise<Map<string, boolean>>
  /** Whether due items may run now (default always). */
  active?(): boolean
  /** Calls `fn` when `active()` may have changed; returns a function that stops it. */
  onActiveChange?(fn: () => void): () => void
}

export interface EntryState {
  dueAt: number | null
  running: boolean
  failures: number
  lastRun: number | null
  lastOk: boolean | null
}

interface Entry extends EntryState {
  item: EngineItem
  definition: string
}

const KIND_ORDER: Record<ItemKind, number> = { connection: 0, query: 1, pivot: 2 }
/** Longest single timer wait: re-plan at least this often (sleep/wake, clock changes). */
const MAX_WAIT = 60_000

/** Dependency order: connections → queries → pivots, then each kind's own rank. */
export function dependencyOrder<T extends Pick<EngineItem, 'kind' | 'rank' | 'key'>>(items: T[]): T[] {
  return [...items].sort((a, b) => KIND_ORDER[a.kind] - KIND_ORDER[b.kind] || (a.rank ?? 0) - (b.rank ?? 0) || (a.key < b.key ? -1 : a.key > b.key ? 1 : 0))
}

export class ScheduleEngine {
  private readonly entries = new Map<string, Entry>()
  private timer: unknown = null
  private readonly stopActive: () => void
  private disposed = false
  private readonly listeners = new Set<() => void>()
  /** Runs started by `plan` or `runNow` that have not finished (for tests: `idle()`). */
  private readonly batches = new Set<Promise<unknown>>()

  constructor(private readonly host: EngineHost) {
    this.stopActive = host.onActiveChange?.(() => this.plan()) ?? (() => {})
  }

  /**
   * Sets the scheduled items (others are dropped; running ones finish but are not planned again).
   * `opening`: the workbook was just opened (or automatic refresh just allowed): run "on open"
   * items and, once, items whose run was missed meanwhile.
   */
  setItems(items: EngineItem[], options: { opening?: boolean } = {}): void {
    const now = this.host.now()
    const keep = new Set<string>()
    for (const item of items) {
      if (item.schedule.paused) continue
      keep.add(item.key)
      const definition = scheduleDefinition(item.schedule)
      const existing = this.entries.get(item.key)
      if (existing && existing.definition === definition) {
        existing.item = item
        if (options.opening) this.opening(existing, now)
        continue
      }
      const entry: Entry = existing ?? { item, definition, dueAt: null, running: false, failures: 0, lastRun: item.lastRun, lastOk: null }
      entry.item = item
      entry.definition = definition
      entry.failures = 0
      const from = item.schedule.mode === 'interval' ? (entry.lastRun ?? now) : now
      entry.dueAt = nextRunAfter(item.schedule, from)
      // Added mid-session: no catch-up; an interval whose time passed waits one interval from now.
      if (entry.dueAt !== null && entry.dueAt <= now) entry.dueAt = nextRunAfter(item.schedule, now)
      this.entries.set(item.key, entry)
      if (options.opening) this.opening(entry, now)
    }
    for (const key of [...this.entries.keys()]) if (!keep.has(key)) this.entries.delete(key)
    this.changed()
    this.plan()
  }

  private opening(entry: Entry, now: number): void {
    if (entry.running) return
    const schedule = entry.item.schedule
    if (schedule.mode === 'open' || missedRun(schedule, entry.item.lastRun, now)) entry.dueAt = now
  }

  /** Runs these items now (Run now), whether or not they are scheduled; running ones are skipped. */
  runNow(items: EngineItem[]): Promise<Map<string, boolean>> {
    const free = items.filter((item) => !this.entries.get(item.key)?.running)
    return this.runBatch(free)
  }

  state(key: string): EntryState | null {
    const entry = this.entries.get(key)
    return entry ? { dueAt: entry.dueAt, running: entry.running, failures: entry.failures, lastRun: entry.lastRun, lastOk: entry.lastOk } : null
  }

  snapshot(): Record<string, EntryState> {
    return Object.fromEntries([...this.entries.keys()].map((key) => [key, this.state(key)!]))
  }

  isRunning(key: string): boolean {
    return !!this.entries.get(key)?.running || this.adhoc.has(key)
  }

  subscribe(listener: () => void): () => void {
    this.listeners.add(listener)
    return () => this.listeners.delete(listener)
  }

  /** Looks at the clock again now (after the host's clock moved, e.g. the dev hook's `advance`). */
  replan(): void {
    this.plan()
  }

  /** Resolves when no batch is running (tests). */
  async idle(): Promise<void> {
    while (this.batches.size) await Promise.allSettled([...this.batches])
  }

  private changed(): void {
    for (const listener of [...this.listeners]) listener()
  }

  /** Keys being run by `runNow` that are not scheduled entries. */
  private readonly adhoc = new Set<string>()

  private plan(): void {
    if (this.timer !== null) {
      this.host.clearTimeout(this.timer)
      this.timer = null
    }
    if (this.disposed) return
    const now = this.host.now()
    const active = this.host.active?.() ?? true
    const due: EngineItem[] = []
    let next = Infinity
    for (const entry of this.entries.values()) {
      if (entry.running || entry.dueAt === null) continue
      if (entry.dueAt <= now && active) due.push(entry.item)
      else if (entry.dueAt > now) next = Math.min(next, entry.dueAt)
    }
    if (due.length) void this.runBatch(due)
    if (next < Infinity && active) {
      this.timer = this.host.setTimeout(() => {
        this.timer = null
        this.plan()
      }, Math.min(MAX_WAIT, Math.max(0, next - now)))
    }
  }

  private runBatch(items: EngineItem[]): Promise<Map<string, boolean>> {
    if (!items.length) return Promise.resolve(new Map())
    const ordered = dependencyOrder(items)
    for (const item of ordered) {
      const entry = this.entries.get(item.key)
      if (entry) entry.running = true
      else this.adhoc.add(item.key)
    }
    this.changed()
    const batch = this.host.run(ordered).catch(() => new Map<string, boolean>()).then((results) => {
      const now = this.host.now()
      for (const item of ordered) {
        this.adhoc.delete(item.key)
        const entry = this.entries.get(item.key)
        if (!entry) continue
        entry.running = false
        const ok = results.get(item.key) ?? false
        entry.lastOk = ok
        entry.lastRun = now
        entry.failures = ok ? 0 : entry.failures + 1
        entry.dueAt = nextAfterRun(entry.item.schedule, now, entry.failures)
      }
      this.changed()
      this.plan()
      return results
    })
    this.batches.add(batch)
    void batch.finally(() => this.batches.delete(batch))
    return batch
  }

  dispose(): void {
    this.disposed = true
    if (this.timer !== null) this.host.clearTimeout(this.timer)
    this.timer = null
    this.stopActive()
    this.entries.clear()
    this.listeners.clear()
  }
}
