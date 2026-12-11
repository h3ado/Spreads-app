/**
 * Timed refresh: every N minutes while the workbook is open.
 *
 * - paused while the browser tab is hidden; a refresh that fell due meanwhile
 *   runs when the tab is shown again;
 * - never overlapping: a connection that is still refreshing is not started
 *   again, and the next one is planned from when the last one finished;
 * - backing off after errors: the wait doubles with each failure in a row (up
 *   to 8 times the interval, at most a day) and goes back to normal after a success.
 *
 * Pure apart from the timer and visibility functions it is given, so it runs
 * under fake timers in tests.
 */

export interface ScheduledItem {
  id: string
  minutes: number
}

export interface SchedulerHost {
  /** Runs one refresh; resolves true when it succeeded. */
  refresh(id: string): Promise<boolean>
  now(): number
  setTimeout(fn: () => void, ms: number): unknown
  clearTimeout(handle: unknown): void
  /** Whether the page is visible now. */
  visible(): boolean
  /** Calls `fn` whenever visibility changes; returns a function that stops it. */
  onVisibilityChange(fn: () => void): () => void
}

interface Entry {
  minutes: number
  dueAt: number
  failures: number
  running: boolean
}

const MINUTE = 60_000
const MAX_BACKOFF_FACTOR = 8
const MAX_DELAY = 24 * 60 * MINUTE

export function backoffDelay(minutes: number, failures: number): number {
  const base = minutes * MINUTE
  if (failures <= 0) return base
  return Math.min(base * Math.min(2 ** failures, MAX_BACKOFF_FACTOR), Math.max(base, MAX_DELAY))
}

export class RefreshScheduler {
  private readonly entries = new Map<string, Entry>()
  private timer: unknown = null
  private readonly stopVisibility: () => void
  private disposed = false

  constructor(private readonly host: SchedulerHost) {
    this.stopVisibility = host.onVisibilityChange(() => this.plan())
  }

  /** Sets the connections that refresh on a timer; others are dropped. Existing timings are kept. */
  setItems(items: ScheduledItem[]): void {
    const now = this.host.now()
    const keep = new Set<string>()
    for (const item of items) {
      if (!(item.minutes > 0)) continue
      keep.add(item.id)
      const entry = this.entries.get(item.id)
      if (!entry) this.entries.set(item.id, { minutes: item.minutes, dueAt: now + item.minutes * MINUTE, failures: 0, running: false })
      else if (entry.minutes !== item.minutes) {
        entry.minutes = item.minutes
        entry.dueAt = now + backoffDelay(item.minutes, entry.failures)
      }
    }
    for (const id of [...this.entries.keys()]) if (!keep.has(id)) this.entries.delete(id)
    this.plan()
  }

  /** A refresh ran outside the timer (Refresh button): the next timed one counts from now. */
  refreshed(id: string, ok: boolean): void {
    const entry = this.entries.get(id)
    if (!entry || entry.running) return
    entry.failures = ok ? 0 : entry.failures + 1
    entry.dueAt = this.host.now() + backoffDelay(entry.minutes, entry.failures)
    this.plan()
  }

  /** When each connection is next due (for the panel and tests). */
  schedule(): Record<string, { dueAt: number; failures: number; running: boolean }> {
    return Object.fromEntries([...this.entries].map(([id, e]) => [id, { dueAt: e.dueAt, failures: e.failures, running: e.running }]))
  }

  private plan(): void {
    if (this.timer !== null) {
      this.host.clearTimeout(this.timer)
      this.timer = null
    }
    if (this.disposed || !this.host.visible()) return
    const now = this.host.now()
    let next = Infinity
    for (const [id, entry] of this.entries) {
      if (entry.running) continue
      if (entry.dueAt <= now) this.run(id, entry)
      else next = Math.min(next, entry.dueAt)
    }
    if (next < Infinity) this.timer = this.host.setTimeout(() => {
      this.timer = null
      this.plan()
    }, Math.max(0, next - now))
  }

  private run(id: string, entry: Entry): void {
    entry.running = true
    void this.host.refresh(id).then((ok) => ok, () => false).then((ok) => {
      entry.running = false
      if (this.disposed || this.entries.get(id) !== entry) return
      entry.failures = ok ? 0 : entry.failures + 1
      entry.dueAt = this.host.now() + backoffDelay(entry.minutes, entry.failures)
      this.plan()
    })
  }

  dispose(): void {
    this.disposed = true
    if (this.timer !== null) this.host.clearTimeout(this.timer)
    this.timer = null
    this.stopVisibility()
    this.entries.clear()
  }
}

/** The browser's timers and page visibility. */
export function browserSchedulerHost(refresh: (id: string) => Promise<boolean>): SchedulerHost {
  return {
    refresh,
    now: () => Date.now(),
    setTimeout: (fn, ms) => window.setTimeout(fn, ms),
    clearTimeout: (handle) => window.clearTimeout(handle as number),
    visible: () => typeof document === 'undefined' || document.visibilityState !== 'hidden',
    onVisibilityChange: (fn) => {
      if (typeof document === 'undefined') return () => {}
      document.addEventListener('visibilitychange', fn)
      return () => document.removeEventListener('visibilitychange', fn)
    },
  }
}
