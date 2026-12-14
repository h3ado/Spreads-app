/**
 * Collects new versions and hands them to the writer in batches, off the critical path:
 * a burst of versions (autosave, then Save a second later) is written once, `quietMs`
 * (5 s) after the last one, or at the latest `maxWaitMs` after the first; the flush itself
 * waits for an idle moment (requestIdleCallback where there is one). Saving and typing never
 * wait for the backup. One flush runs at a time; versions arriving meanwhile go in the next.
 */
import type { VersionInput } from './writer'

export interface QueueOptions {
  flush: (versions: VersionInput[]) => Promise<void>
  quietMs?: number
  maxWaitMs?: number
  /** Runs `run` when the page is idle (tests pass an immediate one). */
  idle?: (run: () => void) => void
}

export const QUIET_MS = 5_000
export const MAX_WAIT_MS = 30_000
/** Pending versions kept at most (older ones are dropped; the next full sync picks them up from Version History). */
export const MAX_PENDING = 200

const defaultIdle = (run: () => void) => {
  const ric = (globalThis as { requestIdleCallback?: (cb: () => void, options?: { timeout: number }) => number }).requestIdleCallback
  if (ric) ric(run, { timeout: 5_000 })
  else setTimeout(run, 0)
}

export class BackupQueue {
  private pending: VersionInput[] = []
  private timer: ReturnType<typeof setTimeout> | null = null
  private firstAt = 0
  private running: Promise<void> | null = null
  private disposed = false

  constructor(private readonly options: QueueOptions) {}

  get size(): number {
    return this.pending.length
  }

  get busy(): boolean {
    return this.running !== null
  }

  push(version: VersionInput): void {
    if (this.disposed) return
    const keyOf = (v: VersionInput) => `${v.docKey}\n${v.savedAt}\n${v.kind}\n${v.branch ?? ''}`
    const key = keyOf(version)
    if (!this.pending.some((v) => keyOf(v) === key)) this.pending.push(version)
    if (this.pending.length > MAX_PENDING) this.pending.splice(0, this.pending.length - MAX_PENDING)
    const now = Date.now()
    if (!this.timer) this.firstAt = now
    this.schedule(now)
  }

  private schedule(now: number): void {
    if (this.timer) clearTimeout(this.timer)
    const quiet = this.options.quietMs ?? QUIET_MS
    const maxWait = this.options.maxWaitMs ?? MAX_WAIT_MS
    const wait = Math.max(0, Math.min(quiet, this.firstAt + maxWait - now))
    this.timer = setTimeout(() => {
      this.timer = null
      ;(this.options.idle ?? defaultIdle)(() => void this.flushNow())
    }, wait)
  }

  /** Writes what is pending now (Back up now, page hidden). Resolves when written. */
  async flushNow(): Promise<void> {
    if (this.timer) {
      clearTimeout(this.timer)
      this.timer = null
    }
    if (this.running) {
      await this.running
      if (!this.pending.length) return
    }
    if (!this.pending.length || this.disposed) return
    const batch = this.pending
    this.pending = []
    this.running = this.options.flush(batch).finally(() => {
      this.running = null
    })
    await this.running
    if (this.pending.length && !this.timer) {
      this.firstAt = Date.now()
      this.schedule(this.firstAt)
    }
  }

  /** Forgets what is pending (backup paused: the next full sync writes it from Version History). */
  clear(): void {
    this.pending = []
    if (this.timer) clearTimeout(this.timer)
    this.timer = null
  }

  dispose(): void {
    this.clear()
    this.disposed = true
  }
}
