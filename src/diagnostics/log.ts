/**
 * The local error log: what went wrong, when, and in which app version, kept in this
 * browser only (src/diagnostics/store.ts) and never sent anywhere. The user can look at it
 * and save it into a report file (Help → Report a Problem).
 *
 * Entries hold a scrubbed message and stack (src/diagnostics/scrub.ts) and a short context
 * (the ribbon tab, whether a dialog was open): never cell contents, formulas, file names or
 * paths. The same message within a minute is counted on one entry instead of stored again.
 *
 * The logger never throws, and anything that fails inside it is ignored (an error while
 * logging an error must not log another one).
 */
import { scrub, scrubStack } from './scrub'
import type { LogStore } from './store'

declare const __APP_VERSION__: string

export type LogKind =
  /** An uncaught exception on the page. */
  | 'error'
  /** A promise rejection nobody handled. */
  | 'rejection'
  /** `console.error` from the app's own code or a library. */
  | 'console'
  /** The formula Web Worker failed (its `error` / `messageerror` events). */
  | 'worker'
  /** One formula failed inside the calculation engine; the cell shows #VALUE! (src/functions/engine-guard.ts). */
  | 'engine'
  /** A React render error caught by the app shell's error boundary. */
  | 'render'
  /** The desktop app's main process (Electron). */
  | 'main'
  /** Backing up versions to a folder, or restoring from one (src/backup). */
  | 'backup'
  /** A plugin was stopped: it threw, ran past its time limit, or its sandbox failed (src/plugins). */
  | 'plugin'
  /** Logged on purpose (`window.__diagnostics.test()` in development builds). */
  | 'test'

export interface LogEntry {
  id?: number
  /** First time seen (ms since 1970). */
  time: number
  /** Last time seen, when `count` > 1. */
  lastTime?: number
  /** How many times the same message was seen within a minute of the first. */
  count: number
  kind: LogKind
  message: string
  stack?: string
  version: string
  /** Where the user was: the ribbon tab, whether a dialog was open. */
  context?: string
  /** The app showed the user its own message about this (or it is a formula #VALUE!), so it is no news. */
  handled?: boolean
}

/** Same message within this long counts on the first entry. */
export const DEDUPE_MS = 60_000
/** New entries per minute; past that they are only counted (a loop that throws must not fill the disk). */
export const RATE_PER_MINUTE = 60

export const APP_VERSION: string = typeof __APP_VERSION__ === 'string' ? __APP_VERSION__ : '0.0.0'

/** Kinds that are news to the user when they happen (the status hint counts these). */
export function isUnseenKind(entry: Pick<LogEntry, 'kind' | 'handled'>): boolean {
  return !entry.handled && entry.kind !== 'engine'
}

export interface RecordOptions {
  context?: string
  handled?: boolean
  /** Extra text before the error's own message (console.error's first argument). */
  prefix?: string
}

/** Message and stack of anything thrown or rejected. Objects that are not errors are never stringified (they may hold data). */
export function describe(reason: unknown): { message: string; stack?: string } {
  try {
    if (reason instanceof Error || (reason && typeof reason === 'object' && typeof (reason as Error).message === 'string' && typeof (reason as Error).name === 'string')) {
      const error = reason as Error
      const name = error.name && error.name !== 'Error' ? `${error.name}: ` : ''
      return { message: `${name}${error.message}`, stack: typeof error.stack === 'string' ? error.stack : undefined }
    }
    if (typeof reason === 'string') return { message: reason }
    if (typeof reason === 'number' || typeof reason === 'boolean' || reason == null) return { message: String(reason) }
    if (typeof Event !== 'undefined' && reason instanceof Event) return { message: `${reason.type} event` }
    return { message: `[${Object.prototype.toString.call(reason).slice(8, -1).toLowerCase()}]` }
  } catch {
    return { message: '[unreadable]' }
  }
}

/** The console.error arguments as one message: strings and errors; other values as [object] (never their contents). */
export function describeArgs(args: readonly unknown[]): { message: string; stack?: string } {
  const parts: string[] = []
  let stack: string | undefined
  for (const arg of args.slice(0, 8)) {
    if (typeof arg === 'string') {
      // printf-style substitutions ("%s", "%o") would stand for the next argument, which is described in its own place.
      parts.push(arg.replace(/%[sdifoOc]/g, '').trim())
      continue
    }
    const described = describe(arg)
    parts.push(described.message)
    stack ??= described.stack
  }
  return { message: parts.filter(Boolean).join(' ') || '[empty]', stack }
}

/** A scrubbed entry for one error (pure apart from the clock). */
export function makeEntry(kind: LogKind, reason: unknown, options: RecordOptions = {}, now = Date.now(), appOrigin?: string | null): LogEntry {
  const described = describe(reason)
  const message = scrub(options.prefix ? `${options.prefix} ${described.message}` : described.message, { appOrigin, max: 1000 })
  const entry: LogEntry = { time: now, count: 1, kind, message, version: APP_VERSION }
  const stack = scrubStack(described.stack, { appOrigin })
  if (stack) entry.stack = stack
  if (options.context) entry.context = scrub(options.context, { appOrigin, max: 200 })
  if (options.handled) entry.handled = true
  return entry
}

type Listener = () => void

export interface Logger {
  /** Logs one error. Returns nothing and never throws. */
  record(kind: LogKind, reason: unknown, options?: RecordOptions): void
  /** Errors logged since the page loaded that the user has not been told about (see `isUnseenKind`). */
  sessionCount(): number
  /** Entries dropped by the rate limit this session. */
  dropped(): number
  /** Marks this session's errors as seen (the dialog was opened). */
  markSeen(): void
  /** Marks errors logged within `windowMs` before now, and until `windowMs` after, as already told to the user. */
  markHandledAround(windowMs?: number): void
  subscribe(listener: Listener): () => void
  /** Every stored entry, oldest first. */
  entries(): Promise<LogEntry[]>
  clear(): Promise<void>
  /** Waits for writes in flight (tests, and before a report is built). */
  flush(): Promise<void>
}

export interface LoggerOptions {
  store: () => LogStore | null
  now?: () => number
  /** Context of the moment (cheap; called once per new entry). */
  context?: () => string | undefined
  appOrigin?: string | null
}

export function createLogger(options: LoggerOptions): Logger {
  const now = options.now ?? Date.now
  const listeners = new Set<Listener>()
  /** Recent messages: key → the entry they count on. */
  const recent = new Map<string, LogEntry>()
  const sessionUnseen = new Set<LogEntry>()
  let pending: Promise<unknown> = Promise.resolve()
  let busy = false
  let windowStart = 0
  let windowCount = 0
  let droppedCount = 0
  let handledUntil = 0
  const sessionEntries: LogEntry[] = []

  const emit = () => {
    for (const listener of [...listeners]) {
      try {
        listener()
      } catch {
        // A listener's failure is not the logger's.
      }
    }
  }
  const write = (task: (store: LogStore) => Promise<unknown>) => {
    const store = options.store()
    if (!store) return
    pending = pending.then(() => task(store)).catch(() => undefined)
  }
  // Counts of repeated messages are written once a second, not on every repeat.
  let countTimer: ReturnType<typeof setTimeout> | null = null
  const dirty = new Set<LogEntry>()
  const flushCounts = () => {
    countTimer = null
    const entries = [...dirty]
    dirty.clear()
    for (const entry of entries) write((store) => store.put(entry))
  }

  const logger: Logger = {
    record(kind, reason, recordOptions = {}) {
      if (busy) return
      busy = true
      try {
        const time = now()
        const handled = recordOptions.handled || time <= handledUntil
        const probe = makeEntry(kind, reason, { ...recordOptions, context: undefined, handled }, time, options.appOrigin)
        const key = `${kind}\u0000${probe.message}`
        for (const [k, entry] of recent) if (time - entry.time > DEDUPE_MS) recent.delete(k)
        const same = recent.get(key)
        if (same) {
          same.count++
          same.lastTime = time
          if (same.id !== undefined) {
            dirty.add(same)
            countTimer ??= setTimeout(flushCounts, 1000)
          }
          emit()
          return
        }
        if (time - windowStart > 60_000) {
          windowStart = time
          windowCount = 0
        }
        if (++windowCount > RATE_PER_MINUTE) {
          droppedCount++
          return
        }
        let context: string | undefined
        try {
          context = recordOptions.context ?? options.context?.()
        } catch {
          context = undefined
        }
        if (context) probe.context = scrub(context, { appOrigin: options.appOrigin, max: 200 })
        recent.set(key, probe)
        sessionEntries.push(probe)
        if (isUnseenKind(probe)) sessionUnseen.add(probe)
        write(async (store) => {
          probe.id = await store.add(probe)
          // A repeat that arrived before the id did is written now.
          if (probe.count > 1) await store.put(probe)
        })
        emit()
      } catch {
        // Never throw from the logger.
      } finally {
        busy = false
      }
    },
    sessionCount: () => sessionUnseen.size,
    dropped: () => droppedCount,
    markSeen() {
      if (!sessionUnseen.size) return
      sessionUnseen.clear()
      emit()
    },
    markHandledAround(windowMs = 2000) {
      const time = now()
      handledUntil = Math.max(handledUntil, time + windowMs)
      let changed = false
      for (const entry of sessionEntries) {
        if (entry.handled || time - entry.time > windowMs) continue
        entry.handled = true
        sessionUnseen.delete(entry)
        changed = true
        if (entry.id !== undefined) dirty.add(entry)
      }
      if (changed) {
        countTimer ??= setTimeout(flushCounts, 1000)
        emit()
      }
    },
    subscribe(listener) {
      listeners.add(listener)
      return () => listeners.delete(listener)
    },
    async entries() {
      await logger.flush()
      const store = options.store()
      if (!store) return [...sessionEntries]
      try {
        return await store.all()
      } catch {
        return [...sessionEntries]
      }
    },
    async clear() {
      await logger.flush()
      recent.clear()
      sessionEntries.length = 0
      sessionUnseen.clear()
      dirty.clear()
      write((store) => store.clear())
      await pending
      emit()
    },
    async flush() {
      if (countTimer) {
        clearTimeout(countTimer)
        flushCounts()
      }
      await pending
    },
  }
  return logger
}
