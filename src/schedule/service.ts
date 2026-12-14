/**
 * Scheduled refresh in the running app: reads what is scheduled in the active workbook
 * (schedule entries, and connections' own refresh settings), keeps the engine's items in step,
 * runs batches through the connections, queries and pivots features, and records each run's
 * status in the workbook.
 *
 * Consent (Wave 4c rules): nothing scheduled runs for a workbook whose automatic refresh waits
 * for the user (opened from a file or other stored data, shared, or with a connection or query
 * a collaborator changed). The connections controller owns that decision; this service only
 * asks it, and shows the consent bar ("Scheduled refresh paused until you allow it").
 */
import type { FUniver } from '@univerjs/presets'
import { describeProvenance, provenanceOf } from '../security/provenance'
import { hideNotice, showNotice } from '../security/notice'
import type { KeyedResourceStore, KeyedStoreEvent } from '../util/keyed-resource'
import { dependencyOrder, type EngineHost, type EngineItem, ScheduleEngine } from './engine'
import { emitScheduledRun, setBackgroundNeed } from './events'
import { connectionSchedule, type ItemKind, keyOf, parseKey, type Schedule } from './model'

/** What this service needs from the connections controller (src/connections/controller.ts). */
export interface ConnectionsPort {
  store: { list(unitId: string): Array<{ id: string; name: string; refresh: { mode: string; minutes?: number }; lastRefreshed?: string | null }> }
  refresh(id: string, options?: { interactive?: boolean; dependents?: boolean }): Promise<boolean>
  automaticAllowed(unitId?: string | null): boolean
  awaitingConsentFor(unitId: string | null): boolean
  allowAutomatic(): void
  scheduleEdited(unitId: string): void
  requireConsent(unitId: string): void
  remoteChange(unitId: string, what: 'connection' | 'query' | 'schedule', id: string): void
  setScheduleDelegate(delegate: import('../connections/controller').ScheduleDelegate | null): void
  isRunning(id: string): boolean
  subscribe(listener: () => void): () => void
}

export interface QueryLike {
  id: string
  name: string
  lastRefreshed?: string | null
  loadOptions?: { refreshWithSource?: boolean }
}

export interface QueriesPort {
  store: { list(unitId: string): QueryLike[] }
  refresh(id: string, options?: { interactive?: boolean; sources?: boolean; dependents?: boolean }): Promise<boolean>
  isRunning(id: string): boolean
  subscribe(listener: () => void): () => void
  /** Query ids in dependency order (every query after those it uses). */
  order(unitId: string): string[]
  /** Queries re-run after these queries or connections refreshed (with their dependents). */
  dependentsOf(unitId: string, ids: { connections: string[]; queries: string[] }): string[]
  /** Whether a query reads one of these connections (so their refresh already re-ran it). */
  readsConnections(unitId: string, queryId: string, connectionIds: string[]): boolean
}

export interface PivotsPort {
  list(unitId: string): Array<{ id: string; name: string }>
  refresh(id: string, options?: { announce?: boolean }): Promise<boolean>
  subscribe(listener: () => void): () => void
}

export interface ScheduleServiceOptions {
  connections(): ConnectionsPort | null
  queries(): QueriesPort | null
  pivots(): PivotsPort | null
  host?: Partial<Omit<EngineHost, 'run'>>
  /** Opens the Schedules dialog (the consent bar's Review button). */
  openDialog?(): void
}

/** One row of the Schedules dialog. */
export interface ScheduledRow {
  key: string
  kind: ItemKind
  id: string
  name: string
  schedule: Schedule
  /** From the connection's own refresh setting (no schedule entry). */
  fromConnection: boolean
  nextRun: number | null
  lastRun: number | null
  lastResult: 'ok' | 'error' | null
  running: boolean
  /** Waiting for the user to allow automatic refresh. */
  blocked: boolean
}

const time = (iso: string | null | undefined): number | null => {
  const ms = iso ? Date.parse(iso) : NaN
  return Number.isFinite(ms) ? ms : null
}

export function browserEngineHost(): Omit<EngineHost, 'run'> {
  // The desktop shell keeps timers running while the window is hidden or minimised (it turns off
  // background throttling while something is scheduled); a browser tab pauses while hidden and
  // runs what fell due once it is shown again.
  const desktop = typeof window !== 'undefined' && typeof (window as { desktop?: unknown }).desktop === 'object'
  return {
    now: () => Date.now(),
    setTimeout: (fn, ms) => window.setTimeout(fn, ms),
    clearTimeout: (handle) => window.clearTimeout(handle as number),
    active: () => desktop || typeof document === 'undefined' || document.visibilityState !== 'hidden',
    onActiveChange: (fn) => {
      if (typeof document === 'undefined') return () => {}
      document.addEventListener('visibilitychange', fn)
      return () => document.removeEventListener('visibilitychange', fn)
    },
  }
}

export class ScheduleService {
  readonly engine: ScheduleEngine
  private readonly listeners = new Set<() => void>()
  private version = 0
  private readonly stops: Array<() => void> = []
  private unitId: string | null = null
  /** Workbooks whose "on open" pass has run in this session. */
  private readonly opened = new Set<string>()
  private hooked: ConnectionsPort | null = null

  constructor(private readonly api: FUniver, readonly store: KeyedResourceStore<Schedule>, private readonly options: ScheduleServiceOptions) {
    const host = { ...browserEngineHost(), ...options.host }
    this.engine = new ScheduleEngine({ ...host, run: (items) => this.run(items, false) })
    this.stops.push(this.engine.subscribe(() => this.bump()))
    this.stops.push(store.subscribe((event) => this.onStore(event)))
    const created = api.addEvent(api.Event.WorkbookCreated, () => setTimeout(() => this.sync(), 0))
    const gone = api.addEvent(api.Event.WorkbookDisposed, () => this.sync())
    this.stops.push(() => created.dispose(), () => gone.dispose())
    this.hook()
  }

  /** Takes over timing from the connections controller (it may install after this). */
  hook(): void {
    const connections = this.options.connections()
    if (!connections || connections === this.hooked) return
    this.hooked = connections
    connections.setScheduleDelegate({
      sync: () => this.sync(),
      opened: (unitId) => this.open(unitId),
      nextRunAt: (id) => this.engine.state(keyOf('connection', id))?.dueAt ?? null,
      hasSchedules: (unitId) => this.store.list(unitId).length > 0,
      consentNeeded: (unitId) => this.consentNeeded(unitId),
    })
    this.stops.push(connections.subscribe(() => this.bump()))
    this.stops.push(() => connections.setScheduleDelegate(null))
  }

  // ------------------------------------------------------------ state for the dialog

  readonly subscribe = (listener: () => void): (() => void) => {
    this.listeners.add(listener)
    return () => this.listeners.delete(listener)
  }

  readonly getVersion = (): number => this.version

  bump(): void {
    this.version++
    for (const listener of [...this.listeners]) listener()
  }

  activeUnitId(): string | null {
    return this.api.getActiveWorkbook()?.getId() ?? null
  }

  /** Whether scheduled refresh of the active workbook waits for the user. */
  blocked(unitId = this.activeUnitId()): boolean {
    const connections = this.options.connections()
    if (!unitId || !connections) return false
    return !connections.automaticAllowed(unitId)
  }

  awaitingConsent(unitId = this.activeUnitId()): boolean {
    return !!this.options.connections()?.awaitingConsentFor(unitId)
  }

  allow(): void {
    this.options.connections()?.allowAutomatic()
  }

  /** Every item that could be scheduled in the active workbook, with its schedule (or null). */
  items(unitId = this.activeUnitId()): Array<{ key: string; kind: ItemKind; id: string; name: string; schedule: Schedule | null; fromConnection: boolean; lastRun: number | null }> {
    if (!unitId) return []
    const out: ReturnType<ScheduleService['items']> = []
    const entry = (key: string) => this.store.get(unitId, key)
    for (const c of this.options.connections()?.store.list(unitId) ?? []) {
      const key = keyOf('connection', c.id)
      const own = entry(key)
      const derived = own ? null : connectionSchedule(c.refresh)
      out.push({ key, kind: 'connection', id: c.id, name: c.name, schedule: own ?? derived, fromConnection: !own && !!derived, lastRun: latest(time(own?.lastRun), time(c.lastRefreshed)) })
    }
    for (const q of this.options.queries()?.store.list(unitId) ?? []) {
      const key = keyOf('query', q.id)
      const own = entry(key)
      out.push({ key, kind: 'query', id: q.id, name: q.name, schedule: own, fromConnection: false, lastRun: latest(time(own?.lastRun), time(q.lastRefreshed)) })
    }
    for (const p of this.options.pivots()?.list(unitId) ?? []) {
      const key = keyOf('pivot', p.id)
      const own = entry(key)
      out.push({ key, kind: 'pivot', id: p.id, name: p.name, schedule: own, fromConnection: false, lastRun: time(own?.lastRun) })
    }
    return out
  }

  /** The scheduled items, in run order, for the dialog. */
  rows(unitId = this.activeUnitId()): ScheduledRow[] {
    const blocked = this.blocked(unitId)
    const ranks = this.ranks(unitId)
    const rows = this.items(unitId).filter((item) => item.schedule).map((item) => {
      const state = this.engine.state(item.key)
      const own = unitId ? this.store.get(unitId, item.key) : null
      const lastOk = state?.lastOk
      return {
        key: item.key, kind: item.kind, id: item.id, name: item.name, schedule: item.schedule!, fromConnection: item.fromConnection,
        nextRun: blocked ? null : state?.dueAt ?? null,
        lastRun: latest(state?.lastRun ?? null, item.lastRun),
        lastResult: lastOk === true ? 'ok' as const : lastOk === false ? 'error' as const : own?.lastResult ?? null,
        running: this.isRunning(item.key),
        blocked,
        rank: ranks.get(item.key) ?? 0,
      }
    })
    return dependencyOrder(rows).map(({ rank: _rank, ...row }) => row)
  }

  isRunning(key: string): boolean {
    if (this.engine.isRunning(key)) return true
    const parsed = parseKey(key)
    if (!parsed) return false
    if (parsed.kind === 'connection') return !!this.options.connections()?.isRunning(parsed.id)
    if (parsed.kind === 'query') return !!this.options.queries()?.isRunning(parsed.id)
    return false
  }

  // ------------------------------------------------------------ editing

  /** Sets (or removes) an item's schedule as one undo step; for a connection's own setting, removing turns it off. */
  setSchedule(key: string, schedule: Schedule | null, label?: string): boolean {
    const unitId = this.activeUnitId()
    const parsed = parseKey(key)
    if (!unitId || !parsed) return false
    const before = this.store.get(unitId, key)
    const next = schedule ? { ...schedule, ...(before?.lastRun ? { lastRun: before.lastRun } : {}), ...(before?.lastResult ? { lastResult: before.lastResult } : {}) } : null
    const name = this.items(unitId).find((item) => item.key === key)?.name ?? parsed.id
    const ok = this.store.set(unitId, key, next, { label: label ?? (schedule ? `Schedule ${name}` : `Remove schedule of ${name}`) })
    if (ok && schedule) this.options.connections()?.scheduleEdited(unitId)
    this.sync()
    return ok
  }

  setPaused(key: string, paused: boolean): boolean {
    const item = this.items().find((candidate) => candidate.key === key)
    if (!item?.schedule) return false
    const next: Schedule = { ...item.schedule }
    if (paused) next.paused = true
    else delete next.paused
    return this.setSchedule(key, next, `${paused ? 'Pause' : 'Resume'} schedule of ${item.name}`)
  }

  /** Run now (a person asked): runs even while paused or waiting for consent, as a manual refresh would. */
  runNow(key: string): Promise<boolean> {
    const unitId = this.activeUnitId()
    const item = this.items(unitId).find((candidate) => candidate.key === key)
    if (!unitId || !item) return Promise.resolve(false)
    const engineItem: EngineItem = { key, kind: item.kind, schedule: item.schedule ?? { mode: 'open' }, lastRun: item.lastRun, rank: this.ranks(unitId).get(key) }
    return (this.engine.state(key) ? this.engine.runNow([engineItem]) : this.run([engineItem], true)).then((results) => results.get(key) ?? false)
  }

  // ------------------------------------------------------------ timing

  /** Points the engine at the active workbook's scheduled items (none while consent is pending). */
  sync(): void {
    this.hook()
    const unitId = this.activeUnitId()
    if (unitId !== this.unitId) {
      this.unitId = unitId
      this.engine.setItems([])
    }
    const allowed = !!unitId && !this.blocked(unitId)
    const items = allowed ? this.engineItems(unitId!) : []
    this.engine.setItems(items)
    setBackgroundNeed('schedules', items.some((item) => item.schedule.mode !== 'open' && !item.schedule.paused))
    this.bump()
  }

  /** Automatic refresh was allowed (or the workbook opened allowed): run "on open" and missed items once. */
  open(unitId: string): void {
    if (unitId !== this.activeUnitId() || this.blocked(unitId)) return
    this.opened.add(unitId)
    this.engine.setItems(this.engineItems(unitId), { opening: true })
    this.bump()
  }

  private engineItems(unitId: string): EngineItem[] {
    const ranks = this.ranks(unitId)
    return this.items(unitId).filter((item) => item.schedule).map((item) => ({ key: item.key, kind: item.kind, schedule: item.schedule!, lastRun: item.lastRun, rank: ranks.get(item.key) }))
  }

  private ranks(unitId: string | null): Map<string, number> {
    const ranks = new Map<string, number>()
    if (!unitId) return ranks
    this.options.queries()?.order(unitId).forEach((id, index) => ranks.set(keyOf('query', id), index))
    return ranks
  }

  private onStore(event: KeyedStoreEvent): void {
    if (event.type === 'loaded') {
      // A workbook arriving with schedules: they wait for the user like timed connections do.
      if (this.store.list(event.unitId).length) this.options.connections()?.requireConsent(event.unitId)
    } else if (event.type === 'unloaded') this.opened.delete(event.unitId)
    else if (event.type === 'changed' && event.remote && event.definitionChanged) this.options.connections()?.remoteChange(event.unitId, 'schedule', event.id)
    this.sync()
  }

  private consentNeeded(unitId: string): void {
    if (typeof document === 'undefined') return
    // After the workbook is in place and active.
    setTimeout(() => {
      if (!this.awaitingConsent(unitId) || this.activeUnitId() !== unitId) return
      showNotice({
        key: `connections:${unitId}`,
        message: `Scheduled refresh paused until you allow it. This workbook was ${describeProvenance(provenanceOf(unitId))} and refreshes data by itself (on open or on a schedule), which runs on this computer with your data sources.`,
        enableLabel: 'Allow refresh',
        onEnable: () => this.allow(),
        laterLabel: 'Review',
        onLater: () => this.options.openDialog?.(),
      })
    }, 0)
  }

  // ------------------------------------------------------------ running

  /**
   * Runs a batch in dependency order. Connections refresh with their dependents (the queries
   * reading them), so a query that already ran that way is not run again; queries likewise.
   */
  private async run(items: EngineItem[], interactive: boolean): Promise<Map<string, boolean>> {
    const results = new Map<string, boolean>()
    const unitId = this.activeUnitId()
    if (!unitId) return results
    if (!interactive && this.blocked(unitId)) return results
    const connections = this.options.connections()
    const queries = this.options.queries()
    const pivots = this.options.pivots()
    const refreshedConnections: string[] = []
    const done = new Set<string>()
    for (const item of dependencyOrder(items)) {
      // The workbook was closed or replaced meanwhile: stop.
      if (this.activeUnitId() !== unitId) break
      const parsed = parseKey(item.key)
      if (!parsed) continue
      let ok = false
      try {
        if (parsed.kind === 'connection' && connections) {
          ok = await connections.refresh(parsed.id, { interactive })
          if (ok) {
            refreshedConnections.push(parsed.id)
            for (const id of queries?.dependentsOf(unitId, { connections: [parsed.id], queries: [] }) ?? []) done.add(id)
          }
        } else if (parsed.kind === 'query' && queries) {
          if (done.has(parsed.id)) ok = true
          else {
            const sources = !queries.readsConnections(unitId, parsed.id, refreshedConnections)
            ok = await queries.refresh(parsed.id, { interactive, sources })
            if (ok) for (const id of queries.dependentsOf(unitId, { connections: [], queries: [parsed.id] })) done.add(id)
          }
        } else if (parsed.kind === 'pivot' && pivots) {
          ok = await pivots.refresh(parsed.id, { announce: interactive })
        }
      } catch (error) {
        console.warn('Scheduled refresh failed', error)
        ok = false
      }
      results.set(item.key, ok)
      this.record(unitId, item.key, ok)
    }
    if (results.size) emitScheduledRun({ unitId, results: Object.fromEntries(results) })
    return results
  }

  /** The status of a run, in the item's schedule entry (not an undo step; marks the workbook changed). */
  private record(unitId: string, key: string, ok: boolean): void {
    const entry = this.store.get(unitId, key)
    if (!entry || this.activeUnitId() !== unitId) return
    this.store.set(unitId, key, { ...entry, lastRun: new Date(this.engineNow()).toISOString(), lastResult: ok ? 'ok' : 'error' }, { undoable: false })
  }

  private engineNow(): number {
    return this.options.host?.now?.() ?? Date.now()
  }

  dispose(): void {
    for (const unitId of this.opened) hideNotice(`connections:${unitId}`)
    this.stops.forEach((stop) => stop())
    this.engine.dispose()
    this.listeners.clear()
    setBackgroundNeed('schedules', false)
  }
}

function latest(a: number | null, b: number | null): number | null {
  if (a === null) return b
  if (b === null) return a
  return Math.max(a, b)
}
