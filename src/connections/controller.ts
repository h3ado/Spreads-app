/**
 * Data connections in the running app: creating, editing and deleting them,
 * refreshing (one, all, on open, on a timer) and writing results into cells or
 * DuckDB. The side panel renders from this; `window.__connections` drives it in
 * development builds.
 *
 * Automatic refresh (on open, timed) of a workbook that came from a file waits
 * until the user allows it in the panel: a workbook from elsewhere should not
 * start fetching addresses or querying databases by itself. Connections the
 * user creates or edits in this session are allowed straight away.
 *
 * In a shared workbook, a collaborator who adds or changes a connection or a
 * query (src/collab) would otherwise have it run on this machine, with this
 * user's data sources and secrets. Such a change pauses the workbook's
 * automatic refresh again until the user allows it, and a changed connection
 * does not run at all (not even from Refresh All) until the user approves it.
 */
import type { FUniver, Injector, Univer } from '@univerjs/presets'
import { ConnectionFetchError, type FetchedTable, fetchConnectionTable, fetchSources, type SourcesInfo } from './client'
import { tableToCsv, withColumnTypes } from './convert'
import { type Connection, type ConnectionKind, fetchRequestOf, newConnectionId, settingsProblem, suggestName } from './model'
import { hideNotice, showNotice } from '../security/notice'
import { browserSchedulerHost, RefreshScheduler, type SchedulerHost } from './scheduler'
import { loadIntoSheetChecked } from './sheet'
import type { ConnectionStore } from './store'

export const PREVIEW_ROWS = 100

type Engine = { univer: Univer; univerAPI: FUniver }

/** The parts of the data controller (src/data) a DuckDB destination uses. */
export interface DuckDbTarget {
  importFile(file: File, options: { name?: string; replaceId?: string; format?: 'csv' }): Promise<{ id: string; name: string; rowCount: number }>
  table(tableId: string, unitId?: string | null): { id: string; name: string } | null
}

export interface ControllerOptions {
  /** Asks a yes/no question (default window.confirm). */
  confirm?: (message: string) => boolean
  notify?: (text: string, kind: 'success' | 'info' | 'warning' | 'error') => void
  fetchImpl?: typeof fetch
  schedulerHost?: (refresh: (id: string) => Promise<boolean>) => SchedulerHost
  duckdb?: () => Promise<DuckDbTarget>
  /** Opens the side panel (the app's sidebar; tests leave it out). */
  openPanel?: () => void
  now?: () => Date
}

export interface RefreshOptions {
  /** A person asked for it: overwriting other cells is asked about instead of refused. */
  interactive?: boolean
  /** Also re-run what depends on the connection (queries, see `onRefreshed`); default true. */
  dependents?: boolean
}

/** After connections refreshed: `all` for Refresh All (everything that refreshes should run). */
export interface RefreshedEvent {
  unitId: string
  connectionIds: string[]
  all: boolean
  interactive: boolean
}
export type RefreshedHook = (event: RefreshedEvent) => Promise<{ refreshed: number; failed: number }>

/**
 * The app-wide scheduler (src/schedule) when it is installed: it then times connections too
 * (from their own refresh setting or a schedule), and this controller's own timer stays idle.
 */
export interface ScheduleDelegate {
  /** The active workbook's connections, or whether automatic refresh is allowed, changed. */
  sync(): void
  /** Automatic refresh of `unitId` was just allowed: run its "on open" and missed items. */
  opened(unitId: string): void
  /** When a connection refreshes next by the clock (null: not scheduled or paused). */
  nextRunAt(connectionId: string): number | null
  /** Whether the workbook has schedules of its own (queries, pivots, schedule entries). */
  hasSchedules(unitId: string): boolean
  /** Automatic refresh of `unitId` waits for the user: show the consent bar. */
  consentNeeded(unitId: string): void
}

export type PanelRequest = { mode: 'list' } | { mode: 'create'; kind: ConnectionKind } | { mode: 'edit'; id: string }

const messageOf = (error: unknown) => (error instanceof Error ? error.message : String(error))

export class ConnectionsController {
  private readonly listeners = new Set<() => void>()
  private version = 0
  private readonly running = new Map<string, Promise<boolean>>()
  private readonly aborts = new Map<string, AbortController>()
  /** Workbooks whose automatic refresh the user allowed (or that were made in this session). */
  private readonly allowed = new Set<string>()
  /** Workbooks loaded with automatic refresh that is waiting to be allowed. */
  private readonly pending = new Set<string>()
  /** Per workbook: connections a collaborator added or changed that the user has not approved yet. */
  private readonly unapproved = new Map<string, Set<string>>()
  private scheduler: RefreshScheduler
  private schedulerUnit: string | null = null
  private sourcesInfo: SourcesInfo | null = null
  private readonly stops: Array<() => void> = []
  private readonly hooks = new Set<RefreshedHook>()
  private delegate: ScheduleDelegate | null = null
  request: PanelRequest = { mode: 'list' }

  constructor(private readonly engine: Engine, readonly store: ConnectionStore, private readonly options: ControllerOptions = {}) {
    const hostFor = options.schedulerHost ?? browserSchedulerHost
    this.scheduler = new RefreshScheduler(hostFor((id) => this.timedRefresh(id)))
    this.stops.push(store.subscribe((event) => {
      if (event.type === 'loaded') this.onLoaded(event.unitId)
      if (event.type === 'unloaded') {
        this.allowed.delete(event.unitId)
        this.pending.delete(event.unitId)
        this.unapproved.delete(event.unitId)
      }
      if (event.type === 'changed' && event.remote && event.definitionChanged) this.remoteChange(event.unitId, 'connection', event.id)
      this.syncSchedule()
      this.bump()
    }))
    const api = engine.univerAPI
    const focus = api.addEvent(api.Event.WorkbookCreated, () => setTimeout(() => this.syncSchedule(), 0))
    const gone = api.addEvent(api.Event.WorkbookDisposed, () => this.syncSchedule())
    this.stops.push(() => focus.dispose(), () => gone.dispose())
  }

  private get injector(): Injector {
    return this.engine.univer.__getInjector()
  }

  // ------------------------------------------------------------ state for the panel

  readonly subscribe = (listener: () => void): (() => void) => {
    this.listeners.add(listener)
    return () => this.listeners.delete(listener)
  }

  readonly getVersion = (): number => this.version

  private bump(): void {
    this.version++
    for (const listener of [...this.listeners]) listener()
  }

  activeUnitId(): string | null {
    return this.engine.univerAPI.getActiveWorkbook()?.getId() ?? null
  }

  list(): Connection[] {
    const unitId = this.activeUnitId()
    return unitId ? this.store.list(unitId) : []
  }

  get(id: string): Connection | null {
    const unitId = this.activeUnitId()
    return unitId ? this.store.connection(unitId, id) : null
  }

  /** Sheets of the active workbook, for the destination picker. */
  sheets(): Array<{ id: string; name: string }> {
    return (this.engine.univerAPI.getActiveWorkbook()?.getSheets() ?? []).map((sheet) => ({ id: sheet.getSheetId(), name: sheet.getSheetName() }))
  }

  sheetName(sheetId: string): string | null {
    return this.sheets().find((sheet) => sheet.id === sheetId)?.name ?? null
  }

  isRunning(id: string): boolean {
    return this.running.has(id)
  }

  /** Whether automatic refresh of the active workbook waits for the user's go-ahead. */
  awaitingConsent(): boolean {
    const unitId = this.activeUnitId()
    return !!unitId && this.pending.has(unitId)
  }

  nextRefreshAt(id: string): number | null {
    if (this.delegate) return this.delegate.nextRunAt(id)
    return this.scheduler.schedule()[id]?.dueAt ?? null
  }

  /** Whether automatic refresh may run for this workbook (allowed, or made in this session). */
  automaticAllowed(unitId = this.activeUnitId()): boolean {
    return !!unitId && this.allowed.has(unitId) && !this.pending.has(unitId)
  }

  /** Whether automatic refresh of this workbook waits for the user's go-ahead. */
  awaitingConsentFor(unitId: string | null): boolean {
    return !!unitId && this.pending.has(unitId)
  }

  /** Hands timing to the app-wide scheduler (src/schedule); null takes it back. */
  setScheduleDelegate(delegate: ScheduleDelegate | null): void {
    this.delegate = delegate
    this.syncSchedule()
  }

  /**
   * The user set up a schedule in this session. Like saving a timed connection, that allows
   * automatic refresh, unless the workbook is waiting for consent: that needs the Allow button.
   */
  scheduleEdited(unitId: string): void {
    if (this.pending.has(unitId)) return
    this.allow(unitId)
    this.syncSchedule()
    this.bump()
  }

  /**
   * A workbook's schedules loaded after its connections (src/schedule): automatic refresh
   * waits for the user unless it was already allowed.
   */
  requireConsent(unitId: string): void {
    if (this.allowed.has(unitId) || this.pending.has(unitId)) return
    this.pending.add(unitId)
    this.syncSchedule()
    this.bump()
    this.delegate?.consentNeeded(unitId)
  }

  private notify(text: string, kind: 'success' | 'info' | 'warning' | 'error' = 'info'): void {
    if (this.options.notify) this.options.notify(text, kind)
    else this.engine.univerAPI.showMessage({ content: text, type: kind as never, duration: kind === 'error' ? 6000 : 4000 })
  }

  private confirm(message: string): boolean {
    return (this.options.confirm ?? ((text: string) => window.confirm(text)))(message)
  }

  async sources(force = false): Promise<SourcesInfo | null> {
    if (!this.sourcesInfo || force) {
      this.sourcesInfo = await fetchSources(this.options.fetchImpl)
      this.bump()
    }
    return this.sourcesInfo
  }

  cachedSources(): SourcesInfo | null {
    return this.sourcesInfo
  }

  // ------------------------------------------------------------ panel

  openPanel(request: PanelRequest = { mode: 'list' }): void {
    this.request = request
    this.options.openPanel?.()
    this.bump()
  }

  // ------------------------------------------------------------ editing

  /** A new connection's starting values, aimed at the active cell. */
  draft(kind: ConnectionKind): Connection {
    const sheet = this.engine.univerAPI.getActiveWorkbook()?.getActiveSheet()
    const cell = sheet?.getSelection()?.getCurrentCell()
    return {
      id: newConnectionId(),
      name: '',
      kind,
      settings: kind === 'rest' ? { method: 'GET', format: 'json' } : kind === 'url-csv' || kind === 'google-sheets' ? { csv: { header: true } } : {},
      destination: { kind: 'sheet', sheetId: sheet?.getSheetId() ?? '', row: cell?.actualRow ?? 0, column: cell?.actualColumn ?? 0, table: false },
      refresh: { mode: 'manual' },
    }
  }

  /**
   * Saves a connection (new or edited) as one undo step. The status fields of an
   * existing one are kept. Returns an error message, or null.
   */
  save(connection: Connection): string | null {
    const unitId = this.activeUnitId()
    if (!unitId) return 'No workbook is open.'
    const problem = settingsProblem(connection.kind, connection.settings)
    if (problem) return problem
    if (connection.destination.kind === 'duckdb' && !/^[A-Za-z_][A-Za-z0-9_]*$/.test(connection.destination.table)) return 'A data table name uses letters, digits and _ and starts with a letter.'
    const existing = this.store.connection(unitId, connection.id)
    const name = connection.name.trim() || suggestName(connection.kind, connection.settings)
    const next: Connection = existing
      ? { ...connection, name, lastRefreshed: existing.lastRefreshed, lastError: existing.lastError, rowCount: existing.rowCount, truncated: existing.truncated, area: existing.area, tableId: existing.tableId }
      : { ...connection, name }
    for (const key of Object.keys(next) as Array<keyof Connection>) if (next[key] === undefined) delete next[key]
    this.store.set(unitId, connection.id, next)
    // Made or changed here by the user (who saw its settings in the editor): it may run.
    this.unapproved.get(unitId)?.delete(connection.id)
    if (next.refresh.mode !== 'manual') this.allow(unitId)
    this.syncSchedule()
    return null
  }

  /** Removes a connection; the data it loaded stays where it is. One undo step. */
  remove(id: string): void {
    const unitId = this.activeUnitId()
    if (!unitId) return
    this.aborts.get(id)?.abort()
    this.store.set(unitId, id, null)
    this.syncSchedule()
  }

  // ------------------------------------------------------------ fetching

  /** The first rows, for the preview before loading. */
  async preview(connection: Pick<Connection, 'kind' | 'settings'>, signal?: AbortSignal): Promise<FetchedTable> {
    const problem = settingsProblem(connection.kind, connection.settings)
    if (problem) throw new Error(problem)
    return fetchConnectionTable(fetchRequestOf(connection, PREVIEW_ROWS), { signal, fetchImpl: this.options.fetchImpl })
  }

  /**
   * Refreshes one connection: fetch, then write (one undo step for a sheet
   * destination). A refresh already running for it is shared, never doubled.
   * Resolves true on success.
   */
  refresh(id: string, options: RefreshOptions = {}): Promise<boolean> {
    const running = this.running.get(id)
    if (running) return running
    const unitId = this.activeUnitId()
    if (unitId && !this.approve(unitId, id, !!options.interactive)) return Promise.resolve(false)
    const promise = this.doRefresh(id, options).then(async (ok) => {
      if (ok && unitId && options.dependents !== false) await this.runHooks({ unitId, connectionIds: [id], all: false, interactive: !!options.interactive })
      return ok
    }).finally(() => {
      this.running.delete(id)
      this.aborts.delete(id)
      this.bump()
    })
    this.running.set(id, promise)
    this.bump()
    return promise
  }

  async refreshAll(options: RefreshOptions = { interactive: true }): Promise<{ refreshed: number; failed: number }> {
    const unitId = this.activeUnitId()
    const ids = unitId ? this.store.list(unitId).map((c) => c.id) : []
    if (!ids.length && !this.hooks.size) {
      this.notify('This workbook has no data connections. Use Data > Get Data to add one.', 'info')
      return { refreshed: 0, failed: 0 }
    }
    let refreshed = 0
    let failed = 0
    const done: string[] = []
    // One at a time: results may sit next to each other and the server limits parallel fetches.
    for (const id of ids) {
      if (await this.refresh(id, { ...options, dependents: false })) {
        refreshed++
        done.push(id)
      } else failed++
    }
    // Then everything that depends on them (queries), each once, in dependency order.
    const more = unitId ? await this.runHooks({ unitId, connectionIds: done, all: true, interactive: !!options.interactive }) : { refreshed: 0, failed: 0 }
    if (options.interactive) {
      const total = refreshed + more.refreshed
      const failures = failed + more.failed
      if (!ids.length && !total && !failures) this.notify('This workbook has no data connections or queries. Use Data > Get Data to add one.', 'info')
      else this.notify(failures ? `${total} refreshed, ${failures} failed. See Data > Connections and Queries.` : `Refreshed ${refreshed} connection${refreshed === 1 ? '' : 's'}${more.refreshed ? ` and ${more.refreshed} quer${more.refreshed === 1 ? 'y' : 'ies'}` : ''}.`, failures ? 'warning' : 'success')
    }
    return { refreshed: refreshed + more.refreshed, failed: failed + more.failed }
  }

  /** Runs after connections refresh; src/query re-runs the queries that read them. */
  onRefreshed(hook: RefreshedHook): () => void {
    this.hooks.add(hook)
    return () => this.hooks.delete(hook)
  }

  private async runHooks(event: RefreshedEvent): Promise<{ refreshed: number; failed: number }> {
    let refreshed = 0
    let failed = 0
    for (const hook of [...this.hooks]) {
      try {
        const result = await hook(event)
        refreshed += result.refreshed
        failed += result.failed
      } catch (error) {
        failed++
        console.warn('After-refresh hook failed', error)
      }
    }
    return { refreshed, failed }
  }

  cancel(id: string): void {
    this.aborts.get(id)?.abort()
  }

  private async doRefresh(id: string, options: RefreshOptions): Promise<boolean> {
    const unitId = this.activeUnitId()
    const connection = unitId ? this.store.connection(unitId, id) : null
    if (!unitId || !connection) return false
    const abort = new AbortController()
    this.aborts.set(id, abort)
    const fail = (message: string) => {
      // Still the same workbook and connection: record the error (marks the workbook changed, no undo step).
      if (this.store.connection(unitId, id)) this.store.update(unitId, id, { lastError: message }, { undoable: false })
      if (options.interactive) this.notify(`${connection.name}: ${message}`, 'error')
      this.scheduler.refreshed(id, false)
      return false
    }
    let table: FetchedTable
    try {
      table = await fetchConnectionTable(fetchRequestOf(connection), { signal: abort.signal, fetchImpl: this.options.fetchImpl })
    } catch (error) {
      if ((error as DOMException)?.name === 'AbortError') return fail('Cancelled.')
      return fail(error instanceof ConnectionFetchError ? error.message : `Could not fetch the data: ${messageOf(error)}`)
    }
    // The workbook may have been closed, or the connection edited or removed, while fetching.
    const current = this.store.connection(unitId, id)
    if (!current || this.activeUnitId() !== unitId) return false
    table = withColumnTypes(table, current.columnTypes, true)
    try {
      if (current.destination.kind === 'duckdb') await this.loadIntoDuckDb(unitId, current, table)
      else if (!this.loadIntoSheet(unitId, current, table, options)) return false
    } catch (error) {
      return fail(messageOf(error))
    }
    if (options.interactive && table.truncated) this.notify(`${current.name}: only the first ${table.rows.length.toLocaleString()} rows were loaded (the row limit).`, 'warning')
    this.scheduler.refreshed(id, true)
    return true
  }

  private status(table: FetchedTable): Partial<Connection> {
    return { lastRefreshed: (this.options.now?.() ?? new Date()).toISOString(), lastError: null, rowCount: table.rows.length, truncated: table.truncated }
  }

  /** @returns false when the user declined to overwrite cells */
  private loadIntoSheet(unitId: string, connection: Connection, table: FetchedTable, options: RefreshOptions): boolean {
    if (connection.destination.kind !== 'sheet') return false
    const status = this.status(table)
    const result = loadIntoSheetChecked(this.injector, unitId, connection, table, { interactive: options.interactive, confirm: (message) => this.confirm(message) }, (write) => {
      const { redo, undo } = this.store.mutations(unitId, connection.id, { ...connection, ...status, area: write.area, tableId: write.tableId })
      return { redo, undo }
    })
    if (result === 'declined') {
      this.store.update(unitId, connection.id, { lastError: 'Not refreshed: it would have overwritten other cells.' }, { undoable: false })
      return false
    }
    return true
  }

  private async loadIntoDuckDb(unitId: string, connection: Connection, table: FetchedTable): Promise<void> {
    if (connection.destination.kind !== 'duckdb') return
    if (!this.options.duckdb) throw new Error('The data feature (DuckDB) is not available.')
    const target = await this.options.duckdb()
    const existing = connection.tableId ? target.table(connection.tableId, unitId) : null
    const file = new File([tableToCsv(table)], `${connection.destination.table}.csv`, { type: 'text/csv' })
    const loaded = await target.importFile(file, { name: connection.destination.table, replaceId: existing?.id, format: 'csv' })
    // The rows in DuckDB cannot be put back by undo, so the status is not an undo step either.
    this.store.update(unitId, connection.id, { ...this.status(table), tableId: loaded.id, area: null }, { undoable: false })
  }

  // ------------------------------------------------------------ automatic refresh

  private allow(unitId: string): void {
    this.allowed.add(unitId)
    this.pending.delete(unitId)
  }

  /** Whether a connection changed by a collaborator still waits for the user's approval. */
  needsApproval(id: string, unitId = this.activeUnitId()): boolean {
    return !!unitId && !!this.unapproved.get(unitId)?.has(id)
  }

  /**
   * A connection a collaborator changed runs only once the user approves it: asked when
   * the user refreshes it, never for an automatic refresh. Returns whether it may run.
   */
  private approve(unitId: string, id: string, interactive: boolean): boolean {
    const waiting = this.unapproved.get(unitId)
    if (!waiting?.has(id)) return true
    const connection = this.store.connection(unitId, id)
    if (!interactive || !connection) return false
    const target = connection.kind === 'postgres' ? 'a database query' : 'a web address'
    if (!this.confirm(`"${connection.name}" was added or changed by someone else in this shared workbook. Refreshing it runs ${target} on this computer, with your data sources and their keys.\n\nCheck it in Data > Connections first. Refresh it now?`)) return false
    waiting.delete(id)
    return true
  }

  /**
   * A collaborator added or changed a connection or query of `unitId`: automatic refresh
   * waits for the user's go-ahead again, and a changed connection for their approval.
   * Called by the store events here and by src/query for queries.
   */
  remoteChange(unitId: string, what: 'connection' | 'query' | 'schedule', id: string): void {
    if (what === 'connection') {
      if (!this.store.connection(unitId, id)) {
        this.unapproved.get(unitId)?.delete(id)
        return
      }
      const waiting = this.unapproved.get(unitId) ?? new Set<string>()
      waiting.add(id)
      this.unapproved.set(unitId, waiting)
    }
    const hadConsent = this.allowed.delete(unitId)
    const automatic = this.store.list(unitId).some((c) => c.refresh.mode !== 'manual') || !!this.delegate?.hasSchedules(unitId)
    if (automatic || this.unapproved.get(unitId)?.size) this.pending.add(unitId)
    this.syncSchedule()
    this.bump()
    if (this.activeUnitId() !== unitId || typeof document === 'undefined') return
    const name = what === 'connection' ? this.store.connection(unitId, id)?.name : null
    showNotice({
      key: `connections:${unitId}`,
      message: `Someone else in this shared workbook ${name ? `changed the data connection "${name}"` : what === 'schedule' ? 'changed a refresh schedule' : 'changed a query'}. Automatic refresh${hadConsent ? ' is paused' : ' stays off'} until you allow it: it would run on this computer with your data sources.`,
      enableLabel: 'Allow refresh',
      onEnable: () => this.allowAutomatic(),
      onLater: () => this.openPanel({ mode: 'list' }),
      laterLabel: 'Review',
    })
  }

  /** The user allowed automatic refresh for the active workbook: run the on-open ones now. */
  allowAutomatic(): void {
    const unitId = this.activeUnitId()
    if (!unitId) return
    this.allow(unitId)
    this.unapproved.delete(unitId)
    hideNotice(`connections:${unitId}`)
    this.syncSchedule()
    this.bump()
    if (this.delegate) {
      this.delegate.opened(unitId)
      return
    }
    for (const connection of this.store.list(unitId)) if (connection.refresh.mode === 'open') void this.refresh(connection.id)
  }

  private onLoaded(unitId: string): void {
    const automatic = this.store.list(unitId).filter((c) => c.refresh.mode !== 'manual')
    if ((!automatic.length && !this.delegate?.hasSchedules(unitId)) || this.allowed.has(unitId)) return
    this.pending.add(unitId)
    this.delegate?.consentNeeded(unitId)
    if (!automatic.length) return
    // After the workbook is in place and active.
    setTimeout(() => {
      if (this.pending.has(unitId) && this.activeUnitId() === unitId) this.openPanel({ mode: 'list' })
    }, 0)
  }

  private timedRefresh(id: string): Promise<boolean> {
    return this.refresh(id, { interactive: false })
  }

  /** Points the timer at the active workbook's timed connections. */
  syncSchedule(): void {
    if (this.delegate) {
      this.scheduler.setItems([])
      this.delegate.sync()
      return
    }
    const unitId = this.activeUnitId()
    if (unitId !== this.schedulerUnit) {
      this.schedulerUnit = unitId
      this.scheduler.setItems([])
    }
    const items = unitId && this.allowed.has(unitId)
      ? this.store.list(unitId).filter((c) => c.refresh.mode === 'interval').map((c) => ({ id: c.id, minutes: c.refresh.minutes ?? 60 }))
      : []
    this.scheduler.setItems(items)
  }

  /** For tests: the scheduler's plan. */
  schedule(): ReturnType<RefreshScheduler['schedule']> {
    return this.scheduler.schedule()
  }

  dispose(): void {
    for (const abort of this.aborts.values()) abort.abort()
    this.scheduler.dispose()
    this.hooks.clear()
    this.stops.forEach((stop) => stop())
    this.listeners.clear()
    for (const unitId of this.unapproved.keys()) hideNotice(`connections:${unitId}`)
  }
}
