/**
 * The client half of the sync protocol (the server half is server/collab/hub.mjs),
 * independent of the browser: the page drives it over a WebSocket
 * (src/collab/session.ts), the tests over an in-process hub.
 *
 * Local changes are queued as they happen. One change is "in flight" at a time
 * (sent, not yet acknowledged); the rest wait in `pending`. A remote change that
 * arrives meanwhile is transformed against both (src/collab/ot), applied, and the
 * local ones are transformed past it so they still apply after it on the server.
 * When the server answers `stale`, the in-flight change (already transformed past
 * everything the server had) is sent again on the new revision.
 *
 * Anything that cannot be transformed, a remote change that fails to apply, a
 * view-only refusal or a hash mismatch between replicas ends in a resync: the
 * server's state (snapshot + log) is loaded and the still-pending local changes
 * are re-applied on top; those that no longer apply are dropped with a notice.
 */
import { transform } from './ot/transform'
import { type Mut, Untransformable } from './ot/types'

export type Role = 'owner' | 'edit' | 'view'

export interface LogEntry {
  rev: number
  clientId: string
  changeId: string
  userId: string
  time?: number
  muts: Mut[]
}

export interface PublicUser {
  id: string
  name: string
  color: string
  guest: boolean
}

export interface Peer {
  sessionId: string
  user: PublicUser
  role: Role | null
  sheetId?: string
  ranges?: Array<{ startRow: number; endRow: number; startColumn: number; endColumn: number }>
  cell?: { row: number; column: number } | null
}

export interface MentionNotification {
  id: string
  docId: string
  docName: string
  from: { id: string; name: string; color: string }
  commentId: string
  sheetId: string
  ref: string
  text: string
  at: number
}

/** What the client needs from the spreadsheet it keeps in sync. */
export interface Replica {
  /** Applies remote mutations (already transformed). Throws if one fails. */
  apply(muts: Mut[]): void
  /** Replaces the whole workbook with the server's snapshot, then applies the log entries after it. */
  load(workbook: Record<string, unknown>, entries: LogEntry[]): void
  /** Re-runs this client's own pending mutations after a reload; returns those that applied. */
  replay(muts: Mut[]): Mut[]
  /** Carries the local undo history past remote mutations that were just applied. */
  transformHistory(remote: Mut[]): void
  /** The workbook as saved (for compaction). */
  snapshot(): Record<string, unknown>
  /** A hash of the document's content, equal on replicas holding the same document. */
  hash(): string
}

export type ConnectionState = 'connecting' | 'connected' | 'reconnecting' | 'offline'

export interface ClientStatus {
  connection: ConnectionState
  /** Local changes not yet acknowledged by the server. */
  waiting: number
  role: Role | null
  resyncing: boolean
  rev: number
}

export interface ClientEvents {
  status?(status: ClientStatus): void
  notice?(text: string, kind?: 'info' | 'warning' | 'error'): void
  welcome?(info: { name: string; role: Role; user: PublicUser; sessionId: string; unitId: string }): void
  peers?(peers: Peer[], members: PublicUser[]): void
  presence?(peer: Peer): void
  notify?(notification: MentionNotification): void
  role?(role: Role): void
  /** Access ended (link revoked, document deleted). */
  revoked?(message: string): void
  /** After the workbook was replaced (first load or resync). */
  loaded?(): void
  /** A remote change was applied. */
  remote?(entry: LogEntry): void
}

interface Change {
  muts: Mut[]
}

interface InFlight {
  changeId: string
  muts: Mut[]
  /** How many local changes it carries (for the "n changes waiting" count). */
  count: number
}

type Message = Record<string, any> // eslint-disable-line @typescript-eslint/no-explicit-any

let changeCounter = 0
const newChangeId = () => `${Date.now().toString(36)}-${(changeCounter++).toString(36)}-${Math.random().toString(36).slice(2, 8)}`

export class CollabClient {
  rev = 0
  role: Role | null = null
  inflight: InFlight | null = null
  pending: Change[] = []
  loaded = false
  resyncing = false
  /** Why the last resync happened (tests and the console). */
  lastResync = ''
  resyncCount = 0
  /** Every resync reason this session (tests and the console). */
  readonly resyncs: string[] = []
  private send: ((message: Message) => void) | null = null
  private connection: ConnectionState = 'connecting'
  private compactRequested = false
  private lastHashRev = -1
  private replayInflightOnResync = true

  constructor(
    readonly docId: string,
    readonly clientId: string,
    private readonly replica: Replica,
    private readonly events: ClientEvents = {},
  ) {}

  status(): ClientStatus {
    return { connection: this.connection, waiting: (this.inflight?.count ?? 0) + this.pending.length, role: this.role, resyncing: this.resyncing, rev: this.rev }
  }

  private emitStatus(): void {
    this.events.status?.(this.status())
  }

  get canEdit(): boolean {
    return this.role === 'owner' || this.role === 'edit'
  }

  /** The transport is open: introduce this client (with its revision, so a reconnect only gets what it missed). */
  connected(send: (message: Message) => void): void {
    this.send = send
    this.connection = 'connected'
    // While a resync is due, ask for the whole state instead of a catch-up.
    send({ t: 'hello', docId: this.docId, clientId: this.clientId, ...(this.loaded && !this.resyncing ? { rev: this.rev } : {}), pending: this.inflight ? [this.inflight.changeId] : [] })
    this.emitStatus()
  }

  /** The transport dropped. Local editing goes on; changes queue up until it is back. */
  disconnected(state: 'reconnecting' | 'offline' = 'reconnecting'): void {
    this.send = null
    this.connection = state
    this.emitStatus()
  }

  setConnectionState(state: ConnectionState): void {
    this.connection = state
    this.emitStatus()
  }

  /** Mutations this replica just executed itself (one local change). */
  local(muts: Mut[]): void {
    if (!muts.length) return
    this.pending.push({ muts })
    this.flush()
    this.emitStatus()
  }

  /** Sends the next change when nothing is in flight. */
  flush(): void {
    if (!this.send || this.inflight || !this.pending.length || this.resyncing || !this.loaded) return
    if (!this.canEdit) return
    const muts = this.pending.flatMap((change) => change.muts)
    this.inflight = { changeId: newChangeId(), muts, count: this.pending.length }
    this.pending = []
    this.send({ t: 'submit', changeId: this.inflight.changeId, baseRev: this.rev, muts })
    this.emitStatus()
  }

  receive(message: Message): void {
    switch (message.t) {
      case 'welcome': return this.onWelcome(message)
      case 'op': return this.onOp(message as unknown as LogEntry)
      case 'ack': return this.onAck(message)
      case 'stale': return this.onStale()
      case 'reject': return this.onReject(message)
      case 'state': return this.onState(message)
      case 'peers': return this.events.peers?.(message.peers ?? [], message.members ?? [])
      case 'presence': return this.events.presence?.(message.peer)
      case 'notify': return this.events.notify?.(message.notification)
      case 'compact':
        this.compactRequested = true
        return this.maybeCompact()
      case 'diverged': return this.startResync('Another copy of this workbook differed from yours; reloaded the shared version.', true)
      case 'role':
        this.role = message.role
        this.events.role?.(message.role)
        this.emitStatus()
        return this.flush()
      case 'revoked':
      case 'denied':
        this.events.revoked?.(String(message.message ?? 'Access to this workbook ended.'))
        return
      case 'error':
        this.events.notice?.(String(message.message ?? 'The collaboration server reported an error.'), 'error')
        return
      default:
    }
  }

  private onWelcome(message: Message): void {
    this.role = message.role
    this.events.welcome?.({ name: message.name, role: message.role, user: message.user, sessionId: message.sessionId, unitId: message.unitId })
    const entries = (message.ops ?? []) as LogEntry[]
    if (message.mode === 'full') {
      if (!this.loaded && !this.inflight && !this.pending.length) {
        this.replica.load(message.snapshot.workbook, entries)
        this.rev = message.rev
        this.loaded = true
        this.events.loaded?.()
      } else {
        // The server no longer has the log since our revision (it was compacted), or changes kept
        // from before a page reload are waiting: load the server's state and replay them on top.
        this.applyState(message.snapshot.workbook, entries, message.rev)
      }
    } else {
      for (const entry of entries) this.onOp(entry)
    }
    this.events.peers?.(message.peers ?? [], message.members ?? [])
    for (const notification of message.notifications ?? []) this.events.notify?.(notification)
    // A change sent before the connection dropped and not acknowledged in the catch-up: send it again (the server dedupes).
    if (this.inflight && this.send && !this.resyncing) this.send({ t: 'submit', changeId: this.inflight.changeId, baseRev: this.rev, muts: this.inflight.muts })
    this.flush()
    this.emitStatus()
  }

  private onOp(entry: LogEntry): void {
    if (this.resyncing || !this.loaded) return
    if (entry.rev <= this.rev) return
    if (this.inflight && entry.clientId === this.clientId && entry.changeId === this.inflight.changeId) {
      this.onAck({ changeId: entry.changeId, rev: entry.rev })
      return
    }
    let remote = entry.muts
    let inflight = this.inflight?.muts ?? null
    const pending: Change[] = []
    try {
      if (inflight) [inflight, remote] = transform(inflight, remote)
      for (const change of this.pending) {
        const [mine, theirs] = transform(change.muts, remote)
        pending.push({ muts: mine })
        remote = theirs
      }
    } catch (error) {
      if (error instanceof Untransformable) return this.startResync(`Your edit and one by someone else could not be merged (${error.message}); reloaded the shared version and re-applied your edits.`, true)
      throw error
    }
    if (this.inflight && inflight) this.inflight = { ...this.inflight, muts: inflight }
    this.pending = pending
    try {
      this.replica.apply(remote)
    } catch (error) {
      return this.startResync(`A change from someone else did not apply (${error instanceof Error ? error.message : String(error)}); reloaded the shared version.`, true)
    }
    try {
      this.replica.transformHistory(remote)
    } catch {
      // Undo history is best effort; the replica clears what it cannot carry over.
    }
    this.rev = entry.rev
    this.events.remote?.(entry)
    this.emitStatus()
    this.idle()
  }

  private onAck(message: Message): void {
    if (!this.inflight || message.changeId !== this.inflight.changeId) return
    this.inflight = null
    if (typeof message.rev === 'number' && message.rev > this.rev) this.rev = message.rev
    this.flush()
    this.emitStatus()
    this.idle()
  }

  private onStale(): void {
    if (!this.inflight || !this.send || this.resyncing) return
    this.send({ t: 'submit', changeId: this.inflight.changeId, baseRev: this.rev, muts: this.inflight.muts })
  }

  private onReject(message: Message): void {
    if (!this.inflight || message.changeId !== this.inflight.changeId) return
    if (message.reason === 'view-only') {
      this.inflight = null
      this.pending = []
      this.startResync('You can view this workbook but not edit it; your change was undone.', false)
      return
    }
    // The server refused the change itself: replaying it would fail again.
    this.inflight = null
    this.startResync(`The server refused a change (${String(message.message ?? message.reason)}); reloaded the shared version.`, true)
  }

  /** Asks the server for its whole state; local edits keep queueing meanwhile and are replayed on top. */
  startResync(reason: string, keepPending: boolean): void {
    this.lastResync = reason
    this.resyncCount++
    this.resyncs.push(reason)
    this.events.notice?.(reason, 'warning')
    if (!keepPending) {
      this.inflight = null
      this.pending = []
    }
    this.replayInflightOnResync = keepPending
    if (this.resyncing) return
    this.resyncing = true
    this.emitStatus()
    this.send?.({ t: 'resync' })
  }

  private onState(message: Message): void {
    if (!this.resyncing) return
    this.applyState(message.snapshot.workbook, message.ops ?? [], message.rev)
  }

  private applyState(workbook: Record<string, unknown>, entries: LogEntry[], rev: number): void {
    const own = this.inflight
    const committed = own ? entries.some((entry) => entry.clientId === this.clientId && entry.changeId === own.changeId) : false
    const toReplay = [...(own && !committed && this.replayInflightOnResync ? own.muts : []), ...this.pending.flatMap((change) => change.muts)]
    this.replica.load(workbook, entries)
    this.rev = rev
    this.loaded = true
    this.inflight = null
    this.pending = []
    const applied = toReplay.length ? this.replica.replay(toReplay) : []
    if (applied.length < toReplay.length) this.events.notice?.(`${toReplay.length - applied.length} of your pending edits no longer applied and were dropped.`, 'warning')
    if (applied.length) this.pending = [{ muts: applied }]
    this.resyncing = false
    this.replayInflightOnResync = true
    this.events.loaded?.()
    this.flush()
    this.emitStatus()
    this.idle()
  }

  /** Nothing of ours is outstanding: the replica holds exactly revision `rev`. */
  get isIdle(): boolean {
    return this.loaded && !this.resyncing && !this.inflight && this.pending.length === 0
  }

  private idle(): void {
    if (!this.isIdle) return
    this.maybeCompact()
  }

  private maybeCompact(): void {
    if (!this.compactRequested || !this.isIdle || !this.send || !this.canEdit) return
    this.compactRequested = false
    this.send({ t: 'snapshot', rev: this.rev, workbook: this.replica.snapshot() })
  }

  /** Reports a hash of the document at the current revision (when idle), so the server can spot replicas that differ. */
  reportHash(): boolean {
    if (!this.isIdle || !this.send || this.rev === this.lastHashRev) return false
    this.lastHashRev = this.rev
    const hash = this.replica.hash()
    if (!hash) return false
    this.send({ t: 'hash', rev: this.rev, hash })
    return true
  }

  /** Local changes not yet acknowledged, to keep across a page reload. */
  unsent(): { inflight: InFlight | null; pending: Change[] } {
    return { inflight: this.inflight, pending: this.pending }
  }

  /** Changes kept from before a page reload; replayed on the server's state when it arrives. */
  restore(saved: { inflight: InFlight | null; pending: Change[] }): void {
    if (this.loaded) return
    this.inflight = saved.inflight
    this.pending = saved.pending ?? []
    this.emitStatus()
  }

  sendPresence(presence: { sheetId?: string; ranges?: Peer['ranges']; cell?: Peer['cell'] }): void {
    this.send?.({ t: 'presence', ...presence })
  }

  markRead(ids: string[]): void {
    this.send?.({ t: 'notify-read', ids })
  }
}
