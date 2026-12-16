/**
 * Internet collaboration as a transport adapter: the sync client (src/collab/client.ts)
 * speaks the collaboration server's protocol (server/collab/hub.mjs); this adapter turns it
 * into the relay's (server/relay/relay.mjs), sealing everything on the way out and opening
 * and checking everything on the way in. The replica, the transforms (src/collab/ot) and
 * every feature on top of them are the same as on the local server.
 *
 *   hello                      → auth { room, token, since }
 *   submit { changeId, muts }  → submit { base, dk, ct = seal({ c, i, u, time, m }, 'op', base + 1) }
 *   snapshot { rev, workbook } → snapshot { seq, ct = seal({ name, workbook }, 'snapshot', seq) }
 *   presence                   → eph { n, ct = seal({ k: 'presence', … }, 'eph', `${sid}:${n}`) }
 *   hash { rev, hash }         → hash { seq, h = HMAC(rev:hash) }   (the relay compares, learns nothing)
 *   welcome / op / state       ← decrypted, positions checked, rebuilt as the hub would send them
 *
 * What the relay cannot do unnoticed: read anything; change a message (GCM tag); move one to
 * another room, kind or position (associated data); replay one (positions must go up by one;
 * presence counters must go up per sender). What it can do: withhold or delay messages, drop
 * the room, and see sizes and timing. Display names are self-declared, as on the LAN.
 *
 * Collaborators send mutations no server has checked, so they are checked here, the same way
 * on every replica: a change that names another workbook or is not a mutation is applied as
 * nothing (every honest replica does the same, so they stay equal).
 */
import type { Peer, PublicUser, Role } from '../client'
import type { Mut } from '../ot/types'
import { open, RelayCryptoError, type RoomKeys, seal, tag } from './crypto'

type Message = Record<string, any> // eslint-disable-line @typescript-eslint/no-explicit-any

export interface RelayAdapterOptions {
  room: string
  token: string
  keys: RoomKeys
  /** This user, as others will see them (self-declared). */
  user: PublicUser
  /** The shared workbook's unit id (`shared-r-<room>`). */
  unitId: string
  /** The workbook name to store with snapshots. */
  docName: () => string
  /** The owner moved the workbook to a new room (Rotate link): open this link instead. */
  onMove?: (fragment: string) => void
  /** A check failed (tamper, replay): for the console and the notice line. */
  onSecurity?: (text: string) => void
}

interface OpPayload {
  c: string
  i: string
  u: string
  n?: string
  time: number
  m: Mut[]
}

interface PresencePayload {
  k: 'presence'
  user: { id: string; name: string; color: string }
  sheetId?: string
  ranges?: Peer['ranges']
  cell?: Peer['cell']
}

interface MovePayload {
  k: 'move'
  link: string
}

const MAX_MUTATIONS = 20000

/** The same rules as the collaboration server's checkMutations (server/collab/hub.mjs). */
export function acceptableMutations(muts: unknown, unitId: string): muts is Mut[] {
  if (!Array.isArray(muts) || muts.length === 0 || muts.length > MAX_MUTATIONS) return false
  for (const mut of muts) {
    if (!mut || typeof mut !== 'object' || typeof mut.id !== 'string' || !/^[\w.-]{1,120}$/.test(mut.id) || !mut.params || typeof mut.params !== 'object' || Array.isArray(mut.params)) return false
    if (!/\.mutation\./.test(mut.id)) return false
    if ('unitId' in mut.params && mut.params.unitId !== unitId) return false
  }
  return true
}

const cleanText = (value: unknown, max: number) => (typeof value === 'string' ? value.replace(/[\u0000-\u001f\u007f]/g, ' ').trim().slice(0, max) : '')
const cleanColor = (value: unknown) => (typeof value === 'string' && /^#[0-9a-f]{6}$/i.test(value) ? value : '#888888')

export class RelayAdapter {
  sid = ''
  role: Role | null = null
  /** Highest sequence number this replica holds. */
  lastSeq = -1
  /** Counters for tests and the console. */
  readonly stats = { rejectedTamper: 0, rejectedReplay: 0, rejectedInvalid: 0 }
  private relayPeers: Array<{ sid: string; role: Role }> = []
  private readonly known = new Map<string, Peer>()
  private readonly lastN = new Map<string, number>()
  private ephCounter = 0
  private readonly pendingDk = new Map<string, string>()
  private presence: Omit<PresencePayload, 'k' | 'user'> = {}
  private socket: { send(message: Message): void } | null = null
  private deliver: ((message: Message) => void) | null = null
  private inQueue: Promise<void> = Promise.resolve()
  private outQueue: Promise<void> = Promise.resolve()
  private lastSubmit: Message | null = null
  private fullRetry: ReturnType<typeof setTimeout> | undefined

  constructor(private readonly options: RelayAdapterOptions) {}

  get room(): string {
    return this.options.room
  }

  /** A new connection to the relay: messages to it go to `socket`, messages for the sync client to `deliver`. */
  attach(socket: { send(message: Message): void }, deliver: (message: Message) => void): void {
    this.socket = socket
    this.deliver = deliver
    this.inQueue = Promise.resolve()
    this.outQueue = Promise.resolve()
  }

  detach(): void {
    this.socket = null
    this.deliver = null
    clearTimeout(this.fullRetry)
  }

  // ------------------------------------------------------------ sync client → relay

  /** A message from the sync client. Sealing is asynchronous; order is kept. */
  fromClient(message: Message): Promise<void> {
    const socket = this.socket
    this.outQueue = this.outQueue.then(() => this.outgoing(message, socket)).catch((error) => console.error('[relay]', error))
    return this.outQueue
  }

  private async outgoing(message: Message, socket: { send(message: Message): void } | null): Promise<void> {
    if (!socket || socket !== this.socket) return
    const { room, keys } = this.options
    switch (message.t) {
      case 'hello': {
        const since = typeof message.rev === 'number' ? message.rev : undefined
        if (typeof message.clientId === 'string') this.clientIdValue = message.clientId
        this.lastSeq = since ?? -1
        socket.send({ t: 'auth', room, token: this.options.token, ...(since !== undefined ? { since } : {}) })
        return
      }
      case 'submit': {
        const base = Number(message.baseRev)
        const payload: OpPayload = { c: this.clientId(message), i: String(message.changeId), u: this.options.user.id, n: this.options.user.name, time: Date.now(), m: message.muts }
        const dk = await tag(keys, `${payload.c}:${payload.i}`)
        this.pendingDk.set(dk, payload.i)
        const out = { t: 'submit', base, dk, ct: await seal(keys, payload, room, 'op', base + 1) }
        this.lastSubmit = out
        if (socket === this.socket) socket.send(out)
        return
      }
      case 'snapshot': {
        const seq = Number(message.rev)
        socket.send({ t: 'snapshot', seq, ct: await seal(keys, { v: 1, name: this.options.docName(), workbook: message.workbook }, room, 'snapshot', seq) })
        return
      }
      case 'presence': {
        this.presence = { sheetId: message.sheetId, ranges: message.ranges, cell: message.cell }
        await this.sendPresence(socket)
        return
      }
      case 'hash':
        socket.send({ t: 'hash', seq: message.rev, h: await tag(keys, `${message.rev}:${message.hash}`) })
        return
      case 'resync':
        socket.send({ t: 'resync' })
        return
      case 'ping':
        socket.send({ t: 'ping', at: message.at })
        return
      default:
        // notify-read and other local-server messages have no meaning on a relay.
    }
  }

  /** The sync client's id (it comes in `hello`, not in each submit). */
  private clientIdValue = ''
  private clientId(message: Message): string {
    return typeof message.clientId === 'string' ? message.clientId : this.clientIdValue
  }

  private async sendPresence(socket: { send(message: Message): void } | null = this.socket, to?: string): Promise<void> {
    if (!socket || !this.sid) return
    const { user } = this.options
    const n = ++this.ephCounter
    const payload: PresencePayload = { k: 'presence', user: { id: user.id, name: user.name, color: user.color }, ...this.presence }
    socket.send({ t: 'eph', n, ct: await seal(this.options.keys, payload, this.options.room, 'eph', `${this.sid}:${n}`), ...(to ? { to } : {}) })
  }

  /** Owner, Rotate link: tells one connected person where the workbook moved (sealed with the old key, sent to them only). */
  async sendMove(to: string, fragment: string): Promise<void> {
    if (!this.socket || !this.sid) return
    const n = ++this.ephCounter
    const payload: MovePayload = { k: 'move', link: fragment }
    this.socket.send({ t: 'eph', to, n, ct: await seal(this.options.keys, payload, this.options.room, 'eph', `${this.sid}:${n}`) })
  }

  /** Everyone connected now, with the role the relay gives them (for Rotate link). */
  connectedPeers(): Array<{ sid: string; role: Role }> {
    return this.relayPeers.filter((peer) => peer.sid !== this.sid)
  }

  // ------------------------------------------------------------ relay → sync client

  /** A message from the relay. Opening is asynchronous; order is kept. */
  fromRelay(message: Message): Promise<void> {
    const deliver = this.deliver
    this.inQueue = this.inQueue.then(() => this.incoming(message, deliver)).catch((error) => console.error('[relay]', error))
    return this.inQueue
  }

  private emit(deliver: ((message: Message) => void) | null, message: Message): void {
    if (deliver && deliver === this.deliver) deliver(message)
  }

  private security(text: string): void {
    console.warn(`[relay] ${text}`)
    this.options.onSecurity?.(text)
  }

  /** Opens a run of log entries that must follow `after` without a gap. */
  private async openEntries(entries: Array<{ seq: number; ct: string }>, after: number): Promise<Message[]> {
    const out: Message[] = []
    let expected = after + 1
    for (const entry of entries) {
      if (entry.seq !== expected) throw new RelayCryptoError(`The relay skipped or repeated a change (position ${entry.seq}, expected ${expected}).`)
      out.push(await this.openOp(entry.seq, entry.ct))
      expected++
    }
    return out
  }

  private async openOp(seq: number, ct: string): Promise<Message> {
    const payload = await open<OpPayload>(this.options.keys, ct, this.options.room, 'op', seq)
    let muts: Mut[] = payload.m
    if (!acceptableMutations(muts, this.options.unitId)) {
      this.stats.rejectedInvalid++
      this.security(`Change ${seq} from a collaborator was not acceptable and was applied as nothing.`)
      muts = []
    }
    return { rev: seq, clientId: cleanText(payload.c, 80), changeId: cleanText(payload.i, 80), userId: cleanText(payload.u, 80), time: typeof payload.time === 'number' ? payload.time : undefined, muts }
  }

  private async openSnapshot(snapshot: { seq: number; ct: string }): Promise<{ name: string; workbook: Record<string, unknown> }> {
    const payload = await open<{ name?: unknown; workbook?: unknown }>(this.options.keys, snapshot.ct, this.options.room, 'snapshot', snapshot.seq)
    const workbook = payload.workbook
    if (!workbook || typeof workbook !== 'object' || Array.isArray(workbook)) throw new RelayCryptoError('The shared workbook is damaged.')
    const unitId = (workbook as { id?: unknown }).id
    // A snapshot names its own workbook only (the replica gives it the shared unit id anyway).
    if (unitId !== undefined && unitId !== this.options.unitId) (workbook as { id?: unknown }).id = this.options.unitId
    return { name: cleanText(payload.name, 120) || 'Shared workbook', workbook: workbook as Record<string, unknown> }
  }

  private async incoming(message: Message, deliver: ((message: Message) => void) | null): Promise<void> {
    if (deliver !== this.deliver) return
    switch (message.t) {
      case 'welcome': return this.onWelcome(message, deliver)
      case 'op': {
        const seq = Number(message.seq)
        if (seq <= this.lastSeq) {
          this.stats.rejectedReplay++
          this.security(`Refused a repeated change (position ${seq}).`)
          return
        }
        if (seq !== this.lastSeq + 1) {
          this.security(`The relay skipped changes (position ${seq} after ${this.lastSeq}); reloading.`)
          return this.emit(deliver, { t: 'diverged' })
        }
        let op: Message
        try {
          op = await this.openOp(seq, String(message.ct))
        } catch (error) {
          this.stats.rejectedTamper++
          this.security(`${error instanceof Error ? error.message : String(error)} Refused it and reloaded.`)
          return this.emit(deliver, { t: 'diverged' })
        }
        this.lastSeq = seq
        return this.emit(deliver, { t: 'op', ...op })
      }
      case 'ack': {
        const seq = Number(message.seq)
        const changeId = this.pendingDk.get(String(message.dk))
        if (!changeId) return
        this.pendingDk.delete(String(message.dk))
        if (seq === this.lastSeq + 1) this.lastSeq = seq
        else if (seq > this.lastSeq + 1) return this.emit(deliver, { t: 'diverged' })
        return this.emit(deliver, { t: 'ack', changeId, rev: seq })
      }
      case 'stale': return this.emit(deliver, { t: 'stale' })
      case 'reject': {
        const changeId = this.pendingDk.get(String(message.dk))
        if (!changeId) return
        if (message.reason === 'room-full') {
          // Kept in flight: sent again once a snapshot has made room.
          this.emit(deliver, { t: 'error', message: String(message.message ?? 'The relay is full.') })
          clearTimeout(this.fullRetry)
          this.fullRetry = setTimeout(() => {
            if (this.lastSubmit && this.socket) this.socket.send(this.lastSubmit)
          }, 10_000)
          return
        }
        this.pendingDk.delete(String(message.dk))
        return this.emit(deliver, { t: 'reject', changeId, reason: message.reason, message: message.message })
      }
      case 'state': {
        try {
          const state = await this.openState(message)
          this.lastSeq = state.rev
          return this.emit(deliver, { t: 'state', ...state })
        } catch (error) {
          this.stats.rejectedTamper++
          return this.emit(deliver, { t: 'denied', message: `The shared workbook could not be opened: ${error instanceof Error ? error.message : String(error)}` })
        }
      }
      case 'peers': {
        const before = new Set(this.relayPeers.map((p) => p.sid))
        this.relayPeers = (Array.isArray(message.peers) ? message.peers : []).filter((p: Message) => typeof p?.sid === 'string').map((p: Message) => ({ sid: p.sid as string, role: p.role as Role }))
        for (const sid of [...this.known.keys()]) if (!this.relayPeers.some((p) => p.sid === sid)) this.known.delete(sid)
        // Newcomers learn our name from our presence.
        for (const peer of this.relayPeers) if (!before.has(peer.sid) && peer.sid !== this.sid) void this.sendPresence(this.socket, peer.sid)
        return this.emit(deliver, { t: 'peers', peers: this.peers(), members: this.members() })
      }
      case 'eph': return this.onEph(message, deliver)
      case 'compact': return this.emit(deliver, { t: 'compact' })
      case 'diverged': return this.emit(deliver, { t: 'diverged' })
      case 'closed': return this.emit(deliver, { t: 'revoked', message: String(message.message ?? 'The owner stopped sharing this workbook.') })
      case 'denied': return this.emit(deliver, { t: 'denied', message: String(message.message ?? 'The relay refused this link.') })
      case 'error': return this.emit(deliver, { t: 'error', message: `Relay: ${String(message.message ?? 'error')}` })
      default:
    }
  }

  private async openState(message: Message): Promise<{ snapshot: { rev: number; workbook: Record<string, unknown> }; ops: Message[]; rev: number; name: string }> {
    const snapshot = message.snapshot as { seq: number; ct: string } | null
    if (!snapshot || typeof snapshot.seq !== 'number') throw new RelayCryptoError('The room has no workbook yet.')
    const opened = await this.openSnapshot(snapshot)
    const ops = await this.openEntries(message.entries ?? [], snapshot.seq)
    const rev = ops.length ? ops[ops.length - 1].rev as number : snapshot.seq
    if (message.head !== rev) throw new RelayCryptoError('The relay\'s log does not end where it says.')
    return { snapshot: { rev: snapshot.seq, workbook: opened.workbook }, ops, rev, name: opened.name }
  }

  private async onWelcome(message: Message, deliver: ((message: Message) => void) | null): Promise<void> {
    this.sid = String(message.sid ?? '')
    this.role = message.role as Role
    this.relayPeers = (Array.isArray(message.peers) ? message.peers : []).map((p: Message) => ({ sid: String(p.sid), role: p.role as Role }))
    const common = { role: this.role, user: this.options.user, sessionId: this.sid, unitId: this.options.unitId, peers: this.peers(), members: this.members() }
    try {
      if (message.mode === 'catchup') {
        const ops = await this.openEntries(message.entries ?? [], this.lastSeq)
        const rev = ops.length ? ops[ops.length - 1].rev as number : this.lastSeq
        if (message.head !== rev) throw new RelayCryptoError('The relay\'s log does not end where it says.')
        this.lastSeq = rev
        this.emit(deliver, { t: 'welcome', mode: 'catchup', name: this.options.docName(), ops, rev, ...common })
      } else {
        const state = await this.openState(message)
        this.lastSeq = state.rev
        this.emit(deliver, { t: 'welcome', mode: 'full', name: state.name, snapshot: state.snapshot, ops: state.ops, rev: state.rev, ...common })
      }
    } catch (error) {
      this.stats.rejectedTamper++
      this.emit(deliver, { t: 'denied', message: `The shared workbook could not be opened: ${error instanceof Error ? error.message : String(error)}` })
      return
    }
    await this.sendPresence()
  }

  private async onEph(message: Message, deliver: ((message: Message) => void) | null): Promise<void> {
    const from = String(message.from ?? '')
    const n = Number(message.n)
    const sender = this.relayPeers.find((p) => p.sid === from)
    if (!sender || !Number.isInteger(n)) return
    if (n <= (this.lastN.get(from) ?? 0)) {
      this.stats.rejectedReplay++
      return
    }
    let payload: PresencePayload | MovePayload
    try {
      payload = await open<PresencePayload | MovePayload>(this.options.keys, String(message.ct), this.options.room, 'eph', `${from}:${n}`)
    } catch {
      this.stats.rejectedTamper++
      return
    }
    this.lastN.set(from, n)
    if (payload.k === 'move') {
      // Only the owner moves a workbook (the relay says who holds the owner token).
      if (sender.role === 'owner' && typeof payload.link === 'string') this.options.onMove?.(payload.link)
      return
    }
    if (payload.k !== 'presence' || !payload.user) return
    const peer: Peer = {
      sessionId: from,
      user: { id: cleanText(payload.user.id, 80) || `relay-${from}`, name: cleanText(payload.user.name, 40) || 'Someone', color: cleanColor(payload.user.color), guest: true },
      role: sender.role,
      sheetId: typeof payload.sheetId === 'string' ? payload.sheetId.slice(0, 100) : undefined,
      ranges: Array.isArray(payload.ranges) ? payload.ranges.slice(0, 20) : [],
      cell: payload.cell ?? null,
    }
    const isNew = !this.known.has(from)
    this.known.set(from, peer)
    if (isNew) this.emit(deliver, { t: 'peers', peers: this.peers(), members: this.members() })
    else this.emit(deliver, { t: 'presence', peer })
  }

  /** Everyone in the room as the sync client expects, names as they declared them. */
  peers(): Peer[] {
    return this.relayPeers.map((p) => this.known.get(p.sid) ?? { sessionId: p.sid, user: { id: `relay-${p.sid}`, name: p.sid === this.sid ? this.options.user.name : 'Joining…', color: p.sid === this.sid ? this.options.user.color : '#888888', guest: true }, role: p.role })
  }

  members(): PublicUser[] {
    const out = new Map<string, PublicUser>([[this.options.user.id, this.options.user]])
    for (const peer of this.known.values()) out.set(peer.user.id, peer.user)
    return [...out.values()]
  }
}
