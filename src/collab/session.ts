/**
 * Live collaboration in the page: signs in, shares and opens shared workbooks,
 * keeps the WebSocket up (reconnecting with backoff), binds the open workbook to
 * the sync client, sends this user's selection, blocks edits for viewers, and
 * holds the state the UI shows (src/collab/ui).
 *
 * Two transports carry the same sync protocol (a `Channel`): the local
 * collaboration server's WebSocket (this computer, or the LAN), and internet mode,
 * where the lazily loaded src/collab/relay/ seals every message for the user's own
 * relay server and the adapter turns the relay's answers back into the server's
 * protocol. The client, replica and transforms do not know which one is in use.
 */
import { pageTokenQuery, readPageToken } from '../app/page-token'
import type { FUniver, Injector, IWorkbookData, Univer } from '@univerjs/presets'
import { CanceledError, CommandType, ICommandService, IResourceLoaderService, UserManagerService } from '@univerjs/presets'
import { appActions, onDocumentEvent } from '../app/documents'
import { collabApi, type ConnectedInfo, type DocSummary, shareUrl, type ShareLinkInfo } from './api'
import type { ClientStatus, CollabClient, LogEntry, MentionNotification, Peer, PublicUser, Role } from './client'
import type { UniverReplica } from './replica'

export type Dialog = 'signin' | 'share' | 'open' | 'relay-join' | null

/** One connection carrying the sync protocol (src/collab/client.ts), whatever the transport. */
export interface Channel {
  onopen: (() => void) | null
  onmessage: ((message: Record<string, any>) => void) | null // eslint-disable-line @typescript-eslint/no-explicit-any
  onclose: ((code: number) => void) | null
  send(message: Record<string, unknown>): void
  close(): void
}

/** Internet mode details the UI shows (src/collab/relay). */
export interface InternetDoc {
  relay: string
  room: string
  /** This browser created the room: it can show links, rotate and stop sharing. */
  owner: boolean
}

/** An internet link waiting for the user (trust the relay, enter the passphrase). */
export interface RelayJoin {
  fragment: string
  relay: string
  trusted: boolean
  passphrase: boolean
  error?: string
}

/** The local collaboration server's socket as a Channel. */
function socketChannel(url: string): Channel {
  const socket = new WebSocket(url)
  const channel: Channel = {
    onopen: null,
    onmessage: null,
    onclose: null,
    send: (message) => {
      if (socket.readyState === WebSocket.OPEN) socket.send(JSON.stringify(message))
    },
    close: () => socket.close(),
  }
  socket.onopen = () => channel.onopen?.()
  socket.onmessage = (event) => {
    let message
    try {
      message = JSON.parse(String(event.data))
    } catch {
      return
    }
    channel.onmessage?.(message)
  }
  socket.onclose = (event) => channel.onclose?.(event.code)
  return channel
}

type RelayModule = typeof import('./relay/internet')
let relayModule: Promise<RelayModule> | null = null
/** Internet mode is its own chunk, loaded the first time it is used. */
export const loadRelay = (): Promise<RelayModule> => (relayModule ??= import('./relay/internet'))

export interface CollabState {
  user: PublicUser | null
  /** Whether the server answered at all (the static `vite preview`-less builds have no server). */
  available: boolean
  doc: { id: string; name: string; role: Role; internet?: InternetDoc } | null
  status: ClientStatus | null
  peers: Peer[]
  members: PublicUser[]
  notifications: MentionNotification[]
  notice: { text: string; kind: 'info' | 'warning' | 'error' } | null
  dialog: Dialog
  /** After signing in, what to do next. */
  pending: 'share' | 'open' | { redeem: string } | { doc: string } | { relay: string } | null
  /** An internet link being opened (dialog 'relay-join'). */
  relayJoin: RelayJoin | null
}

const RECONNECT_MIN_MS = 500
const RECONNECT_MAX_MS = 15_000
const PRESENCE_MS = 100
const HASH_MS = 5000

/** Command ids a viewer may run: selection, scrolling, zoom, copy, find, opening panels. */
const VIEW_SAFE = /\.(operation)\.|copy|find|zoom|scroll|select|undo|redo|open-|toggle-.*-panel|show-|hide-.*-panel|comment-panel|set-active/

function clientId(): string {
  // One id per tab, stable across reconnects (the server uses it to recognise re-sent changes).
  const key = 'spreadsheet.collab.clientId'
  let id = sessionStorage.getItem(key)
  if (!id) {
    id = `tab-${crypto.randomUUID()}`
    sessionStorage.setItem(key, id)
  }
  return id
}

/**
 * The user id Univer sees for an app account. Univer's open-source permission service
 * (AuthzIoLocalService) only grants editing rights to user ids that start with "Owner";
 * a plain account id made every workbook refuse new sheets and other protected edits.
 * Viewers are kept read-only by this module (applyRole and the command guard), not by Univer.
 */
export function univerUserId(accountId: string): string {
  return `Owner_${accountId}`
}

export class CollabController {
  state: CollabState = { user: null, available: false, doc: null, status: null, peers: [], members: [], notifications: [], notice: null, dialog: null, pending: null, relayJoin: null }
  private readonly listeners = new Set<() => void>()
  private readonly injector: Injector
  private client: CollabClient | null = null
  private replica: UniverReplica | null = null
  private socket: Channel | null = null
  /** Internet mode: the relay transport of the open document. */
  private relay: import('./relay/internet').RelaySession | null = null
  private reconnectTimer = 0
  private attempts = 0
  private closing = false
  private loadingShared = false
  private presenceTimer = 0
  private lastPresence = ''
  private readonly disposers: Array<() => void> = []
  private hashTimer = 0
  private noticeTimer = 0

  constructor(private readonly engine: { univer: Univer; univerAPI: FUniver }) {
    this.injector = engine.univer.__getInjector()
    const api = engine.univerAPI
    // Opening another document leaves the shared one.
    this.disposers.push(onDocumentEvent((event) => {
      if (event.type === 'loaded' && !event.shared && !this.loadingShared && this.state.doc) this.leave('You left the shared workbook.')
    }))
    const presence = () => this.schedulePresence()
    const a = api.addEvent(api.Event.SelectionChanged, presence)
    const b = api.addEvent(api.Event.ActiveSheetChanged, presence)
    this.disposers.push(() => a.dispose(), () => b.dispose())
    // Viewers: refuse anything that would change the workbook, before it runs.
    const guard = this.injector.get(ICommandService).beforeCommandExecuted((info, options) => {
      if (!this.state.doc || this.state.doc.role !== 'view' || options?.fromCollab || options?.fromChangeset || options?.onlyLocal) return
      const unitId = (info.params as { unitId?: string } | undefined)?.unitId
      if (info.type === CommandType.MUTATION && (unitId === undefined || unitId === this.replica?.unitId)) {
        if (/^(sheet\.mutation\.set-selections|formula\.)/.test(info.id)) return
        this.notify('You can view this workbook but not edit it.', 'warning')
        throw new CanceledError()
      }
      if (info.type === CommandType.COMMAND && !VIEW_SAFE.test(info.id) && /(set|insert|remove|delete|add|move|paste|cut|clear|merge|update|rename|sort|fill|apply|edit)/.test(info.id)) {
        if (info.id.startsWith('sheet.operation.set-cell-edit-visible') && (info.params as { visible?: boolean } | undefined)?.visible !== true) return
        this.notify('You can view this workbook but not edit it.', 'warning')
        throw new CanceledError()
      }
    })
    this.disposers.push(() => guard.dispose())
    const online = () => this.reconnectNow()
    window.addEventListener('online', online)
    const offline = () => this.client?.setConnectionState('offline')
    window.addEventListener('offline', offline)
    this.disposers.push(() => window.removeEventListener('online', online), () => window.removeEventListener('offline', offline))
    this.hashTimer = window.setInterval(() => {
      if (document.visibilityState === 'visible') this.client?.reportHash()
    }, HASH_MS)
    void this.start()
  }

  // ----------------------------------------------------------- state

  subscribe(listener: () => void): () => void {
    this.listeners.add(listener)
    return () => this.listeners.delete(listener)
  }

  getState = (): CollabState => this.state

  private set(change: Partial<CollabState>): void {
    this.state = { ...this.state, ...change }
    for (const listener of [...this.listeners]) listener()
  }

  notify(text: string, kind: 'info' | 'warning' | 'error' = 'info'): void {
    this.set({ notice: { text, kind } })
    clearTimeout(this.noticeTimer)
    this.noticeTimer = window.setTimeout(() => this.set({ notice: null }), kind === 'info' ? 4000 : 8000)
  }

  openDialog(dialog: Dialog): void {
    this.set({ dialog })
  }

  // ----------------------------------------------------------- start-up and accounts

  private async start(): Promise<void> {
    try {
      const status = await collabApi.status()
      this.set({ available: status.enabled, user: status.user })
      if (status.user) this.applyUser(status.user)
    } catch {
      this.set({ available: false })
      return
    }
    await this.followLink()
    // A link pasted into a tab that already has the app open only changes the #fragment,
    // which doesn't reload the page: follow it here too. (replaceState fires no hashchange.)
    const onHash = () => { if (this.state.available) void this.followLink() }
    window.addEventListener('hashchange', onHash)
    this.disposers.push(() => window.removeEventListener('hashchange', onHash))
  }

  /** Follows a share link (#share=token), an internet link (#relay=…) or a shared document to reopen (#doc=id) in the address. */
  private async followLink(): Promise<void> {
    const hash = new URLSearchParams(location.hash.slice(1))
    const token = hash.get('share')
    const doc = hash.get('doc')
    if (hash.has('relay')) {
      // The room key must not stay in the address bar or history.
      const fragment = location.hash.slice(1)
      history.replaceState(null, '', location.pathname + location.search)
      await this.afterSignIn({ relay: fragment })
    } else if (token) {
      history.replaceState(null, '', location.pathname + location.search)
      // From another device in LAN mode the link is also this device's pass (needed to join as a guest).
      await collabApi.enter(token).catch(() => {})
      await this.afterSignIn({ redeem: token })
    } else if (doc && doc !== this.state.doc?.id) await this.afterSignIn({ doc })
  }

  // ----------------------------------------------------------- internet mode (src/collab/relay)

  /** An internet link: asks to trust its relay and for the passphrase when needed, then opens it. */
  async joinRelay(fragment: string): Promise<void> {
    const relay = await loadRelay()
    const link = relay.parseRelayLink(fragment)
    if (!link) {
      this.notify('That is not a complete internet share link.', 'error')
      return
    }
    // A link to a room this browser owns opens it as the owner.
    const owned = relay.ownedRoom(link.room)
    if (owned) {
      await this.openRelay({ relay: owned.relay, room: owned.room, token: owned.ownerToken, key: owned.key, name: owned.name })
      return
    }
    const trusted = (await relay.relaySettings.list().catch(() => [] as string[])).includes(link.relay)
    if (trusted && link.key) {
      await this.openRelay({ relay: link.relay, room: link.room, token: link.token, key: link.key })
      return
    }
    this.set({ relayJoin: { fragment, relay: link.relay, trusted, passphrase: !link.key }, dialog: 'relay-join' })
  }

  /** The join dialog's answer: trust the relay (saved on this computer's server), unwrap the key, open. */
  async confirmRelayJoin(passphrase?: string): Promise<void> {
    const join = this.state.relayJoin
    if (!join) return
    const relay = await loadRelay()
    const link = relay.parseRelayLink(join.fragment)
    if (!link) return
    try {
      const key = await relay.keyOfLink(link, passphrase)
      if (!join.trusted) await relay.relaySettings.add(link.relay)
      this.set({ relayJoin: null, dialog: null })
      await this.openRelay({ relay: link.relay, room: link.room, token: link.token, key })
    } catch (error) {
      this.set({ relayJoin: { ...join, error: error instanceof Error ? error.message : String(error) } })
    }
  }

  /** Share…, Internet: puts the open workbook in a new room on the user's relay and opens it from there. */
  async shareInternet(options: { relay: string; admin?: string; name: string; passphrase?: string }): Promise<void> {
    const workbook = this.engine.univerAPI.getActiveWorkbook()
    if (!workbook) throw new Error('No workbook is open.')
    await (workbook as { endEditingAsync?: (save?: boolean) => Promise<boolean> }).endEditingAsync?.(true)
    const relay = await loadRelay()
    const data = this.injector.get(IResourceLoaderService).saveUnit<IWorkbookData>(workbook.getId()) ?? workbook.save()
    const owned = await relay.createSharedRoom({ ...options, workbook: data as unknown as Record<string, unknown> })
    await this.openRelay({ relay: owned.relay, room: owned.room, token: owned.ownerToken, key: owned.key, name: owned.name }, { skipConfirm: true })
  }

  /** The owner's links for the open internet room (edit and view), or null. */
  async internetLinks(): Promise<{ edit: string; view: string; passphrase: boolean } | null> {
    const room = this.state.doc?.internet?.room
    if (!room) return null
    const relay = await loadRelay()
    const owned = relay.ownedRoom(room)
    return owned ? { ...relay.shareLinks(owned), passphrase: !!owned.wrapped } : null
  }

  /**
   * Rotate link: moves the workbook to a new room with a new key and new tokens, tells
   * everyone connected where it went (each gets their role's link, sealed with the old key
   * and sent to them only), deletes the old room so the old links stop working, and reopens
   * here from the new room.
   */
  async rotateInternet(passphrase?: string): Promise<void> {
    const doc = this.state.doc
    const session = this.relay
    if (!doc?.internet?.owner || !session || !this.replica || !this.client) throw new Error('Only the owner rotates the link of an open internet workbook.')
    if (!this.client.isIdle) throw new Error('Wait until your changes are saved, then rotate.')
    const relay = await loadRelay()
    const owned = relay.ownedRoom(doc.internet.room)
    if (!owned) throw new Error('This browser does not hold the owner token for this workbook.')
    const next = await relay.rotateRoom(owned, this.replica.snapshot(), passphrase)
    for (const peer of session.adapter.connectedPeers()) await session.adapter.sendMove(peer.sid, relay.moveFragment(next, peer.role))
    // The old room goes (our own connection to it first, so its closing is not taken for a revocation).
    this.leave()
    await relay.deleteRoom(owned)
    await this.openRelay({ relay: next.relay, room: next.room, token: next.ownerToken, key: next.key, name: next.name }, { skipConfirm: true })
    this.notify('New links made. The old links no longer work; people connected now were moved to the new room.', 'info')
  }

  /** Stop sharing: deletes the room on the relay; everyone is disconnected; the workbook stays open here. */
  async stopInternet(): Promise<void> {
    const room = this.state.doc?.internet?.room
    if (!room) return
    const relay = await loadRelay()
    const owned = relay.ownedRoom(room)
    if (!owned) throw new Error('This browser does not hold the owner token for this workbook.')
    this.leave()
    await relay.deleteRoom(owned)
    this.notify('Stopped sharing. The room was deleted from the relay; the workbook stays open here as a local copy.', 'info')
  }

  /** Opens a room on a relay as the shared workbook. */
  async openRelay(access: import('./relay/internet').RoomAccess, options: { skipConfirm?: boolean } = {}): Promise<void> {
    const relay = await loadRelay()
    const docId = relay.docIdOf(access.room)
    if (this.state.doc?.id === docId && this.client) return
    const user = this.state.user
    if (!user) {
      this.set({ pending: { relay: relay.relayLinkFragment({ relay: access.relay, room: access.room, token: access.token, key: access.key }) }, dialog: 'signin' })
      return
    }
    const owned = relay.ownedRoom(access.room)
    if (!owned) relay.saveJoined(access)
    const unitId = `shared-${docId}`
    const session = await relay.relaySession({
      access,
      user: { ...user, guest: true },
      unitId,
      docName: () => this.state.doc?.name ?? access.name ?? 'Shared workbook',
      onMove: (fragment) => {
        const link = relay.parseRelayLink(fragment)
        // A move stays on the same relay: the owner cannot send people to a server they did not choose.
        if (!link?.key || link.relay !== access.relay) return
        relay.forgetJoined(access.room)
        // Leave the old room at once: its closing must not end the move.
        this.leave()
        void this.openRelay({ relay: link.relay, room: link.room, token: link.token, key: link.key }, { skipConfirm: true }).then(() => this.notify('The owner made new links; you were moved to the new room.', 'info'))
      },
      onSecurity: (text) => this.notify(text, 'warning'),
    })
    await this.bind(docId, { name: access.name ?? 'Shared workbook', role: owned ? 'owner' : 'view' }, { ...options, relay: session, internet: { relay: access.relay, room: access.room, owner: !!owned } })
  }

  private applyUser(user: PublicUser): void {
    const users = this.injector.get(UserManagerService)
    users.setCurrentUser({ userID: univerUserId(user.id), name: user.name, avatar: '' })
  }

  /** Runs `next` now if signed in, or after the sign-in dialog. */
  async afterSignIn(next: CollabState['pending']): Promise<void> {
    if (!this.state.user) {
      this.set({ pending: next, dialog: 'signin' })
      return
    }
    this.set({ pending: null })
    if (next === 'share') this.set({ dialog: 'share' })
    else if (next === 'open') this.set({ dialog: 'open' })
    else if (next && typeof next === 'object' && 'redeem' in next) {
      try {
        const { docId } = await collabApi.redeem(next.redeem)
        await this.open(docId)
      } catch (error) {
        this.notify(error instanceof Error ? error.message : String(error), 'error')
      }
    } else if (next && typeof next === 'object' && 'doc' in next) await this.open(next.doc)
    else if (next && typeof next === 'object' && 'relay' in next) await this.joinRelay(next.relay)
  }

  async signIn(kind: 'login' | 'register' | 'guest', name: string, password: string): Promise<void> {
    const { user } = kind === 'guest' ? await collabApi.guest(name) : kind === 'register' ? await collabApi.register(name, password) : await collabApi.login(name, password)
    this.set({ user, dialog: null })
    this.applyUser(user)
    await this.afterSignIn(this.state.pending)
  }

  async signOut(): Promise<void> {
    this.leave()
    await collabApi.logout().catch(() => {})
    this.set({ user: null })
    // Back to a plain local owner, as Univer sets one up at start.
    this.injector.get(UserManagerService).setCurrentUser({ userID: univerUserId('local'), name: 'Owner', avatar: '' })
  }

  async setColor(color: string): Promise<void> {
    const { user } = await collabApi.updateMe({ color })
    this.set({ user })
  }

  // ----------------------------------------------------------- documents

  /** Uploads the open workbook and opens it as shared. */
  async share(name: string): Promise<DocSummary> {
    const workbook = this.engine.univerAPI.getActiveWorkbook()
    if (!workbook) throw new Error('No workbook is open.')
    await (workbook as { endEditingAsync?: (save?: boolean) => Promise<boolean> }).endEditingAsync?.(true)
    const doc = await collabApi.createDoc(name, workbook.save())
    await this.open(doc.id, { skipConfirm: true })
    return doc
  }

  async open(docId: string, options: { skipConfirm?: boolean } = {}): Promise<void> {
    if (this.state.doc?.id === docId && this.client) {
      // Already open (e.g. a share link for this workbook): keep #doc= so a reload reopens it.
      history.replaceState(null, '', `${location.pathname}${location.search}#doc=${docId}`)
      return
    }
    // An internet room reopened after a reload (#doc=r-<room>): from what this browser kept.
    if (docId.startsWith('r-')) {
      const relay = await loadRelay()
      const access = relay.accessFor(docId.slice(2))
      if (access) return this.openRelay(access, options)
      if (location.hash.startsWith('#doc=')) history.replaceState(null, '', location.pathname + location.search)
      this.notify('Open the internet share link again to reopen that workbook.', 'warning')
      return
    }
    const meta = await collabApi.doc(docId)
    await this.bind(docId, meta, options)
  }

  /** Binds the shared document to the open workbook and connects (local server, or a relay with `options.relay`). */
  private async bind(docId: string, meta: { name: string; role: Role }, options: { skipConfirm?: boolean; relay?: import('./relay/internet').RelaySession; internet?: InternetDoc }): Promise<void> {
    // At start-up (a #doc= link) the app shell may not have registered its actions yet.
    for (let i = 0; i < 100 && !appActions(); i++) await new Promise((resolve) => setTimeout(resolve, 50))
    const actions = appActions()
    if (!actions) return
    if (!options.skipConfirm && !actions.confirmDiscard()) return
    this.leave()
    // The sync client and the transforms are their own chunk, loaded when a shared workbook opens.
    const [{ UniverReplica }, { CollabClient }] = await Promise.all([import('./replica'), import('./client')])
    this.relay = options.relay ?? null
    const internet = options.internet
    const unitId = `shared-${docId}`
    this.replica = new UniverReplica(this.injector, unitId, {
      load: (data, id) => {
        this.loadingShared = true
        try {
          actions.openShared(data as Partial<IWorkbookData>, { name: this.state.doc?.name ?? meta.name, unitId: id })
          this.applyRole()
        } finally {
          this.loadingShared = false
        }
      },
      // The log replayed right after the workbook was created can race the formula engine's first
      // calculation (results came out stale); one full recalculation settles every formula.
      afterLoad: () => setTimeout(() => this.engine.univerAPI.getFormula().executeCalculation(), 0),
    }, {
      onLocal: (muts) => this.client?.local(muts),
      notice: (text) => this.notify(text, 'warning'),
    })
    const unsentKey = `spreadsheet.collab.unsent.${docId}`
    this.client = new CollabClient(docId, clientId(), this.replica, {
      status: (status) => {
        this.set({ status })
        // Changes not yet on the server survive a reload of this tab (sessionStorage, this tab only).
        try {
          const unsent = this.client?.unsent()
          if (unsent && (unsent.inflight || unsent.pending.length)) sessionStorage.setItem(unsentKey, JSON.stringify(unsent))
          else sessionStorage.removeItem(unsentKey)
        } catch {
          // Too large for sessionStorage: they stay in memory only.
        }
      },
      notice: (text, kind) => this.notify(text, kind ?? 'info'),
      welcome: (info) => {
        this.set({ doc: { id: docId, name: info.name, role: info.role, ...(internet ? { internet } : {}) } })
        this.applyRole()
      },
      peers: (peers, members) => {
        const users = this.injector.get(UserManagerService)
        for (const member of members) users.addUser({ userID: univerUserId(member.id), name: member.name, avatar: '' })
        this.set({ peers: peers.filter((peer) => peer.sessionId !== this.sessionId), members })
        this.presenceListeners.forEach((l) => l())
      },
      presence: (peer) => {
        this.set({ peers: [...this.state.peers.filter((p) => p.sessionId !== peer.sessionId), peer] })
        this.presenceListeners.forEach((l) => l())
      },
      notify: (notification) => {
        if (this.state.notifications.some((n) => n.id === notification.id)) return
        this.set({ notifications: [...this.state.notifications, notification] })
      },
      role: (role) => {
        if (this.state.doc) this.set({ doc: { ...this.state.doc, role } })
        this.applyRole()
      },
      revoked: (message) => {
        if (internet) loadRelay().then((relay) => relay.forgetJoined(internet.room), () => {})
        this.leave(`${message} The workbook stays open here as a local copy.`)
      },
      loaded: () => this.schedulePresence(),
      remote: (entry) => this.remoteListeners.forEach((listener) => listener(entry)),
    })
    try {
      const saved = sessionStorage.getItem(unsentKey)
      if (saved) this.client.restore(JSON.parse(saved))
    } catch {
      sessionStorage.removeItem(unsentKey)
    }
    const original = this.client
    // The welcome tells us our session id, so our own presence can be ignored.
    const receive = original.receive.bind(original)
    original.receive = (message) => {
      if (message.t === 'welcome') this.sessionId = message.sessionId
      receive(message)
    }
    this.set({ doc: { id: docId, name: meta.name, role: meta.role, ...(internet ? { internet } : {}) }, status: original.status(), peers: [], notifications: [] })
    history.replaceState(null, '', `${location.pathname}${location.search}#doc=${docId}`)
    this.closing = false
    this.connect()
  }

  private sessionId = ''
  readonly presenceListeners = new Set<() => void>()
  /** Called after each change by someone else is applied (cell history's "changed recently" hints). */
  readonly remoteListeners = new Set<(entry: LogEntry) => void>()

  /** Stops syncing; the workbook stays open as an ordinary local document. */
  leave(message?: string, options: { keepLink?: boolean } = {}): void {
    this.closing = true
    clearTimeout(this.reconnectTimer)
    this.socket?.close()
    this.socket = null
    this.relay = null
    this.replica?.dispose()
    this.replica = null
    this.client = null
    if (this.state.doc) {
      this.engine.univerAPI.getActiveWorkbook()?.setEditable(true)
      if (!options.keepLink && location.hash.startsWith('#doc=')) history.replaceState(null, '', location.pathname + location.search)
    }
    this.set({ doc: null, status: null, peers: [], members: [] })
    this.presenceListeners.forEach((l) => l())
    if (message) this.notify(message, 'warning')
  }

  private applyRole(): void {
    const workbook = this.engine.univerAPI.getActiveWorkbook()
    if (!workbook || !this.state.doc) return
    workbook.setEditable(this.state.doc.role !== 'view')
  }

  // ----------------------------------------------------------- connection

  private connect(): void {
    if (this.closing || !this.client) return
    const client = this.client
    // The page token proves this is the app's page (server/page-token.mjs). The REST calls made before
    // connecting have set the cookie; if not, ask for one, and the reconnect after a refusal carries it.
    let socket: Channel
    if (this.relay) socket = this.relay.channel()
    else {
      const token = readPageToken(document.cookie)
      if (!token) void pageTokenQuery()
      socket = socketChannel(`${location.protocol === 'https:' ? 'wss' : 'ws'}://${location.host}/api/collab${token ? `?page=${encodeURIComponent(token)}` : ''}`)
    }
    this.socket = socket
    socket.onopen = () => {
      this.attempts = 0
      client.connected((message) => socket.send(message))
    }
    socket.onmessage = (message) => {
      if (this.client !== client) return
      try {
        client.receive(message)
      } catch (error) {
        console.error('[collab]', error)
      }
    }
    socket.onclose = (code) => {
      if (this.socket !== socket) return
      this.socket = null
      if (this.closing || this.client !== client) return
      if (code === 4403 || code === 4404) return
      client.disconnected(navigator.onLine ? 'reconnecting' : 'offline')
      this.scheduleReconnect()
    }
  }

  private scheduleReconnect(): void {
    clearTimeout(this.reconnectTimer)
    const delay = Math.min(RECONNECT_MAX_MS, RECONNECT_MIN_MS * 2 ** this.attempts) * (0.75 + Math.random() * 0.5)
    this.attempts++
    this.reconnectTimer = window.setTimeout(() => this.connect(), delay)
  }

  /** Back online, or the user clicked the status pill: try at once. */
  reconnectNow(): void {
    if (!this.client || this.socket || this.closing) return
    clearTimeout(this.reconnectTimer)
    this.attempts = 0
    this.connect()
  }

  // ----------------------------------------------------------- presence

  private schedulePresence(): void {
    if (this.presenceTimer || !this.client) return
    this.presenceTimer = window.setTimeout(() => {
      this.presenceTimer = 0
      const workbook = this.engine.univerAPI.getActiveWorkbook()
      if (!workbook || !this.client || workbook.getId() !== this.replica?.unitId) return
      const sheet = workbook.getActiveSheet()
      const selection = sheet.getSelection()
      const ranges = (selection?.getActiveRangeList() ?? []).map((range) => range.getRange()).map(({ startRow, endRow, startColumn, endColumn }) => ({ startRow, endRow, startColumn, endColumn }))
      const current = selection?.getCurrentCell()
      const message = { sheetId: sheet.getSheetId(), ranges, cell: current ? { row: current.actualRow, column: current.actualColumn } : null }
      const key = JSON.stringify(message)
      if (key === this.lastPresence) return
      this.lastPresence = key
      this.client.sendPresence(message)
    }, PRESENCE_MS)
  }

  // ----------------------------------------------------------- sharing (owner)

  links = (): Promise<ShareLinkInfo[]> => (this.state.doc && !this.state.doc.internet ? collabApi.links(this.state.doc.id).then((r) => r.links) : Promise.resolve([]))

  async createLink(role: 'view' | 'edit', expiresInHours: number | null, guests = true): Promise<{ link: ShareLinkInfo; url: string }> {
    if (!this.state.doc) throw new Error('No shared workbook is open.')
    if (this.state.doc.internet) {
      // Internet rooms have one edit and one view link (rotate to replace them).
      const links = await this.internetLinks()
      if (!links) throw new Error('Only the owner hands out the links of an internet workbook.')
      return { link: { id: role, role, hint: '', created: new Date().toISOString(), expires: null, revoked: false, active: true }, url: links[role] }
    }
    const { link, token } = await collabApi.createLink(this.state.doc.id, role, expiresInHours, guests)
    return { link, url: shareUrl(token) }
  }

  revokeLink = (linkId: string) => (this.state.doc ? collabApi.revokeLink(this.state.doc.id, linkId) : Promise.reject(new Error('No shared workbook.')))

  connected = (): Promise<ConnectedInfo[]> => (this.state.doc && !this.state.doc.internet ? collabApi.connected(this.state.doc.id).then((r) => r.connected) : Promise.resolve([]))

  // ----------------------------------------------------------- mentions

  markRead(ids: string[]): void {
    this.client?.markRead(ids)
    this.set({ notifications: this.state.notifications.filter((n) => !ids.includes(n.id)) })
  }

  /** Selects the cell a notification points at. */
  reveal(notification: MentionNotification): void {
    const workbook = this.engine.univerAPI.getActiveWorkbook()
    const sheet = workbook?.getSheetBySheetId(notification.sheetId)
    if (!workbook || !sheet || !notification.ref) return
    workbook.setActiveSheet(sheet)
    try {
      sheet.getRange(notification.ref).activate()
    } catch {
      // A reference that no longer exists (rows removed): stay where we are.
    }
  }

  /** For tests and the console. */
  debug() {
    return { client: this.client, replica: this.replica, socket: this.socket, relay: this.relay }
  }

  dispose(): void {
    // The page is going (or reloading): keep #doc= so a reload reopens the shared workbook.
    this.leave(undefined, { keepLink: true })
    clearInterval(this.hashTimer)
    this.disposers.forEach((d) => d())
    this.listeners.clear()
  }
}
