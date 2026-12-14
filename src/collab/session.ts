/**
 * Live collaboration in the page: signs in, shares and opens shared workbooks,
 * keeps the WebSocket up (reconnecting with backoff), binds the open workbook to
 * the sync client, sends this user's selection, blocks edits for viewers, and
 * holds the state the UI shows (src/collab/ui).
 */
import { pageTokenQuery, readPageToken } from '../app/page-token'
import type { FUniver, Injector, IWorkbookData, Univer } from '@univerjs/presets'
import { CanceledError, CommandType, ICommandService, UserManagerService } from '@univerjs/presets'
import { appActions, onDocumentEvent } from '../app/documents'
import { collabApi, type ConnectedInfo, type DocSummary, shareUrl, type ShareLinkInfo } from './api'
import type { ClientStatus, CollabClient, LogEntry, MentionNotification, Peer, PublicUser, Role } from './client'
import type { UniverReplica } from './replica'

export type Dialog = 'signin' | 'share' | 'open' | null

export interface CollabState {
  user: PublicUser | null
  /** Whether the server answered at all (the static `vite preview`-less builds have no server). */
  available: boolean
  doc: { id: string; name: string; role: Role } | null
  status: ClientStatus | null
  peers: Peer[]
  members: PublicUser[]
  notifications: MentionNotification[]
  notice: { text: string; kind: 'info' | 'warning' | 'error' } | null
  dialog: Dialog
  /** After signing in, what to do next. */
  pending: 'share' | 'open' | { redeem: string } | { doc: string } | null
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
  state: CollabState = { user: null, available: false, doc: null, status: null, peers: [], members: [], notifications: [], notice: null, dialog: null, pending: null }
  private readonly listeners = new Set<() => void>()
  private readonly injector: Injector
  private client: CollabClient | null = null
  private replica: UniverReplica | null = null
  private socket: WebSocket | null = null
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

  /** Follows a share link (#share=token) or a shared document to reopen (#doc=id) in the address. */
  private async followLink(): Promise<void> {
    const hash = new URLSearchParams(location.hash.slice(1))
    const token = hash.get('share')
    const doc = hash.get('doc')
    if (token) {
      history.replaceState(null, '', location.pathname + location.search)
      // From another device in LAN mode the link is also this device's pass (needed to join as a guest).
      await collabApi.enter(token).catch(() => {})
      await this.afterSignIn({ redeem: token })
    } else if (doc && doc !== this.state.doc?.id) await this.afterSignIn({ doc })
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
    // At start-up (a #doc= link) the app shell may not have registered its actions yet.
    for (let i = 0; i < 100 && !appActions(); i++) await new Promise((resolve) => setTimeout(resolve, 50))
    const actions = appActions()
    if (!actions) return
    if (!options.skipConfirm && !actions.confirmDiscard()) return
    this.leave()
    // The sync client and the transforms are their own chunk, loaded when a shared workbook opens.
    const [meta, { UniverReplica }, { CollabClient }] = await Promise.all([collabApi.doc(docId), import('./replica'), import('./client')])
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
        this.set({ doc: { id: docId, name: info.name, role: info.role } })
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
      revoked: (message) => this.leave(`${message} The workbook stays open here as a local copy.`),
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
    this.set({ doc: { id: docId, name: meta.name, role: meta.role }, status: original.status(), peers: [], notifications: [] })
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
    const token = readPageToken(document.cookie)
    if (!token) void pageTokenQuery()
    const url = `${location.protocol === 'https:' ? 'wss' : 'ws'}://${location.host}/api/collab${token ? `?page=${encodeURIComponent(token)}` : ''}`
    const socket = new WebSocket(url)
    this.socket = socket
    socket.onopen = () => {
      this.attempts = 0
      client.connected((message) => {
        if (socket.readyState === WebSocket.OPEN) socket.send(JSON.stringify(message))
      })
    }
    socket.onmessage = (event) => {
      if (this.client !== client) return
      try {
        client.receive(JSON.parse(String(event.data)))
      } catch (error) {
        console.error('[collab]', error)
      }
    }
    socket.onclose = (event) => {
      if (this.socket !== socket) return
      this.socket = null
      if (this.closing || this.client !== client) return
      if (event.code === 4403 || event.code === 4404) return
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

  links = (): Promise<ShareLinkInfo[]> => (this.state.doc ? collabApi.links(this.state.doc.id).then((r) => r.links) : Promise.resolve([]))

  async createLink(role: 'view' | 'edit', expiresInHours: number | null, guests = true): Promise<{ link: ShareLinkInfo; url: string }> {
    if (!this.state.doc) throw new Error('No shared workbook is open.')
    const { link, token } = await collabApi.createLink(this.state.doc.id, role, expiresInHours, guests)
    return { link, url: shareUrl(token) }
  }

  revokeLink = (linkId: string) => (this.state.doc ? collabApi.revokeLink(this.state.doc.id, linkId) : Promise.reject(new Error('No shared workbook.')))

  connected = (): Promise<ConnectedInfo[]> => (this.state.doc ? collabApi.connected(this.state.doc.id).then((r) => r.connected) : Promise.resolve([]))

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
    return { client: this.client, replica: this.replica, socket: this.socket }
  }

  dispose(): void {
    // The page is going (or reloading): keep #doc= so a reload reopens the shared workbook.
    this.leave(undefined, { keepLink: true })
    clearInterval(this.hashTimer)
    this.disposers.forEach((d) => d())
    this.listeners.clear()
  }
}
