/**
 * Internet collaboration in the page (loaded only when used): opening a socket to the user's
 * relay through the app's own server, creating, rotating and closing rooms, and remembering
 * the rooms this browser owns or joined.
 *
 * The page never connects to the relay itself: its WebSocket goes to
 * `/api/collab/relay?relay=<relay URL>` on its own origin (server/collab/relay-proxy.mjs), so the
 * page's `connect-src 'self'` stays as it is. Tokens and keys travel only inside messages
 * (tokens) or not at all (keys): no URL this page requests ever carries either.
 */
import { pageTokenQuery, readPageToken } from '../../app/page-token'
import type { PublicUser } from '../client'
import type { Channel } from '../session'
import { RelayAdapter } from './adapter'
import { deriveKeys, fromBase64Url, newRoomKey, type RoomKeys, seal, toBase64Url, unwrapRoomKey, wrapRoomKey } from './crypto'
import { normaliseRelayUrl, parseRelayLink, relayDocId, relayLinkFragment, relayLinkUrl, type RelayLink } from './link'

export { parseRelayLink, normaliseRelayUrl, relayDocId, relayLinkFragment }
export type { RelayLink }

type Message = Record<string, any> // eslint-disable-line @typescript-eslint/no-explicit-any

/** What opening a room needs: where, which room, which token, the key. */
export interface RoomAccess {
  relay: string
  room: string
  token: string
  /** The room key, base64url. */
  key: string
  name?: string
}

/** A room this browser created (kept in localStorage so the owner can stop sharing later). */
export interface OwnedRoom {
  relay: string
  room: string
  ownerToken: string
  writeToken: string
  readToken: string
  key: string
  /** The key wrapped with a passphrase, when the links are protected by one. */
  wrapped?: string
  name: string
  created: number
}

const OWNED_KEY = 'spreadsheet.relay.owned'
const JOINED_PREFIX = 'spreadsheet.relay.joined.'

// ------------------------------------------------------------------ storage

function readOwned(): Record<string, OwnedRoom> {
  try {
    const data = JSON.parse(localStorage.getItem(OWNED_KEY) ?? '{}')
    return data && typeof data === 'object' ? data : {}
  } catch {
    return {}
  }
}

export function ownedRoom(room: string): OwnedRoom | null {
  return readOwned()[room] ?? null
}

export function saveOwned(owned: OwnedRoom): void {
  localStorage.setItem(OWNED_KEY, JSON.stringify({ ...readOwned(), [owned.room]: owned }))
}

export function forgetOwned(room: string): void {
  const all = readOwned()
  delete all[room]
  localStorage.setItem(OWNED_KEY, JSON.stringify(all))
}

/** A joined room is remembered for this tab only (a reload reopens it; closing the tab forgets it). */
export function saveJoined(access: RoomAccess): void {
  sessionStorage.setItem(JOINED_PREFIX + access.room, JSON.stringify(access))
}

export function joinedRoom(room: string): RoomAccess | null {
  try {
    const data = JSON.parse(sessionStorage.getItem(JOINED_PREFIX + room) ?? 'null')
    return data && typeof data.token === 'string' ? data : null
  } catch {
    return null
  }
}

export function forgetJoined(room: string): void {
  sessionStorage.removeItem(JOINED_PREFIX + room)
}

/** How to open a room from this browser: the owner's own record first, then what this tab joined. */
export function accessFor(room: string): RoomAccess | null {
  const owned = ownedRoom(room)
  if (owned) return { relay: owned.relay, room, token: owned.ownerToken, key: owned.key, name: owned.name }
  return joinedRoom(room)
}

// ------------------------------------------------------------------ links

const appBase = () => `${location.origin}${location.pathname}`

export function shareLinks(owned: OwnedRoom): { edit: string; view: string } {
  const secret = owned.wrapped ? { wrapped: owned.wrapped } : { key: owned.key }
  return {
    edit: relayLinkUrl(appBase(), { relay: owned.relay, room: owned.room, token: owned.writeToken, ...secret }),
    view: relayLinkUrl(appBase(), { relay: owned.relay, room: owned.room, token: owned.readToken, ...secret }),
  }
}

/** The room key of a link, asking for the passphrase when it is wrapped. */
export async function keyOfLink(link: RelayLink, passphrase?: string): Promise<string> {
  if (link.key) return link.key
  if (!link.wrapped) throw new Error('This link has no key.')
  if (!passphrase) throw new Error('This link is protected by a passphrase.')
  return toBase64Url(await unwrapRoomKey(link.wrapped, passphrase))
}

// ------------------------------------------------------------------ relay settings (server side)

async function settingsCall(body?: unknown): Promise<string[]> {
  const res = await fetch('./api/collab/relay/settings', {
    method: body === undefined ? 'GET' : 'POST',
    credentials: 'same-origin',
    headers: body === undefined ? {} : { 'content-type': 'application/json' },
    body: body === undefined ? undefined : JSON.stringify(body),
  })
  const data = await res.json().catch(() => ({}))
  if (!res.ok) throw new Error((data as { error?: string }).error ?? `The server answered ${res.status}.`)
  return (data as { relays: string[] }).relays
}

export const relaySettings = {
  list: () => settingsCall(),
  add: (url: string) => settingsCall({ add: url }),
  remove: (url: string) => settingsCall({ remove: url }),
}

// ------------------------------------------------------------------ sockets

/** The page's socket URL: its own server, the relay address as a parameter (no token, no key). */
export function relaySocketUrl(relay: string): string {
  const token = readPageToken(document.cookie)
  if (!token) void pageTokenQuery()
  const params = new URLSearchParams()
  if (token) params.set('page', token)
  params.set('relay', relay)
  return `${location.protocol === 'https:' ? 'wss' : 'ws'}://${location.host}/api/collab/relay?${params}`
}

const CONTROL_TIMEOUT_MS = 20_000

/**
 * A short exchange with the relay outside a session (create, rotate, upload, delete): opens a
 * socket, runs `script` with a send function and the next-message reader, closes.
 */
async function control<T>(relay: string, script: (send: (message: Message) => void, next: (accept: (message: Message) => boolean) => Promise<Message>) => Promise<T>): Promise<T> {
  const ws = new WebSocket(relaySocketUrl(relay))
  const inbox: Message[] = []
  const waiters: Array<() => void> = []
  let closed: { code: number } | null = null
  const wake = () => waiters.splice(0).forEach((w) => w())
  ws.onmessage = (event) => {
    try {
      inbox.push(JSON.parse(String(event.data)))
    } catch {
      // Not JSON: ignored.
    }
    wake()
  }
  ws.onclose = (event) => {
    closed = { code: event.code }
    wake()
  }
  await new Promise<void>((resolve, reject) => {
    ws.onopen = () => resolve()
    ws.onerror = () => reject(new Error('The relay server could not be reached. Check its address and that it is running.'))
  })
  const send = (message: Message) => ws.send(JSON.stringify(message))
  const next = async (accept: (message: Message) => boolean): Promise<Message> => {
    const deadline = Date.now() + CONTROL_TIMEOUT_MS
    for (;;) {
      const index = inbox.findIndex((m) => accept(m) || m.t === 'denied' || m.t === 'error' || m.t === 'closed')
      if (index >= 0) {
        const [message] = inbox.splice(index, 1)
        if (!accept(message)) throw new Error(String(message.message ?? 'The relay refused.'))
        return message
      }
      if (closed) throw new Error('The relay closed the connection.')
      if (Date.now() > deadline) throw new Error('The relay did not answer.')
      await new Promise<void>((resolve) => {
        waiters.push(resolve)
        setTimeout(resolve, 500)
      })
    }
  }
  try {
    return await script(send, next)
  } finally {
    ws.close()
  }
}

/** Uploads the first (encrypted) snapshot of a fresh room as its owner. */
async function upload(relay: string, room: string, ownerToken: string, keys: RoomKeys, name: string, workbook: Record<string, unknown>): Promise<void> {
  const ct = await seal(keys, { v: 1, name, workbook }, room, 'snapshot', 0)
  await control(relay, async (send, next) => {
    send({ t: 'auth', room, token: ownerToken })
    await next((m) => m.t === 'welcome')
    send({ t: 'snapshot', seq: 0, ct })
    await next((m) => m.t === 'snapshot-ok')
  })
}

/** Share…, Internet: creates a room, makes a key, uploads the encrypted workbook. */
export async function createSharedRoom(options: { relay: string; admin?: string; name: string; workbook: Record<string, unknown>; passphrase?: string }): Promise<OwnedRoom> {
  const relay = normaliseRelayUrl(options.relay)
  if (!relay) throw new Error('That relay address is not acceptable.')
  const created = await control(relay, async (send, next) => {
    send({ t: 'create', ...(options.admin ? { admin: options.admin } : {}) })
    return next((m) => m.t === 'created')
  })
  const raw = newRoomKey()
  const keys = await deriveKeys(raw)
  const owned: OwnedRoom = {
    relay,
    room: String(created.room),
    ownerToken: String(created.tokens.owner),
    writeToken: String(created.tokens.write),
    readToken: String(created.tokens.read),
    key: toBase64Url(raw),
    ...(options.passphrase ? { wrapped: await wrapRoomKey(raw, options.passphrase) } : {}),
    name: options.name,
    created: Date.now(),
  }
  await upload(relay, owned.room, owned.ownerToken, keys, options.name, options.workbook)
  saveOwned(owned)
  return owned
}

/**
 * Rotate link: a new room with new tokens and a new key, holding the workbook as it is now.
 * The old room stays until the caller has told the people connected where it went and
 * deleted it (session.ts).
 */
export async function rotateRoom(owned: OwnedRoom, workbook: Record<string, unknown>, passphrase?: string): Promise<OwnedRoom> {
  const rotated = await control(owned.relay, async (send, next) => {
    send({ t: 'auth', room: owned.room, token: owned.ownerToken })
    await next((m) => m.t === 'welcome')
    send({ t: 'rotate' })
    return next((m) => m.t === 'rotated')
  })
  const raw = newRoomKey()
  const keys = await deriveKeys(raw)
  const next: OwnedRoom = {
    relay: owned.relay,
    room: String(rotated.room),
    ownerToken: String(rotated.tokens.owner),
    writeToken: String(rotated.tokens.write),
    readToken: String(rotated.tokens.read),
    key: toBase64Url(raw),
    ...(passphrase ? { wrapped: await wrapRoomKey(raw, passphrase) } : {}),
    name: owned.name,
    created: Date.now(),
  }
  await upload(next.relay, next.room, next.ownerToken, keys, next.name, workbook)
  saveOwned(next)
  return next
}

/** Stop sharing: deletes the room on the relay (everyone is disconnected, the stored ciphertext removed). */
export async function deleteRoom(owned: OwnedRoom): Promise<void> {
  await control(owned.relay, async (send, next) => {
    send({ t: 'auth', room: owned.room, token: owned.ownerToken })
    await next((m) => m.t === 'welcome')
    send({ t: 'delete' })
    await next((m) => m.t === 'closed').catch(() => null)
  })
  forgetOwned(owned.room)
}

// ------------------------------------------------------------------ the session's transport

export interface RelaySession {
  access: RoomAccess
  adapter: RelayAdapter
  channel(): Channel
}

/** The transport for one shared room: the adapter (kept across reconnects) and a channel factory. */
export async function relaySession(options: { access: RoomAccess; user: PublicUser; unitId: string; docName: () => string; onMove(fragment: string): void; onSecurity(text: string): void }): Promise<RelaySession> {
  const keys = await deriveKeys(fromBase64Url(options.access.key))
  const adapter = new RelayAdapter({ room: options.access.room, token: options.access.token, keys, user: options.user, unitId: options.unitId, docName: options.docName, onMove: options.onMove, onSecurity: options.onSecurity })
  return {
    access: options.access,
    adapter,
    channel: () => relayChannel(adapter, options.access.relay),
  }
}

function relayChannel(adapter: RelayAdapter, relay: string): Channel {
  const ws = new WebSocket(relaySocketUrl(relay))
  const channel: Channel = {
    onopen: null,
    onmessage: null,
    onclose: null,
    send: (message) => void adapter.fromClient(message),
    close: () => ws.close(),
  }
  ws.onopen = () => {
    adapter.attach({ send: (message) => { if (ws.readyState === WebSocket.OPEN) ws.send(JSON.stringify(message)) } }, (message) => channel.onmessage?.(message))
    channel.onopen?.()
  }
  ws.onmessage = (event) => {
    let message: Message
    try {
      message = JSON.parse(String(event.data))
    } catch {
      return
    }
    void adapter.fromRelay(message)
  }
  ws.onclose = (event) => {
    adapter.detach()
    channel.onclose?.(event.code)
  }
  return channel
}

/** The fragment that sends one connected person to the rotated room, with their role's token. */
export function moveFragment(next: OwnedRoom, role: 'owner' | 'edit' | 'view'): string {
  return relayLinkFragment({ relay: next.relay, room: next.room, token: role === 'view' ? next.readToken : next.writeToken, key: next.key })
}

export { relayDocId as docIdOf }
