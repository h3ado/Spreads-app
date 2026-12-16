/**
 * Internet share links. Everything secret travels in the #fragment, which browsers never
 * send to a server (not to the app's own server, not to the relay):
 *
 *   https://<app>/#relay=<relay URL>&room=<128-bit hex>&t=<access token>&k=<room key>
 *   … &kp=<passphrase-wrapped room key> instead of &k= when a passphrase protects the link
 *
 * An edit link carries the write token, a view link the read-only token. The role is not
 * in the link: the relay decides it from the token.
 *
 * This module has no browser dependencies and is shared by the page and the tests. The
 * same relay URL rules are enforced again by the local server (server/collab/relay-proxy.mjs).
 */

export interface RelayLink {
  /** wss://host[:port][/path] (ws:// only for this computer). */
  relay: string
  room: string
  token: string
  /** The room key, base64url (32 bytes). */
  key?: string
  /** The room key wrapped with a passphrase (src/collab/relay/crypto.ts). */
  wrapped?: string
}

export const ROOM_ID = /^[0-9a-f]{32}$/
export const ACCESS_TOKEN = /^[A-Za-z0-9_-]{43}$/
const KEY = /^[A-Za-z0-9_-]{43}$/
const WRAPPED = /^[A-Za-z0-9_-]{60,200}$/

const LOOPBACK = /^(localhost|127(?:\.\d{1,3}){3}|\[::1\])$/i

/**
 * Normalises a relay address the user typed: https:// becomes wss://, http:// ws://.
 * Only wss/https anywhere; ws/http only for this computer (testing a relay locally).
 * No user name or password, query or fragment. Returns null when not acceptable.
 */
export function normaliseRelayUrl(text: string): string | null {
  let url: URL
  try {
    url = new URL(text.trim())
  } catch {
    return null
  }
  const scheme = url.protocol === 'https:' || url.protocol === 'wss:' ? 'wss:' : url.protocol === 'http:' || url.protocol === 'ws:' ? 'ws:' : null
  if (!scheme) return null
  if (scheme === 'ws:' && !LOOPBACK.test(url.hostname)) return null
  if (url.username || url.password || url.search || url.hash || !url.hostname) return null
  const path = url.pathname.replace(/\/+$/, '')
  return `${scheme}//${url.host}${path}`
}

export function relayLinkFragment(link: RelayLink): string {
  const params = new URLSearchParams()
  params.set('relay', link.relay)
  params.set('room', link.room)
  params.set('t', link.token)
  if (link.wrapped) params.set('kp', link.wrapped)
  else if (link.key) params.set('k', link.key)
  return params.toString()
}

/** The link to hand out: this app's address with the room in the fragment. */
export function relayLinkUrl(base: string, link: RelayLink): string {
  return `${base.replace(/#.*$/, '')}#${relayLinkFragment(link)}`
}

/** Reads an internet link (a full URL or just its fragment); null when it is not one. */
export function parseRelayLink(text: string): RelayLink | null {
  const trimmed = text.trim()
  const hash = trimmed.includes('#') ? trimmed.slice(trimmed.indexOf('#') + 1) : trimmed
  const params = new URLSearchParams(hash)
  const relayText = params.get('relay')
  if (!relayText) return null
  const relay = normaliseRelayUrl(relayText)
  const room = params.get('room') ?? ''
  const token = params.get('t') ?? ''
  const key = params.get('k') ?? undefined
  const wrapped = params.get('kp') ?? undefined
  if (!relay || !ROOM_ID.test(room) || !ACCESS_TOKEN.test(token)) return null
  if (key !== undefined && !KEY.test(key)) return null
  if (wrapped !== undefined && !WRAPPED.test(wrapped)) return null
  if (!key && !wrapped) return null
  return { relay, room, token, ...(wrapped ? { wrapped } : { key }) }
}

/** Whether a fragment (location.hash without '#') is an internet link. */
export function isRelayFragment(hash: string): boolean {
  return new URLSearchParams(hash).has('relay')
}

/** The document id a room has in the app (`shared-<docId>` is its unit id). */
export const relayDocId = (room: string) => `r-${room}`
export const roomOfDocId = (docId: string): string | null => (/^r-[0-9a-f]{32}$/.test(docId) ? docId.slice(2) : null)
