/**
 * REST calls to the collaboration server (server/collab/index.mjs). The session
 * cookie is HttpOnly: the page never sees it; `credentials: 'same-origin'`
 * sends it.
 */
import type { PublicUser, Role } from './client'

export interface DocSummary {
  id: string
  name: string
  role: Role
  owner: PublicUser | null
  created: string
  updated: string
  connected: number
}

export interface ShareLinkInfo {
  id: string
  role: 'view' | 'edit'
  hint: string
  created: string
  expires: string | null
  revoked: boolean
  active: boolean
  /** Whether new guests from another device may join through it (LAN mode). */
  guests?: boolean
}

export interface ConnectedInfo {
  sessionId: string
  user: PublicUser
  role: Role
  since: string
  sheetId: string | null
  /** Device address and whether it is this computer: owner controls only. */
  address?: string | null
  local?: boolean
}

/** Whether the server is shared on the local network (server/collab/lan.mjs). Read-only: no request can turn it on. */
export interface NetworkInfo {
  lan: boolean
  bind: string | null
  open: boolean
  tls: boolean
  /** Addresses for other devices (owner controls only). */
  urls?: string[]
  you: { local: boolean; admin: boolean }
}

export interface SessionInfo {
  sessionId: string
  user: PublicUser
  docId: string | null
  docName: string | null
  role: Role | null
  address: string | null
  local: boolean
  since: string
}

export class CollabApiError extends Error {
  constructor(readonly status: number, message: string) {
    super(message)
  }
}

async function call<T>(path: string, init: { method?: string; body?: unknown } = {}): Promise<T> {
  let res: Response
  try {
    res = await fetch(`./api/collab${path}`, {
      method: init.method ?? 'GET',
      credentials: 'same-origin',
      headers: init.body === undefined ? {} : { 'content-type': 'application/json' },
      body: init.body === undefined ? undefined : JSON.stringify(init.body),
    })
  } catch {
    throw new CollabApiError(0, 'The collaboration server cannot be reached. Is the app running from `npm run dev` or `npm run serve`?')
  }
  const data = await res.json().catch(() => ({}))
  if (!res.ok) throw new CollabApiError(res.status, (data as { error?: string }).error ?? `The server answered ${res.status}.`)
  return data as T
}

export const collabApi = {
  status: () => call<{ enabled: boolean; user: PublicUser | null }>('/status'),
  register: (name: string, password: string) => call<{ user: PublicUser }>('/auth/register', { method: 'POST', body: { name, password } }),
  login: (name: string, password: string) => call<{ user: PublicUser }>('/auth/login', { method: 'POST', body: { name, password } }),
  guest: (name: string) => call<{ user: PublicUser }>('/auth/guest', { method: 'POST', body: { name } }),
  logout: () => call<{ ok: true }>('/auth/logout', { method: 'POST' }),
  updateMe: (change: { name?: string; color?: string }) => call<{ user: PublicUser }>('/auth/me', { method: 'PATCH', body: change }),
  docs: () => call<{ docs: DocSummary[] }>('/docs'),
  doc: (id: string) => call<DocSummary>(`/docs/${id}`),
  createDoc: (name: string, workbook: unknown) => call<DocSummary>('/docs', { method: 'POST', body: { name, workbook } }),
  deleteDoc: (id: string) => call<{ ok: true }>(`/docs/${id}`, { method: 'DELETE' }),
  links: (id: string) => call<{ links: ShareLinkInfo[] }>(`/docs/${id}/links`),
  createLink: (id: string, role: 'view' | 'edit', expiresInHours: number | null, guests = true) => call<{ link: ShareLinkInfo; token: string }>(`/docs/${id}/links`, { method: 'POST', body: { role, expiresInHours, guests } }),
  revokeLink: (id: string, linkId: string) => call<{ link: ShareLinkInfo }>(`/docs/${id}/links/${linkId}/revoke`, { method: 'POST' }),
  connected: (id: string) => call<{ connected: ConnectedInfo[] }>(`/docs/${id}/connected`),
  redeem: (token: string) => call<{ docId: string; name: string; role: Role }>('/links/redeem', { method: 'POST', body: { token } }),
  /** Exchanges a share token for this device's LAN pass (a no-op on the server's own computer or with LAN mode off). */
  enter: (token: string) => call<{ ok: true; needed: boolean; guests?: boolean }>('/lan/enter', { method: 'POST', body: { token } }),
  network: () => call<NetworkInfo>('/network').then((info) => {
    lanBase = info.lan && info.urls?.length ? info.urls[0] : null
    return info
  }),
  sessions: (docId?: string) => call<{ sessions: SessionInfo[] }>(`/sessions${docId ? `?doc=${encodeURIComponent(docId)}` : ''}`),
  kick: (sessionId: string) => call<{ ok: true; closed: number }>(`/sessions/${encodeURIComponent(sessionId)}/kick`, { method: 'POST' }),
}

/** In LAN mode, the address other devices use (set by `collabApi.network()` for the owner). */
let lanBase: string | null = null

const LOOPBACK = /^(localhost|127(?:\.\d{1,3}){3}|\[::1\])$/

/**
 * The link to hand out: the token travels in the fragment, which browsers never send
 * to a server. In LAN mode a link made on this computer (localhost) uses the network
 * address instead, so it works on the other devices.
 */
export function shareUrl(token: string): string {
  const base = lanBase && LOOPBACK.test(location.hostname) ? lanBase : `${location.origin}${location.pathname}`
  return `${base}#share=${token}`
}
