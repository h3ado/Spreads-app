/**
 * The browser's side of /api/connections (server/connections/proxy.mjs). The
 * browser never fetches a connection's data itself: it asks the app's own
 * server, which applies the SSRF guard and holds any credentials.
 */
import { isOfflineError } from '../app/offline'
import type { Column, Scalar } from './model'

export interface FetchedTable {
  columns: Column[]
  rows: Scalar[][]
  truncated: boolean
}

export interface SourceInfo {
  name: string
  kind: 'postgres' | 'rest'
}

export class ConnectionFetchError extends Error {
  constructor(message: string, readonly code: string, readonly status: number) {
    super(message)
    this.name = 'ConnectionFetchError'
  }
}

type FetchLike = typeof fetch

export async function fetchConnectionTable(request: Record<string, unknown>, options: { signal?: AbortSignal; fetchImpl?: FetchLike } = {}): Promise<FetchedTable> {
  const doFetch = options.fetchImpl ?? fetch
  let response: Response
  try {
    response = await doFetch('/api/connections/fetch', {
      method: 'POST',
      credentials: 'same-origin',
      cache: 'no-store',
      headers: { 'content-type': 'application/json' },
      body: JSON.stringify(request),
      signal: options.signal,
    })
  } catch (error) {
    if ((error as DOMException)?.name === 'AbortError') throw error
    if (isOfflineError(error) && error.reason === 'offline') throw new ConnectionFetchError(error.message, 'offline', 0)
    throw new ConnectionFetchError('The app\'s server could not be reached. Data connections need the local server (npm run dev or npm run serve).', 'offline', 0)
  }
  let body: { ok?: boolean; columns?: Column[]; rows?: Scalar[][]; truncated?: boolean; error?: { code?: string; message?: string } }
  try {
    body = await response.json()
  } catch {
    throw new ConnectionFetchError(response.status === 404 ? 'This server has no data-connection endpoint. Run the app with npm run dev or npm run serve.' : `The server answered ${response.status}.`, 'server', response.status)
  }
  if (!response.ok || !body.ok || !Array.isArray(body.columns) || !Array.isArray(body.rows)) {
    throw new ConnectionFetchError(body.error?.message ?? `The server answered ${response.status}.`, body.error?.code ?? 'server', response.status)
  }
  return { columns: body.columns, rows: body.rows, truncated: !!body.truncated }
}

export interface SourcesInfo {
  sources: SourceInfo[]
  allowPrivate: boolean
  maxRows: number
}

/** Source names the server knows (no secrets). Null when the server cannot be reached. */
export async function fetchSources(fetchImpl: FetchLike = fetch): Promise<SourcesInfo | null> {
  try {
    const response = await fetchImpl('/api/connections/sources', { credentials: 'same-origin', cache: 'no-store' })
    if (!response.ok) return null
    const body = await response.json() as Partial<SourcesInfo>
    return { sources: Array.isArray(body.sources) ? body.sources : [], allowPrivate: !!body.allowPrivate, maxRows: Number(body.maxRows) || 0 }
  } catch {
    return null
  }
}
