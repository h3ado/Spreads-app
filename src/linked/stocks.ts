/**
 * The Stocks data type on the UI thread: text to tickers and tickers to
 * entities, through the app's own server (`/api/market/search` and
 * `/api/market/profile`, server/market-proxy.mjs). The browser never talks to a
 * market-data service; which one the server uses, if any, is MARKET_PROVIDER
 * (docs/market-data.md). Without one every request fails with the
 * "not configured" message and no cell is changed.
 */
import { serverErrorMessage } from '../app/offline'
import type { LinkedEntity } from './model'

export type Fetcher = (url: string, init: RequestInit) => Promise<Response>

export interface StockHit {
  symbol: string
  name: string
  exchange: string
}

export interface StockProfile {
  symbol: string
  name: string
  exchange: string
  currency: string
  price: number
  change: number | null
  changePercent: number | null
  marketCap: number | null
  volume: number | null
  high52: number | null
  low52: number | null
  pe: number | null
  open: number | null
  high: number | null
  low: number | null
  previousClose: number | null
  lastTradeTime: string | null
}

export type Failure = { ok: false; code: string; message: string }

const isObject = (value: unknown): value is Record<string, unknown> => typeof value === 'object' && value !== null && !Array.isArray(value)
const num = (value: unknown): number | null => (typeof value === 'number' && Number.isFinite(value) ? value : null)

async function getJson(url: string, fetcher: Fetcher): Promise<{ ok: true; data: unknown } | Failure> {
  let response: Response
  try {
    response = await fetcher(url, { method: 'GET', credentials: 'same-origin', cache: 'no-store' })
  } catch (error) {
    return { ok: false, code: 'unavailable', message: serverErrorMessage(error, 'Could not reach the app\'s server for market data.') }
  }
  const parsed = await response.json().catch(() => null) as { ok?: boolean; data?: unknown; error?: { code?: string; message?: string } } | null
  if (response.ok && parsed?.ok) return { ok: true, data: parsed.data }
  return { ok: false, code: parsed?.error?.code ?? 'upstream', message: parsed?.error?.message ?? `Market data request failed (${response.status}).` }
}

export function readHit(raw: unknown): StockHit | null {
  if (!isObject(raw) || typeof raw.symbol !== 'string' || typeof raw.name !== 'string') return null
  return { symbol: raw.symbol, name: raw.name, exchange: typeof raw.exchange === 'string' ? raw.exchange : '' }
}

export function readProfile(raw: unknown): StockProfile | null {
  if (!isObject(raw) || typeof raw.symbol !== 'string' || typeof raw.name !== 'string' || num(raw.price) === null) return null
  return {
    symbol: raw.symbol,
    name: raw.name,
    exchange: typeof raw.exchange === 'string' ? raw.exchange : '',
    currency: typeof raw.currency === 'string' ? raw.currency : '',
    price: raw.price as number,
    change: num(raw.change),
    changePercent: num(raw.changePercent),
    marketCap: num(raw.marketCap),
    volume: num(raw.volume),
    high52: num(raw.high52),
    low52: num(raw.low52),
    pe: num(raw.pe),
    open: num(raw.open),
    high: num(raw.high),
    low: num(raw.low),
    previousClose: num(raw.previousClose),
    lastTradeTime: typeof raw.lastTradeTime === 'string' ? raw.lastTradeTime : null,
  }
}

/** Instruments whose name or ticker matches a cell's text, best first. */
export async function searchStocks(query: string, fetcher: Fetcher = fetch): Promise<{ ok: true; hits: StockHit[] } | Failure> {
  const answer = await getJson(`/api/market/search?q=${encodeURIComponent(query.trim().slice(0, 60))}`, fetcher)
  if (!answer.ok) return answer
  return { ok: true, hits: (Array.isArray(answer.data) ? answer.data : []).map(readHit).filter((hit): hit is StockHit => hit !== null) }
}

export type ProfileResult = { symbol: string; profile: StockProfile } | { symbol: string; error: string }

/** Profiles of up to 20 symbols per request (more are split). Unknown symbols come back as errors, one by one. */
export async function fetchProfiles(symbols: string[], fetcher: Fetcher = fetch): Promise<{ ok: true; results: ProfileResult[] } | Failure> {
  const results: ProfileResult[] = []
  const unique = [...new Set(symbols)]
  for (let i = 0; i < unique.length; i += 20) {
    const batch = unique.slice(i, i + 20)
    const answer = await getJson(`/api/market/profile?symbols=${batch.map(encodeURIComponent).join(',')}`, fetcher)
    if (!answer.ok) return answer
    for (const item of Array.isArray(answer.data) ? answer.data : []) {
      if (!isObject(item) || typeof item.symbol !== 'string') continue
      const profile = item.ok ? readProfile(item.profile) : null
      if (profile) results.push({ symbol: item.symbol, profile })
      else results.push({ symbol: item.symbol, error: isObject(item.error) && typeof item.error.message === 'string' ? item.error.message : 'No data for this symbol.' })
    }
  }
  return { ok: true, results }
}

const fold = (text: string) => text.toLowerCase().replace(/[^a-z0-9]+/g, ' ').trim()
/** Words that do not tell two companies apart. */
const SUFFIXES = /\b(inc|corp|corporation|co|company|ltd|plc|sa|ag|nv|class [a-z]|the)\b/g
const core = (text: string) => fold(text).replace(SUFFIXES, ' ').replace(/\s+/g, ' ').trim()

/**
 * The search hit a cell's text clearly means, or null when a person should choose:
 * the text is the ticker (`MSFT`, `XNAS:MSFT`), the company's name without suffixes
 * ("Microsoft", "Microsoft Corporation"), or the only hit.
 */
export function clearHit(text: string, hits: StockHit[]): StockHit | null {
  const typed = text.trim()
  if (!hits.length) return null
  const upper = typed.toUpperCase()
  const byTicker = hits.find((hit) => hit.symbol === upper || `${hit.exchange}:${hit.symbol}` === upper)
  if (byTicker) return byTicker
  const wanted = core(typed)
  const byName = hits.filter((hit) => core(hit.name) === wanted)
  if (byName.length === 1) return byName[0]
  return hits.length === 1 ? hits[0] : null
}

/** Excel's serial number for an ISO date-time (UTC). */
const serialOf = (iso: string | null): number | null => {
  if (!iso) return null
  const ms = Date.parse(iso)
  return Number.isFinite(ms) ? ms / 86_400_000 + 25569 : null
}

/** The text a linked stock cell shows: "Microsoft Corp (XNAS:MSFT)". */
export const stockDisplay = (profile: Pick<StockProfile, 'name' | 'exchange' | 'symbol'>) =>
  `${profile.name} (${profile.exchange ? `${profile.exchange}:` : ''}${profile.symbol})`

export function stockEntity(profile: StockProfile, now = Date.now(), source = 'Market data provider of the app\'s server'): LinkedEntity {
  return {
    type: 'stock',
    id: profile.exchange ? `${profile.exchange}:${profile.symbol}` : profile.symbol,
    display: stockDisplay(profile),
    fields: {
      'Name': profile.name,
      'Ticker symbol': profile.symbol,
      'Exchange': profile.exchange || null,
      'Price': profile.price,
      'Change': profile.change,
      'Change (%)': profile.changePercent,
      'Currency': profile.currency || null,
      'Market cap': profile.marketCap,
      'Volume': profile.volume,
      '52 week high': profile.high52,
      '52 week low': profile.low52,
      'P/E': profile.pe,
      'Open': profile.open,
      'High': profile.high,
      'Low': profile.low,
      'Previous close': profile.previousClose,
      'Last trade time': serialOf(profile.lastTradeTime),
    },
    fetchedAt: now,
    source,
    asOf: profile.lastTradeTime ?? undefined,
  }
}
