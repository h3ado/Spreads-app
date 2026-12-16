/**
 * STOCKHISTORY, STOCKQUOTE, FXRATE and FXCONVERT on the UI thread: answers the formula worker's
 * requests from the workbook's saved market data or from the app's server
 * (`/api/market/*`), keeps new answers with the workbook, and refreshes on demand.
 *
 * Nothing is fetched on an edit or a recalculation: a request the workbook already
 * has an answer for is answered from it, so a reopened workbook shows its last
 * values offline. Only Refresh Market Data (all, or the selected cells) asks the
 * server again.
 */
import { serverErrorMessage } from '../../app/offline'
import type { MarketCellUse, MarketHost, MarketWorkerLink } from './functions'
import { isEntryData, type MarketEntry, type MarketErrorCode, type MarketRequest, NOT_CONFIGURED_MESSAGE, requestOfKey } from './protocol'
import type { FinanceStore } from '../store'

export type Fetcher = (url: string, init: RequestInit) => Promise<Response>

export interface MarketHostOptions {
  store: FinanceStore
  fetch?: Fetcher
  /** A request failed in a way the user should hear about (shown once per reason and session). */
  onProblem?: (message: string) => void
}

const cellKey = (unitId: string, sheetId: string, row: number, column: number) => `${unitId}|${sheetId}|${row}|${column}`

/** One request to the app's server. Never throws: failures come back as error entries. */
export async function fetchMarket(request: MarketRequest, fetcher: Fetcher = fetch): Promise<MarketEntry> {
  const body = request.kind === 'history'
    ? { symbol: request.symbol, start: request.start, end: request.end, interval: request.interval }
    : request.kind === 'fx'
      ? { from: request.from, to: request.to, ...(request.date ? { date: request.date } : {}) }
      : request.kind === 'fundamental'
        ? { symbol: request.symbol, field: request.field, period: request.period, ...(request.fiscalYear !== null ? { fiscalYear: request.fiscalYear } : {}) }
        : { symbol: request.symbol }
  let response: Response
  try {
    response = await fetcher(`/api/market/${request.kind}`, {
      method: 'POST',
      headers: { 'content-type': 'application/json' },
      credentials: 'same-origin',
      cache: 'no-store',
      body: JSON.stringify(body),
    })
  } catch (error) {
    return { state: 'error', code: 'unavailable', message: serverErrorMessage(error, 'Could not reach the app\'s server for market data.') }
  }
  type Reply = { ok?: boolean; data?: unknown; error?: { code?: string; message?: string } }
  const parsed = await response.json().catch(() => null) as Reply | null
  if (response.ok && parsed?.ok && isEntryData(request, parsed.data)) return { state: 'done', data: parsed.data, fetchedAt: Date.now() }
  if (response.status === 404 && !parsed?.error) {
    // An app server without the market route (an old build, a static host).
    return { state: 'error', code: 'not-configured', message: NOT_CONFIGURED_MESSAGE }
  }
  const code = (parsed?.error?.code ?? 'upstream') as MarketErrorCode
  return { state: 'error', code, message: parsed?.error?.message ?? `Market data request failed (${response.status}).` }
}

export class MarketDataHost implements MarketHost {
  private link: MarketWorkerLink | null = null
  /** Answers fetched this session, by key: errors live only here, successes also in the store. */
  private readonly session = new Map<string, MarketEntry>()
  private readonly inFlight = new Map<string, Promise<MarketEntry>>()
  /** Keys each workbook has asked for. */
  private readonly byUnit = new Map<string, Set<string>>()
  /** Keys each formula cell uses. */
  private readonly byCell = new Map<string, Set<string>>()
  private readonly told = new Set<string>()

  constructor(private readonly options: MarketHostOptions) {}

  connect(link: MarketWorkerLink): void {
    this.link = link
  }

  request = async (unitId: string, key: string): Promise<MarketEntry> => {
    this.note(unitId, key)
    const saved = this.options.store.market(unitId, key)
    if (saved) return { state: 'done', data: saved.data, fetchedAt: saved.fetchedAt }
    const known = this.session.get(key)
    if (known) {
      if (known.state === 'done') this.options.store.putMarket(unitId, key, { data: known.data, fetchedAt: known.fetchedAt })
      return known
    }
    return this.fetchKey(unitId, key)
  }

  used = (use: MarketCellUse): void => {
    const id = cellKey(use.unitId, use.sheetId, use.row, use.column)
    let keys = this.byCell.get(id)
    if (!keys) this.byCell.set(id, (keys = new Set()))
    keys.add(use.key)
    this.note(use.unitId, use.key)
  }

  /** Puts a workbook's saved answers into the formula worker's cache (on open). */
  prime(unitId: string): void {
    const market = this.options.store.get(unitId).market
    const entries = Object.entries(market).map(([key, saved]): [string, MarketEntry] => [key, { state: 'done', data: saved.data, fetchedAt: saved.fetchedAt }])
    if (entries.length) this.link?.prime(entries)
  }

  /** Keys a workbook uses: saved ones and ones asked for this session. */
  keysOf(unitId: string): string[] {
    return [...new Set([...Object.keys(this.options.store.get(unitId).market), ...(this.byUnit.get(unitId) ?? [])])]
  }

  /** Keys used by the formula cells in a range. */
  keysIn(unitId: string, sheetId: string, range: { startRow: number; endRow: number; startColumn: number; endColumn: number }): string[] {
    const out = new Set<string>()
    for (const [id, keys] of this.byCell) {
      const [u, s, r, c] = id.split('|')
      const row = Number(r)
      const column = Number(c)
      if (u === unitId && s === sheetId && row >= range.startRow && row <= range.endRow && column >= range.startColumn && column <= range.endColumn) keys.forEach((key) => out.add(key))
    }
    return [...out]
  }

  /** The error a cell's market data last came back with, if any. */
  problemAt(unitId: string, sheetId: string, row: number, column: number): string | null {
    for (const key of this.byCell.get(cellKey(unitId, sheetId, row, column)) ?? []) {
      const entry = this.session.get(key)
      if (entry?.state === 'error') return entry.message
    }
    return null
  }

  /**
   * Asks the server again for the given keys (all the workbook's by default). Old values
   * stay in the cells until the new ones arrive. Resolves with how many were refreshed and
   * how many failed.
   */
  async refresh(unitId: string, keys: string[] = this.keysOf(unitId)): Promise<{ refreshed: number; failed: number; messages: string[] }> {
    let refreshed = 0
    let failed = 0
    const messages = new Set<string>()
    await Promise.all(keys.map(async (key) => {
      const entry = await this.fetchKey(unitId, key, true)
      if (entry.state === 'done') refreshed++
      else {
        failed++
        messages.add(entry.message)
      }
    }))
    return { refreshed, failed, messages: [...messages] }
  }

  private note(unitId: string, key: string): void {
    let keys = this.byUnit.get(unitId)
    if (!keys) this.byUnit.set(unitId, (keys = new Set()))
    keys.add(key)
  }

  /** Fetches one key (sharing a fetch already on its way), stores it, and hands it to the worker when refreshing. */
  private fetchKey(unitId: string, key: string, push = false): Promise<MarketEntry> {
    const request = requestOfKey(key)
    if (!request) return Promise.resolve({ state: 'error', code: 'invalid-request', message: 'Not a market-data request.' })
    let pending = this.inFlight.get(key)
    if (!pending) {
      pending = fetchMarket(request, this.options.fetch).then((entry) => {
        this.inFlight.delete(key)
        this.session.set(key, entry)
        if (entry.state === 'error' && !this.told.has(entry.code)) {
          this.told.add(entry.code)
          this.options.onProblem?.(entry.message)
        }
        return entry
      })
      this.inFlight.set(key, pending)
    }
    return pending.then((entry) => {
      if (entry.state === 'done') this.options.store.putMarket(unitId, key, { data: entry.data, fetchedAt: entry.fetchedAt })
      // A failed refresh keeps the old value in the cell; a failed first request shows the error.
      if (push && (entry.state === 'done' || !this.options.store.market(unitId, key))) this.link?.respond(key, entry)
      return entry
    })
  }

  /** Forgets session answers (a new workbook keeps nothing from the old one except shared fetches). */
  dispose(): void {
    this.link?.dispose()
    this.link = null
    this.session.clear()
    this.byUnit.clear()
    this.byCell.clear()
  }
}
