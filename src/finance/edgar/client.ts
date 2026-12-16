/**
 * The page's side of the SEC EDGAR endpoints (server/edgar/proxy.mjs): status, company search and
 * company facts, each answer read strictly again here (it came from the network through the
 * server; nothing is trusted as markup or code). Errors come back as `{ code, message }` with the
 * server's own message (never SEC's raw text).
 */
import { serverErrorMessage } from '../../app/offline'
import type { Company, CompanyFacts, ConceptFacts, Fact } from './types'

export type Fetcher = (url: string, init: RequestInit) => Promise<Response>
export interface EdgarError { code: string; message: string }
export type Result<T> = { ok: true; data: T } | { ok: false; error: EdgarError }

export interface EdgarStatus { configured: boolean; fake: boolean; message: string | null }

const ISO = /^\d{4}-\d{2}-\d{2}$/
const isRecord = (value: unknown): value is Record<string, unknown> => typeof value === 'object' && value !== null && !Array.isArray(value)
const text = (value: unknown, max: number): string | null => {
  if (typeof value !== 'string') return null
  // eslint-disable-next-line no-control-regex
  const clean = value.replace(/[\u0000-\u001f\u007f‪-‮⁦-⁩]/g, ' ').trim().slice(0, max)
  return clean || null
}

export function readCompanies(raw: unknown): Company[] {
  if (!Array.isArray(raw)) return []
  const out: Company[] = []
  for (const item of raw.slice(0, 10)) {
    if (!isRecord(item)) continue
    const cik = typeof item.cik === 'string' && /^\d{10}$/.test(item.cik) ? item.cik : null
    const ticker = typeof item.ticker === 'string' && /^[A-Z0-9][A-Z0-9.-]{0,9}$/.test(item.ticker) ? item.ticker : null
    const name = text(item.name, 160)
    if (cik && ticker && name) out.push({ cik, ticker, name })
  }
  return out
}

function readFact(raw: unknown): Fact | null {
  if (!isRecord(raw)) return null
  const { val, end, start, fy, fp, form, filed, frame, accn } = raw
  if (typeof val !== 'number' || !Number.isFinite(val)) return null
  if (typeof end !== 'string' || !ISO.test(end) || typeof filed !== 'string' || !ISO.test(filed)) return null
  if (start !== undefined && (typeof start !== 'string' || !ISO.test(start) || start > end)) return null
  if (fy !== null && (typeof fy !== 'number' || !Number.isInteger(fy))) return null
  if (fp !== null && (typeof fp !== 'string' || !/^(FY|Q[1-4]|H[12])$/.test(fp))) return null
  if (typeof form !== 'string' || !/^[0-9A-Z][0-9A-Z\-/ ]{0,15}$/.test(form)) return null
  if (typeof accn !== 'string' || !/^\d{10}-\d{2}-\d{6}$/.test(accn)) return null
  const fact: Fact = { val, end, fy: fy as number | null, fp: fp as string | null, form, filed, accn }
  if (typeof start === 'string') fact.start = start
  if (typeof frame === 'string' && /^CY\d{4}(Q[1-4])?I?$/.test(frame)) fact.frame = frame
  return fact
}

export function readCompanyFacts(raw: unknown): CompanyFacts | null {
  if (!isRecord(raw) || typeof raw.cik !== 'string' || !/^\d{10}$/.test(raw.cik) || !isRecord(raw.concepts)) return null
  const concepts: Record<string, ConceptFacts> = {}
  for (const [id, entry] of Object.entries(raw.concepts)) {
    if (!/^(us-gaap|ifrs-full|dei):[A-Za-z][A-Za-z0-9_]{0,200}$/.test(id) || !isRecord(entry) || !isRecord(entry.units)) continue
    const units: Record<string, Fact[]> = {}
    for (const [unit, list] of Object.entries(entry.units)) {
      if (!/^[A-Za-z]{2,12}(\/[A-Za-z]{2,12})?$/.test(unit) || !Array.isArray(list)) continue
      const facts = list.map(readFact).filter((f): f is Fact => f !== null)
      if (facts.length) units[unit] = facts
    }
    if (Object.keys(units).length) concepts[id] = { label: text(entry.label, 200), units }
  }
  const ticker = typeof raw.ticker === 'string' && /^[A-Z0-9][A-Z0-9.-]{0,9}$/.test(raw.ticker) ? raw.ticker : null
  return {
    cik: raw.cik,
    ticker,
    name: text(raw.name, 160) ?? `CIK ${raw.cik}`,
    concepts,
    dropped: typeof raw.dropped === 'number' && Number.isInteger(raw.dropped) && raw.dropped >= 0 ? raw.dropped : 0,
  }
}

async function get<T>(fetcher: Fetcher, url: string, read: (data: unknown) => T | null): Promise<Result<T>> {
  try {
    const response = await fetcher(url, { method: 'GET', credentials: 'same-origin', cache: 'no-store' })
    const body = await response.json().catch(() => null) as { ok?: unknown; data?: unknown; error?: { code?: unknown; message?: unknown } } | null
    if (response.ok && body?.ok === true) {
      const data = read(body.data)
      return data === null ? { ok: false, error: { code: 'upstream', message: 'The app\'s server sent an answer in an unexpected form.' } } : { ok: true, data }
    }
    return {
      ok: false,
      error: {
        code: typeof body?.error?.code === 'string' ? body.error.code : 'upstream',
        message: typeof body?.error?.message === 'string' ? body.error.message.slice(0, 400) : `The request failed (${response.status}).`,
      },
    }
  } catch (error) {
    return { ok: false, error: { code: 'unavailable', message: serverErrorMessage(error, 'Could not reach the app\'s server.') } }
  }
}

export async function edgarStatus(fetcher: Fetcher = fetch): Promise<EdgarStatus | EdgarError> {
  try {
    const response = await fetcher('/api/edgar/status', { method: 'GET', credentials: 'same-origin', cache: 'no-store' })
    const body = await response.json().catch(() => null) as Record<string, unknown> | null
    if (!response.ok || !body || typeof body.configured !== 'boolean') return { code: 'unavailable', message: `The app's server did not report the SEC EDGAR status (${response.status}).` }
    return { configured: body.configured, fake: body.fake === true, message: text(body.message, 400) }
  } catch (error) {
    return { code: 'unavailable', message: serverErrorMessage(error, 'Could not reach the app\'s server.') }
  }
}

export const searchCompanies = (query: string, fetcher: Fetcher = fetch) =>
  get(fetcher, `/api/edgar/search?q=${encodeURIComponent(query.trim().slice(0, 60))}`, readCompanies)

export const companyFacts = (cik: string, fetcher: Fetcher = fetch) =>
  get(fetcher, `/api/edgar/facts?cik=${encodeURIComponent(cik)}`, readCompanyFacts)
