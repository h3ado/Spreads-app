// @ts-check
/**
 * Strict readers for what SEC EDGAR sends (everything fetched is untrusted) and for what the
 * browser asks. Anything unexpected is dropped or refused, never passed on:
 *
 * - `readTickers`: www.sec.gov/files/company_tickers.json, an object of
 *   `{ cik_str: number, ticker: string, title: string }` (at most 30,000 kept).
 * - `readCompanyFacts`: data.sec.gov/api/xbrl/companyfacts/CIK##########.json, reduced to the
 *   concepts the import reads (server/edgar/concepts.mjs), each with at most 8 units and the
 *   newest 4,000 facts per unit (100,000 in all). A fact keeps only `val` (finite number), `end`,
 *   `start?`, `fy`, `fp`, `form`, `filed`, `frame?`, `accn`, each checked; others are ignored.
 * - `checkSearchQuery`, `checkCik`: the two routes' query parameters.
 */
import { isoDay, isRecord, str } from '../market/http.mjs'

export const MAX_TICKERS = 30_000
export const MAX_UNITS_PER_CONCEPT = 8
export const MAX_FACTS_PER_UNIT = 4_000
export const MAX_FACTS = 100_000

const TICKER = /^[A-Z0-9][A-Z0-9.\-]{0,9}$/
const UNIT = /^[A-Za-z]{2,12}(?:\/[A-Za-z]{2,12})?$/
const FORM = /^[0-9A-Z][0-9A-Z\-/ ]{0,15}$/
const FP = new Set(['FY', 'Q1', 'Q2', 'Q3', 'Q4', 'H1', 'H2'])
const FRAME = /^CY\d{4}(?:Q[1-4])?I?$/
const ACCN = /^\d{10}-\d{2}-\d{6}$/
const CONCEPT = /^[A-Za-z][A-Za-z0-9_]{0,200}$/

/**
 * @typedef {{ cik: string, ticker: string, name: string }} Company
 * @typedef {{ val: number, end: string, start?: string, fy: number | null, fp: string | null, form: string, filed: string, frame?: string, accn: string }} Fact
 * @typedef {{ label: string | null, units: Record<string, Fact[]> }} ConceptFacts
 * @typedef {{ cik: string, name: string, concepts: Record<string, ConceptFacts>, dropped: number }} CompanyFacts
 */

/** A CIK as EDGAR's ten-digit, zero-padded text. @param {number} n */
export const padCik = (n) => String(n).padStart(10, '0')

/** @param {unknown} value @returns {number | null} */
function cikNumber(value) {
  const n = typeof value === 'string' && /^\d{1,10}$/.test(value) ? Number(value) : value
  return typeof n === 'number' && Number.isInteger(n) && n > 0 && n < 1e10 ? n : null
}

/**
 * company_tickers.json → companies. Entries with a bad CIK, ticker or name are skipped.
 * @param {unknown} json @returns {Company[] | null} null when the shape is wrong altogether
 */
export function readTickers(json) {
  if (!isRecord(json)) return null
  /** @type {Company[]} */
  const out = []
  for (const key of Object.keys(json)) {
    if (out.length >= MAX_TICKERS) break
    const entry = json[key]
    if (!isRecord(entry)) continue
    const cik = cikNumber(entry.cik_str)
    const ticker = typeof entry.ticker === 'string' ? entry.ticker.trim().toUpperCase() : ''
    const name = str(entry.title, 160)
    if (cik === null || !TICKER.test(ticker) || !name) continue
    out.push({ cik: padCik(cik), ticker, name })
  }
  return out
}

/** @param {unknown} value @returns {Fact | null} */
export function readFact(value) {
  if (!isRecord(value)) return null
  const val = value.val
  if (typeof val !== 'number' || !Number.isFinite(val)) return null
  const end = isoDay(value.end)
  const filed = isoDay(value.filed)
  if (!end || !filed || typeof value.end !== 'string' || value.end.length !== 10 || typeof value.filed !== 'string' || value.filed.length !== 10) return null
  /** @type {string | undefined} */
  let start
  if (value.start !== undefined && value.start !== null) {
    const s = typeof value.start === 'string' && value.start.length === 10 ? isoDay(value.start) : null
    if (!s || s > end) return null
    start = s
  }
  const fy = value.fy === undefined || value.fy === null ? null : value.fy
  if (fy !== null && (typeof fy !== 'number' || !Number.isInteger(fy) || fy < 1900 || fy > 2200)) return null
  const fp = value.fp === undefined || value.fp === null ? null : value.fp
  if (fp !== null && (typeof fp !== 'string' || !FP.has(fp))) return null
  if (typeof value.form !== 'string' || !FORM.test(value.form)) return null
  if (typeof value.accn !== 'string' || !ACCN.test(value.accn)) return null
  /** @type {Fact} */
  const fact = { val, end, fy: /** @type {number | null} */ (fy), fp: /** @type {string | null} */ (fp), form: value.form, filed, accn: value.accn }
  if (start) fact.start = start
  if (typeof value.frame === 'string' && FRAME.test(value.frame)) fact.frame = value.frame
  return fact
}

/**
 * companyfacts JSON → the concepts in `wanted` (`taxonomy:Concept`), checked and capped.
 * @param {unknown} json @param {Set<string>} wanted @param {string} cik ten digits, as asked for
 * @returns {CompanyFacts | null} null when the shape is wrong altogether
 */
export function readCompanyFacts(json, wanted, cik) {
  if (!isRecord(json) || !isRecord(json.facts)) return null
  const answered = cikNumber(json.cik)
  if (answered !== null && padCik(answered) !== cik) return null
  const name = str(json.entityName, 160) ?? `CIK ${cik}`
  /** @type {Record<string, ConceptFacts>} */
  const concepts = {}
  let dropped = 0
  let total = 0
  for (const id of wanted) {
    const [taxonomy, concept] = id.split(':')
    if (!CONCEPT.test(concept ?? '')) continue
    const group = Object.hasOwn(json.facts, taxonomy) ? json.facts[taxonomy] : undefined
    if (!isRecord(group) || !Object.hasOwn(group, concept)) continue
    const entry = group[concept]
    if (!isRecord(entry) || !isRecord(entry.units)) continue
    /** @type {Record<string, Fact[]>} */
    const units = {}
    let unitCount = 0
    for (const unit of Object.keys(entry.units)) {
      if (unitCount >= MAX_UNITS_PER_CONCEPT || !UNIT.test(unit)) continue
      const list = entry.units[unit]
      if (!Array.isArray(list)) continue
      // EDGAR lists facts oldest first: keep the newest when there are too many.
      const slice = list.length > MAX_FACTS_PER_UNIT ? list.slice(list.length - MAX_FACTS_PER_UNIT) : list
      dropped += list.length - slice.length
      /** @type {Fact[]} */
      const facts = []
      for (const raw of slice) {
        if (total >= MAX_FACTS) {
          dropped++
          continue
        }
        const fact = readFact(raw)
        if (fact) {
          facts.push(fact)
          total++
        } else dropped++
      }
      if (facts.length) {
        units[unit] = facts
        unitCount++
      }
    }
    if (unitCount) concepts[id] = { label: str(entry.label, 200), units }
  }
  return { cik, name, concepts, dropped }
}

/**
 * `?q=` for search: a ticker, company name or CIK, 1–60 characters of letters, digits, spaces
 * and . , & ' - /.
 * @param {URLSearchParams} params @returns {{ ok: true, q: string } | { ok: false, message: string }}
 */
export function checkSearchQuery(params) {
  const q = (params.get('q') ?? '').trim().replace(/\s+/g, ' ')
  if (!q) return { ok: false, message: 'Type a ticker or a company name.' }
  if (q.length > 60) return { ok: false, message: 'The search can be at most 60 characters.' }
  if (!/^[\p{L}\p{N} .,&'\-/]+$/u.test(q)) return { ok: false, message: 'Use letters, digits, spaces and . , & \' - / only.' }
  return { ok: true, q }
}

/** `?cik=`: 1–10 digits, not zero. @param {URLSearchParams} params @returns {{ ok: true, cik: string } | { ok: false, message: string }} */
export function checkCik(params) {
  const raw = (params.get('cik') ?? '').trim()
  const n = /^\d{1,10}$/.test(raw) ? Number(raw) : null
  if (n === null || n <= 0) return { ok: false, message: 'cik must be 1 to 10 digits.' }
  return { ok: true, cik: padCik(n) }
}
