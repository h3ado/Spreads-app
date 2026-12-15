/**
 * Bank reconciliation: pair each bank transaction with at most one ledger entry.
 *
 * A pair is a candidate when the amounts agree (to half a cent, the ledger's sign turned
 * round when its convention is the opposite) and the dates are at most `windowDays` apart.
 * Its score: 1000, minus 100 per day apart, plus up to 300 for description similarity
 * (shared merchant words, Jaccard) when that is on, plus 500 when a reference of 4+
 * characters on one side appears in the other's text. Manual matches are placed first;
 * manual "not a match" pairs are never candidates. Then one-to-one greedy: candidates by
 * score (ties by bank row, then ledger row), each taken when both sides are still free. A
 * pair is flagged `ambiguous` when another candidate for one of its sides had the same score.
 *
 * Items are keyed so manual decisions survive a re-run: the transaction id when there is
 * one, else date|cents|description, numbered when the same key repeats. Pure.
 */
import { merchantTokens } from './learn'

export interface ReconItem {
  /** Stable key (see `itemKeys`). */
  key: string
  /** Row in its table (0-based, data rows), for links back. */
  row: number
  /** Days since 1970-01-01. */
  day: number
  amount: number
  text: string
  reference?: string
}

export interface ReconOptions {
  windowDays: number
  useText: boolean
  /** 1: the ledger's amounts have the bank's sign; -1: the opposite. */
  ledgerSign: 1 | -1
}

export const DEFAULT_RECON_OPTIONS: ReconOptions = { windowDays: 3, useText: true, ledgerSign: 1 }

export interface ReconDecisions {
  /** Pairs the user matched by hand: [bank key, ledger key]. */
  matched: Array<[string, string]>
  /** Pairs the user said are not a match. */
  separated: Array<[string, string]>
}

export interface ReconMatch {
  bank: ReconItem
  ledger: ReconItem
  score: number
  days: number
  similarity: number
  manual: boolean
  ambiguous: boolean
}

export interface ReconResult {
  matches: ReconMatch[]
  unmatchedBank: ReconItem[]
  unmatchedLedger: ReconItem[]
  summary: {
    bankTotal: number
    /** In the bank's sign. */
    ledgerTotal: number
    difference: number
    unmatchedBankTotal: number
    unmatchedLedgerTotal: number
    /** What the unmatched items explain: unmatched bank − unmatched ledger. */
    explained: number
    /** difference − explained (0 when every difference is an unmatched item). */
    unexplained: number
  }
  /** Manual matches that could not be applied (an item is gone or already matched). */
  staleDecisions: number
}

const cents = (n: number) => Math.round(n * 100)
const round2 = (n: number) => Math.round(n * 100) / 100

/** Keys for items: their id when given, else date|cents|words, numbered on repeats. */
export function itemKeys(items: ReadonlyArray<{ day: number; amount: number; text: string; id?: string }>): string[] {
  const seen = new Map<string, number>()
  return items.map((item) => {
    const base = item.id?.trim() ? `id:${item.id.trim()}` : `${item.day}|${cents(item.amount)}|${merchantTokens(item.text).join(' ').slice(0, 60)}`
    const n = (seen.get(base) ?? 0) + 1
    seen.set(base, n)
    return n === 1 ? base : `${base}#${n}`
  })
}

export function textSimilarity(a: string, b: string): number {
  const x = new Set(merchantTokens(a))
  const y = new Set(merchantTokens(b))
  if (!x.size || !y.size) return 0
  let both = 0
  for (const t of x) if (y.has(t)) both++
  return both / (x.size + y.size - both)
}

function referenceHit(a: ReconItem, b: ReconItem): boolean {
  const hit = (ref: string | undefined, other: ReconItem) => {
    const r = ref?.trim().toLowerCase()
    return !!r && r.length >= 4 && (`${other.text} ${other.reference ?? ''}`).toLowerCase().includes(r)
  }
  return hit(a.reference, b) || hit(b.reference, a)
}

export function reconcile(bank: readonly ReconItem[], ledger: readonly ReconItem[], options: ReconOptions = DEFAULT_RECON_OPTIONS, decisions: ReconDecisions = { matched: [], separated: [] }): ReconResult {
  const window = Math.max(0, Math.floor(options.windowDays))
  const bankByKey = new Map(bank.map((b) => [b.key, b]))
  const ledgerByKey = new Map(ledger.map((l) => [l.key, l]))
  const usedBank = new Set<string>()
  const usedLedger = new Set<string>()
  const matches: ReconMatch[] = []
  let staleDecisions = 0
  const pairScore = (b: ReconItem, l: ReconItem) => {
    const days = Math.abs(b.day - l.day)
    const similarity = options.useText ? textSimilarity(b.text, l.text) : 0
    return { days, similarity, score: 1000 - 100 * days + Math.round(300 * similarity) + (referenceHit(b, l) ? 500 : 0) }
  }

  for (const [bk, lk] of decisions.matched) {
    const b = bankByKey.get(bk)
    const l = ledgerByKey.get(lk)
    if (!b || !l || usedBank.has(bk) || usedLedger.has(lk)) {
      staleDecisions++
      continue
    }
    usedBank.add(bk)
    usedLedger.add(lk)
    matches.push({ bank: b, ledger: l, ...pairScore(b, l), manual: true, ambiguous: false })
  }

  const separated = new Set(decisions.separated.map(([b, l]) => `${b}\u0000${l}`))
  const byCents = new Map<number, ReconItem[]>()
  for (const l of ledger) {
    if (usedLedger.has(l.key)) continue
    const c = cents(l.amount * options.ledgerSign)
    const list = byCents.get(c)
    if (list) list.push(l)
    else byCents.set(c, [l])
  }
  type Candidate = { b: ReconItem; l: ReconItem; score: number; days: number; similarity: number }
  const candidates: Candidate[] = []
  for (const b of bank) {
    if (usedBank.has(b.key)) continue
    for (const l of byCents.get(cents(b.amount)) ?? []) {
      if (Math.abs(b.day - l.day) > window || separated.has(`${b.key}\u0000${l.key}`)) continue
      candidates.push({ b, l, ...pairScore(b, l) })
    }
  }
  candidates.sort((x, y) => y.score - x.score || x.b.row - y.b.row || x.l.row - y.l.row)
  const bestFor = new Map<string, number[]>()
  for (const c of candidates) {
    for (const key of [`b:${c.b.key}`, `l:${c.l.key}`]) {
      const list = bestFor.get(key)
      if (list) list.push(c.score)
      else bestFor.set(key, [c.score])
    }
  }
  for (const c of candidates) {
    if (usedBank.has(c.b.key) || usedLedger.has(c.l.key)) continue
    usedBank.add(c.b.key)
    usedLedger.add(c.l.key)
    const ties = (key: string) => (bestFor.get(key) ?? []).filter((s) => s === c.score).length > 1
    matches.push({ bank: c.b, ledger: c.l, score: c.score, days: c.days, similarity: c.similarity, manual: false, ambiguous: ties(`b:${c.b.key}`) || ties(`l:${c.l.key}`) })
  }
  matches.sort((x, y) => x.bank.row - y.bank.row)

  const unmatchedBank = bank.filter((b) => !usedBank.has(b.key))
  const unmatchedLedger = ledger.filter((l) => !usedLedger.has(l.key))
  const sum = (items: readonly ReconItem[], sign = 1) => round2(items.reduce((s, i) => s + i.amount * sign, 0))
  const bankTotal = sum(bank)
  const ledgerTotal = sum(ledger, options.ledgerSign)
  const unmatchedBankTotal = sum(unmatchedBank)
  const unmatchedLedgerTotal = sum(unmatchedLedger, options.ledgerSign)
  const difference = round2(bankTotal - ledgerTotal)
  const explained = round2(unmatchedBankTotal - unmatchedLedgerTotal)
  return {
    matches,
    unmatchedBank,
    unmatchedLedger,
    summary: { bankTotal, ledgerTotal, difference, unmatchedBankTotal, unmatchedLedgerTotal, explained, unexplained: round2(difference - explained) },
    staleDecisions,
  }
}

// ------------------------------------------------------------------ reading a table of transactions

export interface ColumnPick {
  date: number
  amount: number
  text: number | null
  reference: number | null
  /** Optional transaction id (FITID). */
  id: number | null
}

const DATE_HEADS = ['date', 'transaction date', 'posting date', 'posted date', 'value date']
const AMOUNT_HEADS = ['amount', 'value', 'net', 'net amount', 'total']
const TEXT_HEADS = ['description', 'memo', 'memo/description', 'name', 'payee', 'details', 'narrative', 'contact']
const REF_HEADS = ['reference', 'ref', 'num', 'check number', 'cheque number', 'doc', 'document']
const ID_HEADS = ['fitid', 'transaction id', 'id']

/** Columns guessed from headings (null fields when not found). */
export function guessColumns(headers: readonly string[]): Partial<ColumnPick> {
  const norm = headers.map((h) => String(h ?? '').trim().toLowerCase())
  const find = (names: string[]) => {
    for (const name of names) {
      const at = norm.indexOf(name)
      if (at >= 0) return at
    }
    return null
  }
  const out: Partial<ColumnPick> = {}
  const date = find(DATE_HEADS)
  const amount = find(AMOUNT_HEADS)
  if (date !== null) out.date = date
  if (amount !== null) out.amount = amount
  out.text = find(TEXT_HEADS)
  out.reference = find(REF_HEADS)
  out.id = find(ID_HEADS)
  return out
}

/** Spreadsheet serial (1900 system) or ISO text → days since 1970; null when not a date. */
export function dayOf(value: unknown): number | null {
  if (typeof value === 'number' && Number.isFinite(value)) return value > 100000 ? Math.floor(value / 86_400_000) : Math.floor(value) - 25569
  const m = /^(\d{4})-(\d{2})-(\d{2})/.exec(String(value ?? '').trim())
  if (!m) return null
  const t = Date.UTC(Number(m[1]), Number(m[2]) - 1, Number(m[3]))
  return Number.isFinite(t) ? Math.floor(t / 86_400_000) : null
}

const numberOf = (value: unknown): number | null => {
  if (typeof value === 'number' && Number.isFinite(value)) return value
  const text = String(value ?? '').replace(/[,$£€\s]/g, '').replace(/^\((.*)\)$/, '-$1')
  if (!/^[-+]?\d*\.?\d+$/.test(text)) return null
  return Number(text)
}

/**
 * Items from rows of cells (no header). Rows without a date or an amount are left out; their
 * count is returned.
 */
export function itemsFromRows(rows: ReadonlyArray<ReadonlyArray<unknown>>, pick: ColumnPick): { items: ReconItem[]; skipped: number } {
  const raw: Array<{ row: number; day: number; amount: number; text: string; reference?: string; id?: string }> = []
  let skipped = 0
  rows.forEach((r, row) => {
    const day = dayOf(r[pick.date])
    const amount = numberOf(r[pick.amount])
    if (day === null || amount === null) {
      if (r.some((v) => v !== null && v !== undefined && v !== '')) skipped++
      return
    }
    const text = pick.text === null ? '' : String(r[pick.text] ?? '')
    const reference = pick.reference === null ? undefined : String(r[pick.reference] ?? '') || undefined
    const id = pick.id === null ? undefined : String(r[pick.id] ?? '') || undefined
    raw.push({ row, day, amount, text, reference, id })
  })
  const keys = itemKeys(raw)
  return { items: raw.map((item, i) => ({ key: keys[i], row: item.row, day: item.day, amount: item.amount, text: item.text, ...(item.reference ? { reference: item.reference } : {}) })), skipped }
}
