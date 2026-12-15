/**
 * Import presets: how the CSV exports of common banks and of QuickBooks Online and Xero are
 * laid out, and how a file's layout is recognised. A preset names the header signature it is
 * known by, which column plays each role (date, description, amount or money in/out,
 * balance, reference, transaction id…), its usual date order and sign convention.
 *
 * Header signatures were written from public descriptions of these exports, not checked
 * against real files: `verified: false` marks the ones that are least certain. Detection
 * never depends on a preset alone: any file with recognisable date and amount headers works
 * through the generic preset, and the user can override every choice. Pure.
 */
import { headerNames } from '../../data/db/range-table'
import type { DateOrder } from './dates'

export type PresetId =
  | 'generic' | 'chase-checking' | 'chase-card' | 'boa-checking' | 'boa-card' | 'wells-fargo'
  | 'barclays' | 'hsbc-uk' | 'lloyds' | 'monzo' | 'starling' | 'revolut' | 'wise'
  | 'qbo-transaction-detail' | 'qbo-general-ledger' | 'xero-account-transactions' | 'xero-general-ledger' | 'ofx'

export type Role = 'date' | 'description' | 'amount' | 'moneyIn' | 'moneyOut' | 'balance' | 'reference' | 'fitid' | 'memo' | 'type' | 'account' | 'currency'

export const ROLES: Role[] = ['date', 'description', 'amount', 'moneyIn', 'moneyOut', 'balance', 'reference', 'fitid', 'memo', 'type', 'account', 'currency']

/** The column names the query gives each role. */
export const ROLE_COLUMN: Record<Role, string> = {
  date: 'Date', description: 'Description', amount: 'Amount', moneyIn: 'Money In', moneyOut: 'Money Out', balance: 'Balance',
  reference: 'Reference', fitid: 'FITID', memo: 'Memo', type: 'Type', account: 'Account', currency: 'Currency',
}

export const ROLE_LABELS: Record<Role, string> = {
  date: 'Date', description: 'Description', amount: 'Amount (signed)', moneyIn: 'Money in (credit)', moneyOut: 'Money out (debit)', balance: 'Balance',
  reference: 'Reference / check no.', fitid: 'Transaction id', memo: 'Memo / notes', type: 'Type', account: 'Account', currency: 'Currency',
}

export interface Preset {
  id: PresetId
  label: string
  kind: 'bank' | 'ledger' | 'ofx'
  /** False: the layout was written from memory and not checked against a real export. */
  verified: boolean
  /** Normalised headers that identify the layout (most must be present). */
  signature?: string[]
  /** Files with no header row: the columns' roles, and a test of the first row. */
  headerless?: { roles: Array<Role | null>; test(row: readonly string[]): boolean }
  /** Header candidates per role, normalised, best first. Roles not listed fall back to the generic synonyms. */
  map: Partial<Record<Role, string[]>>
  dateOrder: DateOrder
  /** Amounts are positive for money out: flip the sign. */
  flip?: boolean
  note?: string
}

/** Lower case, without "(GBP)"-style suffixes, punctuation reduced to spaces. */
export function normaliseHeader(text: unknown): string {
  return String(text ?? '')
    .replace(/^﻿/, '')
    .toLowerCase()
    .replace(/\([^)]*\)/g, ' ')
    .replace(/[^a-z0-9#/&]+/g, ' ')
    .replace(/\s+/g, ' ')
    .trim()
}

/** Generic header synonyms per role, best first. */
export const SYNONYMS: Record<Role, string[]> = {
  date: ['date', 'transaction date', 'trans date', 'txn date', 'posting date', 'posted date', 'post date', 'date posted', 'booking date', 'value date', 'started date', 'completed date', 'created on'],
  description: ['description', 'transaction description', 'payee', 'name', 'narrative', 'details', 'memo/description', 'counter party', 'counterparty', 'merchant', 'particulars', 'transaction details', 'merchant name'],
  amount: ['amount', 'transaction amount', 'value', 'net amount', 'amt'],
  moneyIn: ['credit', 'credit amount', 'credits', 'money in', 'paid in', 'deposit', 'deposits', 'in', 'receipts', 'received'],
  moneyOut: ['debit', 'debit amount', 'debits', 'money out', 'paid out', 'withdrawal', 'withdrawals', 'out', 'payments', 'spent'],
  balance: ['balance', 'running balance', 'running bal', 'closing balance', 'available balance', 'account balance'],
  reference: ['reference', 'ref', 'reference number', 'payment reference', 'check number', 'check or slip #', 'cheque number', 'check #', 'num', 'check no'],
  fitid: ['fitid', 'transaction id', 'transferwise id', 'id', 'transaction reference'],
  memo: ['memo', 'notes', 'note', 'notes and #tags', 'additional details'],
  type: ['type', 'transaction type', 'trntype'],
  account: ['account', 'account number', 'account name'],
  currency: ['currency', 'ccy'],
}

const mdyDate = (s: string | undefined) => /^\d{1,2}\/\d{1,2}\/\d{4}$/.test((s ?? '').trim())
const dmyDate = (s: string | undefined) => /^\d{1,2}[/.-]\d{1,2}[/.-]\d{2,4}$/.test((s ?? '').trim())
const numberLike = (s: string | undefined) => /^[-+(]?[$£€]?\s*[\d,]*\.?\d+\)?$/.test((s ?? '').trim())

export const PRESETS: Preset[] = [
  {
    id: 'chase-checking', label: 'Chase (checking / savings)', kind: 'bank', verified: true, dateOrder: 'mdy',
    signature: ['details', 'posting date', 'description', 'amount', 'type', 'balance', 'check or slip #'],
    map: { date: ['posting date'], description: ['description'], amount: ['amount'], balance: ['balance'], reference: ['check or slip #'], type: ['type'] },
  },
  {
    id: 'chase-card', label: 'Chase (credit card)', kind: 'bank', verified: true, dateOrder: 'mdy',
    signature: ['transaction date', 'post date', 'description', 'category', 'type', 'amount', 'memo'],
    map: { date: ['transaction date'], description: ['description'], amount: ['amount'], type: ['type'], memo: ['memo'] },
    note: 'Purchases are negative in Chase card exports.',
  },
  {
    id: 'boa-checking', label: 'Bank of America (checking)', kind: 'bank', verified: false, dateOrder: 'mdy',
    signature: ['date', 'description', 'amount', 'running bal'],
    map: { date: ['date'], description: ['description'], amount: ['amount'], balance: ['running bal'] },
    note: 'The summary lines above the transactions are skipped.',
  },
  {
    id: 'boa-card', label: 'Bank of America (credit card)', kind: 'bank', verified: false, dateOrder: 'mdy',
    signature: ['posted date', 'reference number', 'payee', 'address', 'amount'],
    map: { date: ['posted date'], description: ['payee'], amount: ['amount'], reference: ['reference number'] },
  },
  {
    id: 'wells-fargo', label: 'Wells Fargo (no header row)', kind: 'bank', verified: false, dateOrder: 'mdy',
    headerless: { roles: ['date', 'amount', null, 'reference', 'description'], test: (row) => row.length >= 5 && mdyDate(row[0]) && numberLike(row[1]) && row[2].trim() === '*' },
    map: {},
  },
  {
    id: 'barclays', label: 'Barclays (UK)', kind: 'bank', verified: false, dateOrder: 'dmy',
    signature: ['number', 'date', 'account', 'amount', 'subcategory', 'memo'],
    map: { date: ['date'], description: ['memo'], amount: ['amount'], type: ['subcategory'], account: ['account'] },
    note: 'Barclays puts the payee in "Memo".',
  },
  {
    id: 'hsbc-uk', label: 'HSBC UK (no header row)', kind: 'bank', verified: false, dateOrder: 'dmy',
    headerless: { roles: ['date', 'description', 'amount'], test: (row) => row.length >= 3 && row.length <= 4 && dmyDate(row[0]) && numberLike(row[2]) && !numberLike(row[1]) },
    map: {},
  },
  {
    id: 'lloyds', label: 'Lloyds Bank', kind: 'bank', verified: true, dateOrder: 'dmy',
    signature: ['transaction date', 'transaction type', 'sort code', 'account number', 'transaction description', 'debit amount', 'credit amount', 'balance'],
    map: { date: ['transaction date'], description: ['transaction description'], moneyIn: ['credit amount'], moneyOut: ['debit amount'], balance: ['balance'], type: ['transaction type'], account: ['account number'] },
  },
  {
    id: 'monzo', label: 'Monzo', kind: 'bank', verified: true, dateOrder: 'dmy',
    signature: ['transaction id', 'date', 'time', 'type', 'name', 'emoji', 'category', 'amount', 'currency', 'local amount', 'local currency', 'notes and #tags'],
    map: { date: ['date'], description: ['name'], amount: ['amount'], fitid: ['transaction id'], memo: ['notes and #tags', 'description'], type: ['type'], currency: ['currency'] },
  },
  {
    id: 'starling', label: 'Starling Bank', kind: 'bank', verified: true, dateOrder: 'dmy',
    signature: ['date', 'counter party', 'reference', 'type', 'amount', 'balance', 'spending category'],
    map: { date: ['date'], description: ['counter party'], amount: ['amount'], balance: ['balance'], reference: ['reference'], type: ['type'], memo: ['notes'] },
  },
  {
    id: 'revolut', label: 'Revolut', kind: 'bank', verified: true, dateOrder: 'ymd',
    signature: ['type', 'product', 'started date', 'completed date', 'description', 'amount', 'fee', 'currency', 'state', 'balance'],
    map: { date: ['started date'], description: ['description'], amount: ['amount'], balance: ['balance'], type: ['type'], currency: ['currency'] },
    note: 'Fees are in their own column and are not included in Amount.',
  },
  {
    id: 'wise', label: 'Wise', kind: 'bank', verified: false, dateOrder: 'dmy',
    signature: ['transferwise id', 'date', 'amount', 'currency', 'description', 'payment reference', 'running balance', 'exchange from', 'exchange to'],
    map: { date: ['date'], description: ['description', 'merchant'], amount: ['amount'], balance: ['running balance'], reference: ['payment reference'], fitid: ['transferwise id'], currency: ['currency'] },
  },
  {
    id: 'qbo-transaction-detail', label: 'QuickBooks Online: Transaction Detail', kind: 'ledger', verified: false, dateOrder: 'mdy',
    signature: ['date', 'transaction type', 'num', 'name', 'memo/description', 'account', 'split', 'amount', 'balance'],
    map: { date: ['date'], description: ['memo/description', 'name'], amount: ['amount'], balance: ['balance'], reference: ['num'], type: ['transaction type'], account: ['account'] },
    note: 'Report title lines, account headings and "Total for" lines are left out (rows without a date).',
  },
  {
    id: 'qbo-general-ledger', label: 'QuickBooks Online: General Ledger', kind: 'ledger', verified: false, dateOrder: 'mdy',
    signature: ['date', 'transaction type', 'num', 'name', 'memo/description', 'split', 'amount', 'balance'],
    map: { date: ['date'], description: ['memo/description', 'name'], amount: ['amount'], balance: ['balance'], reference: ['num'], type: ['transaction type'] },
    note: 'Account headings and "Total for" lines are left out (rows without a date).',
  },
  {
    id: 'xero-account-transactions', label: 'Xero: Account Transactions', kind: 'ledger', verified: false, dateOrder: 'dmy',
    signature: ['date', 'source', 'description', 'reference', 'debit', 'credit', 'running balance'],
    map: { date: ['date'], description: ['description', 'contact'], moneyIn: ['debit'], moneyOut: ['credit'], balance: ['running balance'], reference: ['reference'], type: ['source'] },
    note: 'For a bank account in the ledger a debit is money in.',
  },
  {
    id: 'xero-general-ledger', label: 'Xero: General Ledger', kind: 'ledger', verified: false, dateOrder: 'dmy',
    signature: ['date', 'source', 'contact', 'description', 'reference', 'debit', 'credit', 'running balance'],
    map: { date: ['date'], description: ['description', 'contact'], moneyIn: ['debit'], moneyOut: ['credit'], reference: ['reference'], type: ['source'], account: ['account'] },
    note: 'Account headings and "Total" lines are left out (rows without a date). A debit is shown as positive.',
  },
  {
    id: 'generic', label: 'Generic bank CSV', kind: 'bank', verified: true, dateOrder: 'dmy',
    map: {},
  },
  {
    id: 'ofx', label: 'OFX / QFX statement', kind: 'ofx', verified: true, dateOrder: 'ymd',
    map: { date: ['date'], description: ['description'], amount: ['amount'], memo: ['memo'], fitid: ['fitid'], type: ['type'], reference: ['reference'], account: ['account'] },
  },
]

export const presetById = (id: PresetId): Preset => PRESETS.find((p) => p.id === id) ?? PRESETS.find((p) => p.id === 'generic')!

// ------------------------------------------------------------------ detection

export interface LayoutDetection {
  preset: PresetId
  /** Row index of the header (-1: the file has none; names were made up). */
  headerRow: number
  /** Column names as the data table will have them. */
  headers: string[]
  /** Data rows (after the header; preamble lines dropped). */
  rows: string[][]
  /** Column index per role. */
  columns: Partial<Record<Role, number>>
  /** Signature matches per preset (best first), for the dialog. */
  scores: Array<{ preset: PresetId; score: number }>
  /** Lines above the header that were skipped. */
  skipped: number
  problems: string[]
}

const HEADER_SCAN = 40

function synonymHits(row: readonly string[]): number {
  const all = new Set(Object.values(SYNONYMS).flat())
  return row.filter((cell) => all.has(normaliseHeader(cell))).length
}

/** Index of the header row: the first of the rows with the most known column names (≥ 2), else -1. */
export function findHeaderRow(rows: readonly string[][]): number {
  let best = -1
  let bestHits = 1
  for (let r = 0; r < Math.min(HEADER_SCAN, rows.length); r++) {
    const hits = synonymHits(rows[r])
    if (hits > bestHits) {
      best = r
      bestHits = hits
    }
  }
  return best
}

/** Column names as the data table makes them (src/data/db/range-table.ts): trimmed, blanks named column_N, repeats numbered. */
export function uniqueHeaders(header: readonly string[]): string[] {
  return headerNames(header)
}

/** Signature score of a preset against normalised headers: matched / signature size. */
function signatureScore(preset: Preset, headers: readonly string[]): number {
  if (!preset.signature) return 0
  const have = new Set(headers)
  return preset.signature.filter((h) => have.has(h)).length / preset.signature.length
}

/** Column per role: the preset's candidates first, then the generic synonyms; each column used once. */
export function mapRoles(preset: Preset, headers: readonly string[]): Partial<Record<Role, number>> {
  const norm = headers.map(normaliseHeader)
  const used = new Set<number>()
  const out: Partial<Record<Role, number>> = {}
  const take = (role: Role, candidates: readonly string[]) => {
    if (out[role] !== undefined) return
    for (const candidate of candidates) {
      const at = norm.findIndex((h, i) => h === candidate && !used.has(i))
      if (at >= 0) {
        out[role] = at
        used.add(at)
        return
      }
    }
  }
  for (const role of ROLES) if (preset.map[role]) take(role, preset.map[role]!)
  // The generic synonyms fill the rest, but never a second amount reading.
  for (const role of ROLES) {
    if (role === 'amount' && (out.moneyIn !== undefined || out.moneyOut !== undefined)) continue
    if ((role === 'moneyIn' || role === 'moneyOut') && out.amount !== undefined) continue
    take(role, SYNONYMS[role])
  }
  return out
}

/** Which preset a file's rows look like, where its header is and which column is what. */
export function detectLayout(rows: readonly string[][], forced?: PresetId): LayoutDetection {
  const problems: string[] = []
  const nonEmpty = rows.filter((r) => r.some((c) => c.trim()))
  // Files without a header row (Wells Fargo, HSBC) are known by the shape of their first row.
  const headerlessPreset = (id?: PresetId) => PRESETS.find((p) => p.headerless && (id ? p.id === id : p.headerless.test(nonEmpty[0] ?? [])))
  const headerRow = findHeaderRow(rows)
  const asHeaderless = forced ? headerlessPreset(forced) : headerRow < 0 ? headerlessPreset() : undefined
  if (asHeaderless) {
    const width = Math.max(asHeaderless.headerless!.roles.length, ...nonEmpty.slice(0, 50).map((r) => r.length))
    const headers = uniqueHeaders(Array.from({ length: width }, (_, i) => {
      const role = asHeaderless.headerless!.roles[i]
      return role ? ROLE_COLUMN[role] : ''
    }))
    const columns: Partial<Record<Role, number>> = {}
    asHeaderless.headerless!.roles.forEach((role, i) => {
      if (role) columns[role] = i
    })
    return { preset: asHeaderless.id, headerRow: -1, headers, rows: nonEmpty.map((r) => [...r]), columns, scores: [{ preset: asHeaderless.id, score: 1 }], skipped: 0, problems }
  }
  if (headerRow < 0) {
    problems.push('No header row with recognisable column names (such as Date and Amount) was found. Choose the columns below.')
    const width = Math.max(0, ...nonEmpty.slice(0, 50).map((r) => r.length))
    const headers = uniqueHeaders(Array.from({ length: width }, () => ''))
    return { preset: forced ?? 'generic', headerRow: -1, headers, rows: nonEmpty.map((r) => [...r]), columns: {}, scores: [], skipped: 0, problems }
  }
  const rawHeader = rows[headerRow]
  const headers = uniqueHeaders(rawHeader)
  const norm = rawHeader.map(normaliseHeader)
  const scores = PRESETS.filter((p) => p.signature).map((p) => ({ preset: p.id, score: signatureScore(p, norm) })).sort((a, b) => b.score - a.score || (presetById(b.preset).signature!.length - presetById(a.preset).signature!.length))
  let preset: PresetId = forced ?? 'generic'
  // Most of a signature, and at least 4 of its headers (Date, Description, Amount alone fit any bank).
  const strong = scores.find((s) => s.score >= 0.75 && s.score * presetById(s.preset).signature!.length >= 4)
  if (!forced && strong) preset = strong.preset
  const columns = mapRoles(presetById(preset), headers)
  const width = headers.length
  const data = rows.slice(headerRow + 1).filter((r) => r.some((c) => c.trim())).map((r) => Array.from({ length: width }, (_, i) => r[i] ?? ''))
  if (columns.date === undefined) problems.push('No date column was recognised. Choose it below.')
  if (columns.amount === undefined && columns.moneyIn === undefined && columns.moneyOut === undefined) problems.push('No amount column (or money in / money out columns) was recognised. Choose it below.')
  return { preset, headerRow, headers, rows: data, columns, scores, skipped: headerRow, problems }
}
