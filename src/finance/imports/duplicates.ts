/**
 * Likely duplicate transactions across imports: the same account, date, amount (to the cent)
 * and description (merchant words, so spacing and card noise do not matter). A group is
 * "likely" when its rows come from two or more imports (overlapping statement downloads),
 * "certain" when they also share a transaction id, and "possible" when they all come from
 * one import (two equal coffees on one day are real; the user decides). Rows of one import
 * with different transaction ids are never grouped. Pure.
 */
import { merchantTokens } from './learn'

export interface TxRow {
  /** Which import (query name). */
  source: string
  account: string
  /** Data row within its import (0-based). */
  row: number
  day: number
  amount: number
  description: string
  fitid?: string
}

export interface DuplicateGroup {
  confidence: 'certain' | 'likely' | 'possible'
  rows: TxRow[]
  /** Copies beyond the first. */
  extra: number
}

export function findDuplicates(rows: readonly TxRow[]): DuplicateGroup[] {
  const groups = new Map<string, TxRow[]>()
  for (const r of rows) {
    const key = [r.account.trim().toLowerCase(), r.day, Math.round(r.amount * 100), merchantTokens(r.description).join(' ') || r.description.trim().toLowerCase()].join('\u0000')
    const list = groups.get(key)
    if (list) list.push(r)
    else groups.set(key, [r])
  }
  const out: DuplicateGroup[] = []
  for (const list of groups.values()) {
    if (list.length < 2) continue
    const sources = new Set(list.map((r) => r.source))
    const ids = list.map((r) => r.fitid?.trim()).filter((x): x is string => !!x)
    // One import, different transaction ids: distinct transactions.
    if (sources.size === 1 && ids.length === list.length && new Set(ids).size === ids.length) continue
    const sharedId = ids.length >= 2 && new Set(ids).size < ids.length
    const confidence: DuplicateGroup['confidence'] = sources.size > 1 ? (sharedId ? 'certain' : 'likely') : sharedId ? 'certain' : 'possible'
    out.push({ confidence, rows: list, extra: list.length - 1 })
  }
  const rank = { certain: 0, likely: 1, possible: 2 }
  return out.sort((a, b) => rank[a.confidence] - rank[b.confidence] || a.rows[0].day - b.rows[0].day || a.rows[0].row - b.rows[0].row)
}
