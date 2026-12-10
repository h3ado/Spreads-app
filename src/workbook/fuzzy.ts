/**
 * Fuzzy matching for the command palette. Pure.
 *
 * Every query character must appear in order. Matches score higher at the
 * start of the text or of a word, for consecutive runs, and for shorter
 * texts; an exact substring beats any scattered match.
 */

export function fuzzyScore(query: string, text: string): number | null {
  const q = query.trim().toLowerCase()
  if (!q) return 0
  const t = text.toLowerCase()
  const at = t.indexOf(q)
  if (at >= 0) return 1000 - at * 2 - t.length * 0.1 + (at === 0 || /[\s>/(-]/.test(t[at - 1]) ? 200 : 0)
  // Every word of the query as a substring, in any order.
  const words = q.split(/\s+/).filter(Boolean)
  if (words.length > 1 && words.every((word) => t.includes(word))) return 600 - t.length * 0.1
  let score = 0
  let ti = 0
  let run = 0
  for (const ch of q) {
    if (ch === ' ') continue
    const found = t.indexOf(ch, ti)
    if (found < 0) return null
    const wordStart = found === 0 || /[\s>/(._-]/.test(t[found - 1])
    run = found === ti ? run + 1 : 0
    score += 10 + (wordStart ? 15 : 0) + run * 5 - Math.min(10, found - ti)
    ti = found + 1
  }
  return score - t.length * 0.1
}

/** Items sorted by score for a query; items that do not match are left out. */
export function fuzzyFilter<T>(items: T[], query: string, textOf: (item: T) => string, limit = 200): T[] {
  if (!query.trim()) return items.slice(0, limit)
  const scored: Array<{ item: T; score: number; index: number }> = []
  items.forEach((item, index) => {
    const score = fuzzyScore(query, textOf(item))
    if (score !== null) scored.push({ item, score, index })
  })
  return scored.sort((a, b) => b.score - a.score || a.index - b.index).slice(0, limit).map((entry) => entry.item)
}
