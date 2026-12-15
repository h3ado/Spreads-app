/**
 * Learn categories from examples: the user types a category for a few rows, and rules are
 * proposed for review (never added on their own). Like clean-by-example
 * (src/query/by-example), it searches small programs that reproduce the examples and keeps
 * the cheapest consistent one, here a "contains" rule on a merchant phrase:
 *
 * - each example's description is cut into merchant tokens (words of letters, without card
 *   and payment noise such as POS, CARD, VISA, DD, and without numbers or dates);
 * - candidates are its leading phrases (1–3 tokens, "TESCO STORES") and single tokens;
 * - a candidate is consistent when every labelled row it matches has the same category;
 * - per category, a greedy cover picks the candidate covering most of its examples, then the
 *   one matching fewest other rows of the sample (more specific), then the shorter one.
 *
 * Examples the current rules already categorise correctly are not learnt again. Pure.
 */
import { type CategoryRule, categoriseValue, orderedRules } from '../../query/bank-steps'

export interface LabelledRow {
  description: string
  amount: number | null
  category: string
}

export interface RuleProposal {
  rule: CategoryRule
  /** Indexes (into the examples) the rule reproduces. */
  covers: number[]
  /** Rows of the sample it matches (a measure of reach). */
  matches: number
  /** Sample rows it matches that the current rules give another category. */
  changes: number
}

const NOISE = new Set([
  'pos', 'card', 'cards', 'payment', 'purchase', 'debit', 'credit', 'visa', 'mastercard', 'mc', 'contactless', 'dd', 'so', 'bgc', 'fpi', 'fpo', 'bp', 'tfr', 'transfer', 'ref', 'online',
  'gbp', 'usd', 'eur', 'ltd', 'limited', 'inc', 'llc', 'plc', 'co', 'the', 'and', 'www', 'com', 'uk', 'us', 'ach', 'web', 'id', 'ppd', 'ccd', 'des', 'indn', 'trn', 'txn', 'ending', 'in', 'on', 'at', 'to', 'from', 'for', 'of',
  'jan', 'feb', 'mar', 'apr', 'may', 'jun', 'jul', 'aug', 'sep', 'oct', 'nov', 'dec', 'checkcard', 'recurring', 'direct', 'deposit', 'withdrawal', 'standing', 'order', 'apple', 'pay', 'google',
])

/** Merchant tokens of a description, in order, lower case. */
export function merchantTokens(text: string): string[] {
  return text
    .toLowerCase()
    .split(/[^a-z0-9&']+/)
    .map((t) => t.replace(/^'+|'+$/g, ''))
    .filter((t) => t.length >= 3 && /[a-z]/.test(t) && !/\d{3,}/.test(t) && !NOISE.has(t))
}

/** Leading phrases (1–3 tokens; `leading`) and single tokens, as they read in the text (lower case). */
function candidates(text: string): Array<{ pattern: string; leading: boolean }> {
  const tokens = merchantTokens(text)
  const lower = text.toLowerCase().replace(/\s+/g, ' ')
  const out = new Map<string, boolean>()
  for (let k = 1; k <= Math.min(3, tokens.length); k++) {
    const phrase = tokens.slice(0, k).join(' ')
    if (lower.includes(phrase)) out.set(phrase, true)
  }
  for (const t of tokens) if (!out.has(t)) out.set(t, false)
  return [...out].map(([pattern, leading]) => ({ pattern, leading }))
}

const normal = (text: string) => text.toLowerCase().replace(/\s+/g, ' ')

export function proposeRules(examples: readonly LabelledRow[], sample: ReadonlyArray<{ description: string; amount: number | null }>, existing: readonly CategoryRule[] = []): RuleProposal[] {
  const current = orderedRules(existing)
  const labelled = examples
    .map((e, index) => ({ ...e, index, category: e.category.trim(), text: normal(e.description) }))
    .filter((e) => e.category && e.description.trim())
  const todo = labelled.filter((e) => categoriseValue(current, e.description, e.amount) !== e.category)
  const sampleText = sample.map((s) => normal(s.description))
  const sampleNow = sample.map((s) => categoriseValue(current, s.description, s.amount))
  const proposals: RuleProposal[] = []
  const categories = [...new Set(todo.map((e) => e.category))]
  for (const category of categories) {
    let left = todo.filter((e) => e.category === category)
    const tried = new Map<string, { covers: number[]; matches: number; changes: number } | null>()
    const score = (pattern: string) => {
      if (tried.has(pattern)) return tried.get(pattern)!
      // Consistent: every labelled row it matches (fixed or not) has this category.
      const hits = labelled.filter((e) => e.text.includes(pattern))
      const ok = hits.length > 0 && hits.every((e) => e.category === category)
      let result: { covers: number[]; matches: number; changes: number } | null = null
      if (ok) {
        let matches = 0
        let changes = 0
        sampleText.forEach((t, i) => {
          if (!t.includes(pattern)) return
          matches++
          if (sampleNow[i] !== null && sampleNow[i] !== category) changes++
        })
        result = { covers: hits.filter((e) => todo.includes(e)).map((e) => e.index), matches, changes }
      }
      tried.set(pattern, result)
      return result
    }
    while (left.length) {
      let best: { pattern: string; leading: boolean; covers: number[]; matches: number; changes: number } | null = null
      for (const e of left) {
        for (const { pattern, leading } of candidates(e.description)) {
          const s = score(pattern)
          if (!s) continue
          const covers = s.covers.filter((i) => left.some((l) => l.index === i))
          if (!covers.length) continue
          // More examples, fewer changes to other categories, the merchant's leading words, a narrower reach, shorter.
          const better = !best
            || covers.length > best.covers.length
            || (covers.length === best.covers.length && (s.changes < best.changes
              || (s.changes === best.changes && ((leading && !best.leading)
                || (leading === best.leading && (s.matches < best.matches
                  || (s.matches === best.matches && pattern.length < best.pattern.length)))))))
          if (better) best = { pattern, leading, covers, matches: s.matches, changes: s.changes }
        }
      }
      if (!best) break // the remaining examples have no consistent merchant phrase
      const pattern = best.pattern
      proposals.push({ rule: { match: 'contains', pattern: pattern.toUpperCase(), category, priority: 10 }, covers: best.covers, matches: best.matches, changes: best.changes })
      left = left.filter((e) => !best!.covers.includes(e.index))
    }
  }
  return proposals
}

/** Examples for which no consistent rule was found (two categories share every merchant word). */
export function unlearnable(examples: readonly LabelledRow[], proposals: readonly RuleProposal[], existing: readonly CategoryRule[] = []): number[] {
  const covered = new Set(proposals.flatMap((p) => p.covers))
  const current = orderedRules(existing)
  return examples
    .map((e, i) => ({ e, i }))
    .filter(({ e }) => e.category.trim() && e.description.trim() && categoriseValue(current, e.description, e.amount) !== e.category.trim())
    .filter(({ i }) => !covered.has(i))
    .map(({ i }) => i)
}
