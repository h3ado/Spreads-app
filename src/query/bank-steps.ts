/**
 * The two bank-import steps (src/finance/imports): Parse Amount (`amount`) and Categorise
 * (`categorise`), as DuckDB SQL for compile.ts and as JavaScript mirrors that follow the
 * same rules exactly (tests/finance/imports.test.ts runs both on DuckDB and compares), so a
 * preview or a "learn from examples" proposal shows what the query will load.
 *
 * Amounts: text such as "$1,234.56", "(12.00)", "12.00-", "12.00 DR", "GBP 3.50",
 * "1.234,56" (with decimal ","), "1 234,56", "1'234.56". Whitespace (incl. no-break spaces)
 * and apostrophes are dropped, a trailing CR/DR is read as the sign (DR = money out), a
 * three-letter currency code at either end and the signs $ € £ ¥ ₹ are dropped. What is left
 * must be digits with separators, an optional sign (leading or trailing) or parentheses.
 * Anything else is null. With money-in / money-out columns the amount is |in| − |out|.
 *
 * Categorise rules: contains / starts with / equals (case-insensitive, trimmed) or a regular
 * expression from a safe subset (no nested quantifiers, so no catastrophic backtracking in the
 * browser; translated so JavaScript and RE2 read it the same), an optional amount range, a
 * category and a priority (lower first; equal priorities keep their order). Pure.
 */
import { join, type Sql, sql } from '../data/db/sql'

// ------------------------------------------------------------------ amounts

export type DecimalMark = '.' | ','

/** Characters dropped before reading an amount (whitespace as both engines spell it, apostrophes). */
const DROP_JS = /[\t\n\v\f\r \u00A0\u2007\u202F']/g
const DROP_RE2 = "[\\t\\n\\x{000B}\\f\\r \\x{00A0}\\x{2007}\\x{202F}']"
const SIGNS_JS = /[$€£¥₹]/g
const SIGNS_RE2 = '[$€£¥₹]'
const CODE_END = '(CR|DR)$'
const CODES = '^[A-Z]{3}|[A-Z]{3}$'
const SHAPE = '[+-]?[0-9.,]*[0-9][0-9.,]*-?|[(][+-]?[0-9.,]*[0-9][0-9.,]*[)]'
const NUMBER = '[0-9]*[.]?[0-9]+|[0-9]+[.]'

/** One amount read from text, or null. The same rules as `amountSql`. */
export function parseAmountText(text: string | null | undefined, decimal: DecimalMark): number | null {
  if (text === null || text === undefined) return null
  const s1 = String(text).toUpperCase().replace(DROP_JS, '')
  const dr = /DR$/.test(s1)
  const s2 = s1.replace(new RegExp(CODE_END), '')
  const s3 = s2.replace(new RegExp(CODES, 'g'), '')
  const s4 = s3.replace(SIGNS_JS, '')
  if (!new RegExp(`^(?:${SHAPE})$`).test(s4)) return null
  const negative = s4.startsWith('(') || s4.includes('-') || dr
  const digits = s4.replace(/[^0-9.,]/g, '')
  const normal = decimal === '.' ? digits.replace(/,/g, '') : digits.replace(/\./g, '').replace(/,/g, '.')
  if (!new RegExp(`^(?:${NUMBER})$`).test(normal)) return null
  const value = (negative ? -1 : 1) * Number(normal)
  return Number.isFinite(value) ? value + 0 : null
}

/** SQL reading one amount from text (`t` is VARCHAR). */
export function amountTextSql(t: Sql, decimal: DecimalMark): Sql {
  const s1 = sql`regexp_replace(upper(${t}), ${DROP_RE2}, '', 'g')`
  const s2 = sql`regexp_replace(${s1}, ${CODE_END}, '')`
  const s3 = sql`regexp_replace(${s2}, ${CODES}, '', 'g')`
  const s4 = sql`regexp_replace(${s3}, ${SIGNS_RE2}, '', 'g')`
  const digits = sql`regexp_replace(${s4}, '[^0-9.,]', '', 'g')`
  const normal = decimal === '.' ? sql`replace(${digits}, ',', '')` : sql`replace(replace(${digits}, '.', ''), ',', '.')`
  const negative = sql`(starts_with(${s4}, '(') OR contains(${s4}, '-') OR regexp_matches(${s1}, 'DR$'))`
  return sql`(CASE WHEN regexp_full_match(${s4}, ${SHAPE}) AND regexp_full_match(${normal}, ${NUMBER}) THEN (CASE WHEN ${negative} THEN -1.0 ELSE 1.0 END) * TRY_CAST(${normal} AS DOUBLE) + 0.0 END)`
}

/** |in| − |out| (null when both are null), then flipped when asked. */
export function signedAmount(single: number | null | undefined, moneyIn: number | null | undefined, moneyOut: number | null | undefined, mode: 'single' | 'inOut', flip: boolean): number | null {
  let value: number | null
  if (mode === 'single') value = single ?? null
  else if ((moneyIn ?? null) === null && (moneyOut ?? null) === null) value = null
  else value = Math.abs(moneyIn ?? 0) - Math.abs(moneyOut ?? 0)
  if (value === null) return null
  return (flip ? -value : value) + 0
}

export function signedAmountSql(single: Sql | null, moneyIn: Sql | null, moneyOut: Sql | null, flip: boolean): Sql {
  let value: Sql
  if (single) value = single
  else {
    const a = moneyIn ?? sql`CAST(NULL AS DOUBLE)`
    const b = moneyOut ?? sql`CAST(NULL AS DOUBLE)`
    value = sql`(CASE WHEN ${a} IS NULL AND ${b} IS NULL THEN NULL ELSE abs(coalesce(${a}, 0.0)) - abs(coalesce(${b}, 0.0)) END)`
  }
  return flip ? sql`(-(${value}) + 0.0)` : sql`(${value} + 0.0)`
}

/**
 * Which decimal mark a column of amounts uses: "," when values end in ",dd" (or use "." to
 * group thousands before a ","), else ".".
 */
export function inferDecimal(values: ReadonlyArray<string | null | undefined>): DecimalMark {
  let comma = 0
  let dot = 0
  for (const raw of values) {
    if (!raw) continue
    const v = String(raw).replace(/[^0-9.,]/g, '')
    if (/,\d{1,2}$/.test(v) || /\.\d{3},/.test(v)) comma++
    else if (/\.\d{1,2}$/.test(v) || /,\d{3}\./.test(v)) dot++
  }
  return comma > dot ? ',' : '.'
}

// ------------------------------------------------------------------ safe regular expressions

export interface SafeRegex {
  /** Source for `new RegExp(js, 'i')`. */
  js: string
  /** Source for DuckDB's regexp_matches(…, re2, 'i'). */
  re2: string
}

const MAX_PATTERN = 200
const MAX_REPEAT = 100
const SPACE_SET = '\\t\\n\\f\\r '
const WORD_SET = '0-9A-Za-z_'
const PUNCT = '\\.^$*+?()[]{}|/-'

/**
 * A pattern from the safe subset, written for both engines, or an error message. Allowed:
 * literal characters, `.`, `\d \w \s` (and their capitals), escaped punctuation, classes
 * `[a-z0-9_]` / `[^…]`, groups one level deep without a quantifier, `|`, `^`, `$`, and the
 * quantifiers `* + ? {n} {n,} {n,m}` (n, m ≤ 100) on a single character or class.
 */
export function safeRegex(pattern: string): SafeRegex | string {
  if (!pattern) return 'The pattern is empty.'
  if (pattern.length > MAX_PATTERN) return `A pattern can be at most ${MAX_PATTERN} characters.`
  let out = ''
  let depth = 0
  /** Whether the last thing written can take a quantifier. */
  let quantifiable = false
  for (let i = 0; i < pattern.length; i++) {
    const ch = pattern[i]
    if (ch === '\\') {
      const next = pattern[++i]
      if (next === undefined) return 'The pattern ends with \\.'
      if (next === 'd') out += '[0-9]'
      else if (next === 'D') out += '[^0-9]'
      else if (next === 'w') out += `[${WORD_SET}]`
      else if (next === 'W') out += `[^${WORD_SET}]`
      else if (next === 's') out += `[${SPACE_SET}]`
      else if (next === 'S') out += `[^${SPACE_SET}]`
      else if (PUNCT.includes(next)) out += `\\${next}`
      else return `"\\${next}" is not supported; escape only punctuation, or use \\d \\w \\s.`
      quantifiable = true
    } else if (ch === '[') {
      const end = classEnd(pattern, i)
      if (typeof end === 'string') return end
      out += end.text
      i = end.index
      quantifiable = true
    } else if (ch === '(') {
      if (depth >= 1) return 'Groups inside groups are not supported.'
      if (pattern[i + 1] === '?') return 'Special groups (?…) are not supported.'
      depth++
      out += '(?:'
      quantifiable = false
    } else if (ch === ')') {
      if (!depth) return 'A ")" has no matching "(".'
      depth--
      out += ')'
      const next = pattern[i + 1]
      if (next === '*' || next === '+' || next === '?' || next === '{') return 'A group cannot be repeated (put the quantifier inside it).'
      quantifiable = false
    } else if (ch === '*' || ch === '+' || ch === '?') {
      if (!quantifiable) return `"${ch}" must follow a character or a class.`
      out += ch
      if (pattern[i + 1] === '?' || pattern[i + 1] === '+') return 'Lazy or possessive quantifiers are not supported.'
      quantifiable = false
    } else if (ch === '{') {
      const m = /^\{(\d{1,3})(,(\d{0,3}))?\}/.exec(pattern.slice(i))
      if (!m) return 'Write repeats as {n}, {n,} or {n,m}.'
      if (!quantifiable) return 'A repeat must follow a character or a class.'
      const lo = Number(m[1])
      const hi = m[2] ? (m[3] ? Number(m[3]) : null) : lo
      if (lo > MAX_REPEAT || (hi !== null && (hi > MAX_REPEAT || hi < lo))) return `Repeats are limited to ${MAX_REPEAT}, and {n,m} needs n ≤ m.`
      out += m[0]
      i += m[0].length - 1
      if (pattern[i + 1] === '?' || pattern[i + 1] === '+') return 'Lazy or possessive quantifiers are not supported.'
      quantifiable = false
    } else if (ch === '|') {
      out += '|'
      quantifiable = false
    } else if (ch === '^' || ch === '$') {
      out += ch
      quantifiable = false
    } else if (ch === '.') {
      out += '[^\\n]'
      quantifiable = true
    } else if (ch === ']' || ch === '}') {
      out += `\\${ch}`
      quantifiable = true
    } else if (ch === '/' || ch === '-') {
      out += `\\${ch}`
      quantifiable = true
    } else if (ch.charCodeAt(0) < 0x20) {
      return 'The pattern contains a control character.'
    } else {
      out += ch
      quantifiable = true
    }
  }
  if (depth) return 'A "(" is not closed.'
  return { js: out, re2: out }
}

function classEnd(pattern: string, start: number): { text: string; index: number } | string {
  let i = start + 1
  let text = '['
  if (pattern[i] === '^') {
    text += '^'
    i++
  }
  let items = 0
  for (; i < pattern.length; i++) {
    const ch = pattern[i]
    if (ch === ']' && items > 0) return { text: `${text}]`, index: i }
    if (ch === '[') return 'A "[" inside a class must be escaped.'
    if (ch === '\\') {
      const next = pattern[++i]
      if (next === 'd') text += '0-9'
      else if (next === 'w') text += WORD_SET
      else if (next === 's') text += SPACE_SET
      else if (next !== undefined && (PUNCT.includes(next) || next === ']')) text += `\\${next}`
      else return `"\\${next ?? ''}" is not supported inside a class.`
    } else if (ch === '-' && items > 0 && pattern[i + 1] !== ']') {
      text += '-'
      continue
    } else if (ch === '-') text += '\\-'
    else if (ch.charCodeAt(0) < 0x20) return 'The pattern contains a control character.'
    else text += ch === '^' ? '\\^' : ch
    items++
  }
  return 'A "[" is not closed.'
}

// ------------------------------------------------------------------ categorise rules

export type RuleMatch = 'contains' | 'startsWith' | 'equals' | 'regex'
export const RULE_MATCHES: RuleMatch[] = ['contains', 'startsWith', 'equals', 'regex']
export const RULE_MATCH_LABELS: Record<RuleMatch, string> = { contains: 'contains', startsWith: 'starts with', equals: 'equals', regex: 'regex' }

export interface CategoryRule {
  match: RuleMatch
  pattern: string
  /** Inclusive amount range; either end may be left out. */
  min?: number
  max?: number
  category: string
  /** Lower first; equal priorities keep their order. Default 10. */
  priority?: number
}

export const MAX_RULES = 2000
const isObject = (value: unknown): value is Record<string, unknown> => typeof value === 'object' && value !== null && !Array.isArray(value)
const finiteOr = (value: unknown): number | undefined => (typeof value === 'number' && Number.isFinite(value) ? value : undefined)

/** A rule from stored JSON, or null. */
export function readRule(raw: unknown): CategoryRule | null {
  if (!isObject(raw)) return null
  const match = RULE_MATCHES.includes(raw.match as RuleMatch) ? raw.match as RuleMatch : null
  const pattern = typeof raw.pattern === 'string' ? raw.pattern.slice(0, 500) : ''
  const category = typeof raw.category === 'string' ? raw.category.slice(0, 200) : ''
  if (!match || !category) return null
  const rule: CategoryRule = { match, pattern, category }
  const min = finiteOr(raw.min)
  const max = finiteOr(raw.max)
  const priority = finiteOr(raw.priority)
  if (min !== undefined) rule.min = min
  if (max !== undefined) rule.max = max
  if (priority !== undefined) rule.priority = priority
  return rule
}

/** Why a rule cannot be used, or null. */
export function ruleProblem(rule: CategoryRule): string | null {
  if (!rule.category.trim()) return 'It has no category.'
  if (!rule.pattern.trim() && rule.min === undefined && rule.max === undefined) return 'It has no pattern and no amount range.'
  if (rule.match === 'regex' && rule.pattern) {
    const re = safeRegex(rule.pattern)
    if (typeof re === 'string') return re
  }
  if (rule.min !== undefined && rule.max !== undefined && rule.min > rule.max) return 'The minimum amount is above the maximum.'
  return null
}

/** The usable rules in the order they are tried. */
export function orderedRules(rules: readonly CategoryRule[]): CategoryRule[] {
  return rules
    .slice(0, MAX_RULES)
    .map((rule, index) => ({ rule, index }))
    .filter(({ rule }) => !ruleProblem(rule))
    .sort((a, b) => (a.rule.priority ?? 10) - (b.rule.priority ?? 10) || a.index - b.index)
    .map(({ rule }) => rule)
}

const WS_TRIM = /^[\t\n\f\r ]+|[\t\n\f\r ]+$/g
const trimWs = (text: string) => text.replace(WS_TRIM, '')

/** Whether one rule matches (the JavaScript mirror of `ruleSql`). */
export function ruleMatches(rule: CategoryRule, text: string | null, amount: number | null): boolean {
  if (rule.min !== undefined && (amount === null || amount < rule.min)) return false
  if (rule.max !== undefined && (amount === null || amount > rule.max)) return false
  if (!rule.pattern) return true
  if (text === null) return false
  const t = text.toLowerCase()
  const p = rule.pattern.toLowerCase()
  switch (rule.match) {
    case 'contains': return t.includes(p)
    case 'startsWith': return trimWs(t).startsWith(trimWs(p))
    case 'equals': return trimWs(t) === trimWs(p)
    case 'regex': {
      const re = safeRegex(rule.pattern)
      return typeof re !== 'string' && new RegExp(re.js, 'i').test(text)
    }
  }
}

/** The category of one row (first matching rule in order), else `otherwise`. */
export function categoriseValue(rules: readonly CategoryRule[], text: string | null, amount: number | null, otherwise: string | null = null): string | null {
  for (const rule of rules) if (ruleMatches(rule, text, amount)) return rule.category
  return otherwise
}

function ruleSql(rule: CategoryRule, text: Sql, amount: Sql | null): Sql {
  const parts: Sql[] = []
  if (rule.min !== undefined) parts.push(amount ? sql`(${amount} >= ${rule.min})` : sql`FALSE`)
  if (rule.max !== undefined) parts.push(amount ? sql`(${amount} <= ${rule.max})` : sql`FALSE`)
  if (rule.pattern) {
    const lower = sql`lower(${text})`
    const trimmed = (s: Sql) => sql`regexp_replace(${s}, '^[\\t\\n\\f\\r ]+|[\\t\\n\\f\\r ]+$', '', 'g')`
    const p = sql`lower(CAST(${rule.pattern} AS VARCHAR))`
    switch (rule.match) {
      case 'contains': parts.push(sql`contains(${lower}, ${p})`); break
      case 'startsWith': parts.push(sql`starts_with(${trimmed(lower)}, ${trimmed(p)})`); break
      case 'equals': parts.push(sql`(${trimmed(lower)} = ${trimmed(p)})`); break
      case 'regex': {
        const re = safeRegex(rule.pattern) as SafeRegex
        parts.push(sql`regexp_matches(${text}, CAST(${re.re2} AS VARCHAR), 'i')`)
        break
      }
    }
    parts.push(sql`(${text} IS NOT NULL)`)
  }
  return parts.length ? sql`(coalesce(${join(parts, sql` AND `)}, FALSE))` : sql`TRUE`
}

/** CASE expression giving the category (text) of a row. `rules` must come from `orderedRules`. */
export function categoriseSql(rules: readonly CategoryRule[], text: Sql, amount: Sql | null, otherwise: string | null): Sql {
  const fallback = otherwise ? sql`CAST(${otherwise} AS VARCHAR)` : sql`CAST(NULL AS VARCHAR)`
  if (!rules.length) return fallback
  const whens = rules.map((rule) => sql`WHEN ${ruleSql(rule, text, amount)} THEN CAST(${rule.category} AS VARCHAR)`)
  return sql`(CASE ${join(whens, sql` `)} ELSE ${fallback} END)`
}

// ------------------------------------------------------------------ the rules table on a sheet

/** Column headings of the "Category Rules" table. */
export const RULE_HEADERS = ['Match', 'Pattern', 'Min Amount', 'Max Amount', 'Category', 'Priority'] as const

const MATCH_WORDS: Record<string, RuleMatch> = {
  contains: 'contains', contain: 'contains', 'starts with': 'startsWith', startswith: 'startsWith', 'begins with': 'startsWith',
  equals: 'equals', equal: 'equals', is: 'equals', regex: 'regex', regexp: 'regex', 'regular expression': 'regex',
}

export interface RulesFromTable {
  rules: CategoryRule[]
  /** Rows that were skipped, with why (1-based data row). */
  problems: Array<{ row: number; message: string }>
}

const cellText = (value: unknown) => (value === null || value === undefined ? '' : String(value).trim())
const cellNumber = (value: unknown): number | undefined => {
  if (typeof value === 'number' && Number.isFinite(value)) return value
  const text = cellText(value)
  if (!text) return undefined
  const n = parseAmountText(text, '.')
  return n === null ? undefined : n
}

/** Rules from the table's cells (row 0 = headings, found by name; other columns ignored). */
export function rulesFromRows(rows: ReadonlyArray<ReadonlyArray<unknown>>): RulesFromTable {
  const head = (rows[0] ?? []).map((h) => cellText(h).toLowerCase())
  const at = (name: string) => head.indexOf(name.toLowerCase())
  const cols = { match: at('Match'), pattern: at('Pattern'), min: at('Min Amount'), max: at('Max Amount'), category: at('Category'), priority: at('Priority') }
  const rules: CategoryRule[] = []
  const problems: RulesFromTable['problems'] = []
  if (cols.pattern < 0 || cols.category < 0) return { rules, problems: [{ row: 0, message: 'The rules table needs "Pattern" and "Category" columns.' }] }
  for (let r = 1; r < rows.length && rules.length < MAX_RULES; r++) {
    const row = rows[r]
    const get = (c: number) => (c >= 0 ? row[c] : null)
    const pattern = cellText(get(cols.pattern))
    const category = cellText(get(cols.category))
    const matchText = cellText(get(cols.match)).toLowerCase()
    const min = cellNumber(get(cols.min))
    const max = cellNumber(get(cols.max))
    if (!pattern && !category && min === undefined && max === undefined) continue
    const match = matchText ? MATCH_WORDS[matchText] : 'contains'
    if (!match) {
      problems.push({ row: r, message: `"${matchText}" is not a match type (contains, starts with, equals, regex).` })
      continue
    }
    const rule: CategoryRule = { match, pattern, category }
    if (min !== undefined) rule.min = min
    if (max !== undefined) rule.max = max
    const priority = cellNumber(get(cols.priority))
    if (priority !== undefined) rule.priority = priority
    const problem = ruleProblem(rule)
    if (problem) problems.push({ row: r, message: problem })
    else rules.push(rule)
  }
  return { rules, problems }
}
