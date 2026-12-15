/**
 * Reading what a model's text says: row labels (cost-like, total-like, balance-sheet
 * lines), stated units ("($000)", "£m", "in millions"), the scale and precision of a
 * number format, and period headers ("2026E", "FY27F", "Q1 2025", "Jan-25", "Budget").
 * Pure; shared by the integrity rules and the formula linter.
 */

export const normalise = (text: string): string => text.toLowerCase().replace(/[’']/g, "'").replace(/&/g, ' and ').replace(/[^a-z0-9%$£€'()]+/g, ' ').trim()

// ------------------------------------------------------------------ labels

const EXPENSE = /\b(costs?|expenses?|cogs|sg ?and ?a|sga|opex|overheads?|depreciation|amorti[sz]ation|d ?and ?a|interest expense|interest paid|(income )?tax(es)?( expense| charge| paid)?|salaries|wages|rent|payroll|marketing|r ?and ?d|research and development|admin(istrative)?)\b/
/** Words that make an expense-looking label something else: rates, margins, profits, income lines. */
const NOT_EXPENSE = /%|\b(rate|ratio|margin|growth|per ?cent|percent|before|pre|after|net of|ex(cluding)?|income|revenue|sales|profit|ebit(da)?|benefit|credit|refund|receivable|payable|accrued|deferred|capitali[sz]ed|asset|liabilit|days|assumption|inflation|index|per unit|price|capital|capex)\b/

/** "Cost of goods sold", "SG&A", "Interest expense", "Tax": a line that is a cost. */
export function isExpenseLabel(label: string): boolean {
  const text = normalise(label)
    .replace(/\bcosts? of (sales|revenues?|goods( sold)?|services)\b/g, 'cogs')
    .replace(/\b(income )?tax(es)? (expense|charge)\b|\bincome tax(es)?\b/g, 'tax')
  if (!text || text.length > 60) return false
  return EXPENSE.test(text) && !NOT_EXPENSE.test(text)
}

/** Total-like labels: Total…, Subtotal, Net…, Gross…. */
export function totalKind(label: string): 'total' | 'net' | null {
  const text = normalise(label)
  if (/^(total|sub ?total|sum)\b|\btotal$/.test(text)) return 'total'
  if (/^(net|gross)\b/.test(text) && !/%|margin|growth|rate|days|debt|working capital|present value|npv|irr/.test(text)) return 'net'
  return null
}

const ASSETS = /^total assets$/
const LIABILITIES_EQUITY = /^total (liabilities and (shareholders'? |stockholders'? |owners'? )?(equity|funds)|equity and liabilities|liabilities and capital)$/
const LIABILITIES = /^total liabilities$/
const EQUITY = /^total (shareholders'? |stockholders'? |owners'? )?(equity|funds)$/
const BS_CASH = /^(cash|cash and (cash )?equivalents|cash at bank( and in hand)?|cash and bank( balances)?)$/
const CF_ENDING = /^((ending|closing|end of (the )?(period|year)) cash( balance)?( and (cash )?equivalents)?|cash (and (cash )?equivalents )?(at|,)? ?(the )?end of (the )?(period|year)|cash (balance )?(at |, )?(period|year) end|closing balance of cash)$/

export type BalanceLabel = 'assets' | 'liabilities+equity' | 'liabilities' | 'equity' | 'cash' | 'ending-cash'

export function balanceLabel(label: string): BalanceLabel | null {
  const text = normalise(label).replace(/\s*\(.*?\)\s*/g, ' ').trim()
  if (ASSETS.test(text)) return 'assets'
  if (LIABILITIES_EQUITY.test(text)) return 'liabilities+equity'
  if (LIABILITIES.test(text)) return 'liabilities'
  if (EQUITY.test(text)) return 'equity'
  if (BS_CASH.test(text)) return 'cash'
  if (CF_ENDING.test(text)) return 'ending-cash'
  return null
}

/** A line that is a profit (what "Revenue − Costs" should give): Gross profit, EBITDA, Operating income, Net income, Total…. Not cash flows. */
export function isProfitLabel(label: string): boolean {
  const text = normalise(label)
  if (/\bcash\b|\bflow\b|\bfcf\b/.test(text)) return false
  return /\b(profit|ebitda?|ebt|earnings|income|margin|contribution|surplus|result)\b/.test(text) || totalKind(label) !== null
}

/** Rows that number or date the periods ("Year", "Period", "FY"): a header, not a line item. */
export const isPeriodRowLabel = (label: string): boolean => /^(years?|period( ?(#|no|number))?|months?|quarters?|fy|fiscal year|year ?(end(ing)?|#|no)|dates?|period (start|end)( date)?)$/.test(normalise(label).replace(/\s*#/, ' #'))

/** Stocks rather than flows: balances are not summed over periods. */
export const isBalanceLike = (label: string): boolean =>
  /\b(balance|opening|closing|beginning|ending|end of|start of|assets?|liabilit|equity|debt|cash at|headcount|price|rate|%|ratio|margin|days|index|inventory|receivables?|payables?)\b/.test(normalise(label))

/** Labels of rows that hold inputs or ratios (never totals, never summed). */
export const isRatioLabel = (label: string): boolean => /%|\b(margin|growth|rate|ratio|yield|multiple|days|per ?cent|percent|x)\b/.test(normalise(label))

// ------------------------------------------------------------------- units

/** A stated scale: 1 = units, 1e3 = thousands, 1e6 = millions, 1e9 = billions. */
export type Scale = 1 | 1e3 | 1e6 | 1e9

const THOUSANDS = /(\(\s*[$£€]?\s*'?0{3}s?\s*\)|[$£€]\s*'?0{3}s?\b|'000s?\b|\bin (thousands|000s?)\b|\(\s*[$£€]?\s*k\s*\)|[$£€]k\b|\bthousands\b|\(\s*(usd|gbp|eur)\s*'?0{3}\s*\)|\b(usd|gbp|eur|sgd|aud|cad)\s*'?0{3}s?\b|\b(usd|gbp|eur)\s*k\b)/i
const MILLIONS = /(\(\s*[$£€]?\s*(m|mm|mn|mil|millions?)\s*\)|[$£€]\s*(m|mm|mn)\b|\bin millions\b|\bmillions\b|\b(usd|gbp|eur|sgd|aud|cad)\s*(m|mm|mn)\b|\(\s*(usd|gbp|eur)\s*(m|mm|mn)\s*\))/i
const BILLIONS = /(\(\s*[$£€]?\s*(bn|b|billions?)\s*\)|[$£€]\s*bn?\b|\bin billions\b|\bbillions\b|\b(usd|gbp|eur)\s*bn\b)/i

/** The scale a label or heading states, or null when it states none. */
export function statedScale(text: string): Scale | null {
  if (!text || text.length > 120) return null
  if (BILLIONS.test(text)) return 1e9
  if (MILLIONS.test(text)) return 1e6
  if (THOUSANDS.test(text)) return 1e3
  return null
}

export const scaleName = (scale: Scale): string => (scale === 1e9 ? 'billions' : scale === 1e6 ? 'millions' : scale === 1e3 ? 'thousands' : 'units')

/** The first section of a number format (positive numbers), with quoted text and escapes kept apart. */
function firstSection(pattern: string): { code: string; literal: string } {
  let code = ''
  let literal = ''
  for (let i = 0; i < pattern.length; i++) {
    const ch = pattern[i]
    if (ch === ';') break
    if (ch === '"') {
      const end = pattern.indexOf('"', i + 1)
      literal += pattern.slice(i + 1, end < 0 ? undefined : end)
      i = end < 0 ? pattern.length : end
    } else if (ch === '\\') {
      literal += pattern[i + 1] ?? ''
      i++
    } else if (ch === '[') {
      const end = pattern.indexOf(']', i + 1)
      i = end < 0 ? pattern.length : end
    } else code += ch
  }
  return { code, literal }
}

/**
 * How a number format scales what it shows: `#,##0,` shows thousands (1e3), `0.0,,"M"` and
 * `#,##0,,` millions; a `K`/`M`/`bn` suffix without commas is taken as the unit it names.
 * 1 when the format shows numbers as stored.
 */
export function formatScale(pattern: string | null): { scale: Scale; suffix: Scale | null } {
  if (!pattern || /^general$/i.test(pattern)) return { scale: 1, suffix: null }
  const { code, literal } = firstSection(pattern)
  const trailing = /[0#?](?:\.[0#?]*)?(,+)(?![0#?])/.exec(code)
  const commas = trailing ? trailing[1].length : 0
  const scale: Scale = commas >= 3 ? 1e9 : commas === 2 ? 1e6 : commas === 1 ? 1e3 : 1
  const unit = (literal + code.replace(/[0#?.,%\s$£€()_*-]/g, '')).trim()
  const suffix: Scale | null = /^(k|thousands?)$/i.test(unit) ? 1e3 : /^(m|mm|mn|millions?)$/i.test(unit) ? 1e6 : /^(b|bn|billions?)$/i.test(unit) ? 1e9 : null
  return { scale, suffix }
}

/** Decimals a format shows (General: two, enough for money). */
export function formatDecimals(pattern: string | null): number {
  if (!pattern || /^general$/i.test(pattern)) return 2
  const { code } = firstSection(pattern)
  const m = /\.([0#?]+)/.exec(code)
  const decimals = m ? m[1].length : 0
  return code.includes('%') ? decimals + 2 : decimals
}

export const isPercentFormat = (pattern: string | null): boolean => !!pattern && firstSection(pattern).code.includes('%')

// ----------------------------------------------------------------- periods

export type PeriodKind = 'month' | 'quarter' | 'half' | 'year'

export interface HeaderPeriod {
  kind: PeriodKind
  /** Four-digit (fiscal) year the label names, when it names one. */
  year: number | null
  /** Month 1–12, quarter 1–4 or half 1–2 within the year. */
  part: number | null
  /** Forecast ("2026E", "FY27F", "Budget"), actual ("2024A") or neither. */
  flag: 'forecast' | 'actual' | null
}

const MONTHS = ['jan', 'feb', 'mar', 'apr', 'may', 'jun', 'jul', 'aug', 'sep', 'oct', 'nov', 'dec']
const fullYear = (digits: string): number => (digits.length === 2 ? 2000 + Number(digits) : Number(digits))
const flagOf = (suffix: string | undefined): HeaderPeriod['flag'] => {
  const s = (suffix ?? '').toLowerCase()
  if (/^(e|f|b|p|fc|fcst|est|bud|plan|proj)$/.test(s)) return 'forecast'
  if (/^(a|act|actual|hist)$/.test(s)) return 'actual'
  return null
}

/** Reads a period column header. Null when the text is not a period. */
export function parseHeaderPeriod(raw: string): HeaderPeriod | null {
  const text = raw.trim()
  if (!text || text.length > 24) return null
  let m: RegExpExecArray | null
  // FY2026, FY26E, CY2025A, 2026E, 2026 (A)
  if ((m = /^(?:(?:FY|CY)\s*'?)?(\d{4}|\d{2})\s*\(?\s*([A-Za-z]{1,4})?\s*\)?$/i.exec(text))) {
    const prefixed = /^(FY|CY)/i.test(text)
    if (!prefixed && m[1].length === 2) return null
    const year = fullYear(m[1])
    if (year < 1950 || year > 2150) return null
    const flag = flagOf(m[2])
    if (m[2] && !flag) return null
    return { kind: 'year', year, part: null, flag }
  }
  // Q1 2025, Q1-25, 1Q25, Q1 FY26E
  if ((m = /^(?:Q([1-4])|([1-4])Q)[\s\-/']*(?:FY)?\s*'?(\d{4}|\d{2})?\s*([A-Za-z]{1,4})?$/i.exec(text))) {
    const flag = flagOf(m[4])
    if (m[4] && !flag) return null
    return { kind: 'quarter', year: m[3] ? fullYear(m[3]) : null, part: Number(m[1] ?? m[2]), flag }
  }
  // H1 2025, 1H25
  if ((m = /^(?:H([12])|([12])H)[\s\-/']*(?:FY)?\s*'?(\d{4}|\d{2})?\s*([A-Za-z]{1,4})?$/i.exec(text))) {
    const flag = flagOf(m[4])
    if (m[4] && !flag) return null
    return { kind: 'half', year: m[3] ? fullYear(m[3]) : null, part: Number(m[1] ?? m[2]), flag }
  }
  // Jan-25, January 2025, Jan 25E
  if ((m = /^([A-Za-z]{3,9})[\s\-/']*(\d{4}|\d{2})?\s*([A-Za-z]{1,4})?$/i.exec(text))) {
    const month = MONTHS.indexOf(m[1].slice(0, 3).toLowerCase())
    if (month < 0 || (m[1].length > 3 && !/^(january|february|march|april|may|june|july|august|september|october|november|december|sept)$/i.test(m[1]))) return null
    const flag = flagOf(m[3])
    if (m[3] && !flag) return null
    return { kind: 'month', year: m[2] ? fullYear(m[2]) : null, part: month + 1, flag }
  }
  return null
}

/** Plain-word column markers: "Forecast", "Budget", "Projected", "Actual". */
export function headerFlag(raw: string): HeaderPeriod['flag'] {
  const text = normalise(raw)
  if (/^(forecast|fcst|budget|projected|projection|plan|estimate|estimated|outlook)\b|\b(forecast|budget|projected|estimate)$/.test(text)) return 'forecast'
  if (/^(actuals?|historical|history|act)\b|\bactuals?$/.test(text)) return 'actual'
  const period = parseHeaderPeriod(raw)
  return period?.flag ?? null
}
