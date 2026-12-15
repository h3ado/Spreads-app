/**
 * A company's EDGAR facts → standard statements by period (pure): income statement, balance
 * sheet, cash flow and per-share data, each line from the first concept in priority order that
 * has a value for the period (./concepts.ts), with totals as sums of their lines.
 *
 * Totals never get silently fudged: when the lines a filer reports don't add up to its reported
 * total (lines the import doesn't map, such as other current assets), an "Other … (derived)" line
 * takes the difference, labelled as derived with how it was worked out, so the total is the sum
 * of the lines AND equals the reported figure. The same closes the balance sheet: "Non-controlling
 * interests and other (derived)" is total liabilities and equity (or total assets) less total
 * liabilities and total equity.
 *
 * Values are in the filer's units (USD, not millions); ./layout.ts scales them.
 */
import { conceptsOf, LINES, type Taxonomy } from './concepts'
import { calendarOf, conceptValues, type Period, type PeriodValue, selectPeriods } from './periods'
import type { CompanyFacts, Fact, Frequency, StatementKey } from './types'

export type Unit = 'money' | 'per-share' | 'shares'
export type Section = StatementKey | 'ps'

export interface StatementCell {
  value: number | null
  /** reported: a fact (maybe restated); derived: worked out, see `why`; formula: a total of other rows. */
  kind: 'reported' | 'derived' | 'formula' | 'empty'
  source: PeriodValue | null
  why: string | null
  /** A formula cell: the rows it adds up (`sign` −1 subtracts), the first being the base. */
  terms?: Array<{ key: string; sign: 1 | -1 }>
}

export interface StatementRow {
  key: string
  label: string
  type: 'heading' | 'line' | 'derived' | 'total' | 'blank'
  section: Section
  unit: Unit
  /** One per period (empty for headings and blanks). */
  cells: StatementCell[]
  /** Shown with the opposite sign to the filing (cash outflows reported as positive payments). */
  negate?: boolean
  /** For a total: the line key of the figure the filer reported for it, if any. */
  reportedAs?: string
}

export interface Statements {
  company: { cik: string; ticker: string | null; name: string }
  taxonomy: Taxonomy
  currency: string
  frequency: Frequency
  periods: Period[]
  rows: StatementRow[]
  /** The line values chosen, by line key (reported or derived), before display signs. */
  lines: Record<string, Array<PeriodValue | null>>
  warnings: string[]
}

export interface StatementOptions {
  frequency: Frequency
  /** How many periods (newest), 1–40. */
  count: number
  statements: Section[]
}

const TOLERANCE = 0.5

// ------------------------------------------------------------------ choosing taxonomy and units

/** The taxonomy most of the mapped facts use. */
export function taxonomyOf(data: CompanyFacts): Taxonomy {
  let us = 0
  let ifrs = 0
  for (const [id, entry] of Object.entries(data.concepts)) {
    const n = Object.values(entry.units).reduce((s, list) => s + list.length, 0)
    if (id.startsWith('us-gaap:')) us += n
    else if (id.startsWith('ifrs-full:')) ifrs += n
  }
  return ifrs > us ? 'ifrs-full' : 'us-gaap'
}

/** The reporting currency: the three-letter unit with the most facts among money concepts. */
export function currencyOf(data: CompanyFacts, taxonomy: Taxonomy): string {
  const votes = new Map<string, number>()
  for (const line of Object.values(LINES)) {
    if (line.kind !== 'flow' && line.kind !== 'instant') continue
    for (const id of conceptsOf(line, taxonomy)) {
      for (const [unit, facts] of Object.entries(data.concepts[id]?.units ?? {})) {
        if (/^[A-Z]{3}$/.test(unit)) votes.set(unit, (votes.get(unit) ?? 0) + facts.length)
      }
    }
  }
  let best = 'USD'
  let most = 0
  for (const [unit, n] of votes) if (n > most) [best, most] = [unit, n]
  return best
}

const unitFor = (kind: string, currency: string) => (kind === 'per-share' ? `${currency}/shares` : kind === 'shares' || kind === 'cover' ? 'shares' : currency)

// ------------------------------------------------------------------ the statements

type Getter = (key: string, period: number) => number | null
type Spec =
  | { type: 'heading'; key: string; label: string; section: Section }
  | { type: 'blank'; key: string; section: Section }
  | { type: 'line'; key: string; label?: string; section: Section; unit?: Unit; negate?: boolean; fallback?: (get: Getter, p: number) => { value: number; why: string } | null }
  | { type: 'plug'; key: string; label: string; section: Section; target: (get: Getter, p: number) => { value: number; why: string } | null; of: Array<{ key: string; sign: 1 | -1 }>; what: string }
  | { type: 'total'; key: string; label: string; section: Section; terms: Array<{ key: string; sign: 1 | -1 }>; reported?: string; require?: string[]; fallbackBase?: string }

const plus = (...keys: string[]) => keys.map((key) => ({ key, sign: 1 as const }))
const minus = (key: string) => ({ key, sign: -1 as const })
const reported = (key: string, label: string) => (get: Getter, p: number) => {
  const value = get(`@${key}`, p)
  return value === null ? null : { value, why: `reported ${label}` }
}

function template(): Spec[] {
  return [
    // ---- income statement
    { type: 'heading', key: 'is-heading', label: 'Income statement', section: 'is' },
    { type: 'line', key: 'revenue', section: 'is' },
    {
      type: 'line', key: 'cogs', section: 'is',
      fallback: (get, p) => {
        const revenue = get('revenue', p)
        const gross = get('@grossProfit', p)
        return revenue === null || gross === null ? null : { value: revenue - gross, why: 'revenue less reported gross profit' }
      },
    },
    { type: 'total', key: 'grossProfit', label: 'Gross profit', section: 'is', terms: [...plus('revenue'), minus('cogs')], reported: 'grossProfit', require: ['cogs'] },
    { type: 'line', key: 'sga', section: 'is' },
    { type: 'line', key: 'rnd', section: 'is' },
    {
      type: 'plug', key: 'otherOpex', label: 'Other operating expenses (derived)', section: 'is', what: 'operating income',
      // Gross profit (or revenue when there is none) less the costs above, less reported operating income.
      target: (get, p) => {
        const oi = get('@operatingIncome', p)
        const base = get('grossProfit', p) ?? get('revenue', p)
        return oi === null || base === null ? null : { value: base - (get('sga', p) ?? 0) - (get('rnd', p) ?? 0) - oi, why: `${get('grossProfit', p) !== null ? 'gross profit' : 'revenue'} less the costs above, less reported operating income` }
      },
      of: [],
    },
    { type: 'total', key: 'operatingIncome', label: 'Operating income', section: 'is', terms: [...plus('grossProfit'), minus('sga'), minus('rnd'), minus('otherOpex')], reported: 'operatingIncome', fallbackBase: 'revenue' },
    { type: 'line', key: 'interest', section: 'is' },
    {
      type: 'plug', key: 'otherNonOperating', label: 'Other income (expense), net (derived)', section: 'is', what: 'pre-tax income',
      target: reported('pretax', 'pre-tax income'), of: [...plus('operatingIncome'), minus('interest')],
    },
    { type: 'total', key: 'pretax', label: 'Pre-tax income', section: 'is', terms: [...plus('operatingIncome'), minus('interest'), ...plus('otherNonOperating')], reported: 'pretax' },
    { type: 'line', key: 'tax', section: 'is' },
    {
      type: 'plug', key: 'otherAfterTax', label: 'Other items after tax (derived)', section: 'is', what: 'net income',
      target: reported('netIncome', 'net income'), of: [...plus('pretax'), minus('tax')],
    },
    { type: 'total', key: 'netIncome', label: 'Net income', section: 'is', terms: [...plus('pretax'), minus('tax'), ...plus('otherAfterTax')], reported: 'netIncome' },
    { type: 'blank', key: 'is-end', section: 'is' },

    // ---- per share
    { type: 'heading', key: 'ps-heading', label: 'Per share and shares', section: 'ps' },
    { type: 'line', key: 'epsBasic', section: 'ps', unit: 'per-share' },
    { type: 'line', key: 'epsDiluted', section: 'ps', unit: 'per-share' },
    { type: 'line', key: 'sharesDiluted', label: 'Weighted average diluted shares', section: 'ps', unit: 'shares' },
    { type: 'line', key: 'sharesOutstanding', label: 'Shares outstanding (cover page)', section: 'ps', unit: 'shares' },
    { type: 'blank', key: 'ps-end', section: 'ps' },

    // ---- balance sheet
    { type: 'heading', key: 'bs-heading', label: 'Balance sheet', section: 'bs' },
    { type: 'line', key: 'cash', section: 'bs' },
    { type: 'line', key: 'receivables', section: 'bs' },
    { type: 'line', key: 'inventory', section: 'bs' },
    { type: 'plug', key: 'otherCurrentAssets', label: 'Other current assets (derived)', section: 'bs', what: 'total current assets', target: reported('currentAssets', 'total current assets'), of: plus('cash', 'receivables', 'inventory') },
    { type: 'total', key: 'currentAssets', label: 'Total current assets', section: 'bs', terms: plus('cash', 'receivables', 'inventory', 'otherCurrentAssets'), reported: 'currentAssets' },
    { type: 'line', key: 'ppe', section: 'bs' },
    { type: 'plug', key: 'otherNonCurrentAssets', label: 'Other non-current assets (derived)', section: 'bs', what: 'total assets', target: reported('totalAssets', 'total assets'), of: plus('currentAssets', 'ppe') },
    { type: 'total', key: 'totalAssets', label: 'Total assets', section: 'bs', terms: plus('currentAssets', 'ppe', 'otherNonCurrentAssets'), reported: 'totalAssets' },
    { type: 'blank', key: 'bs-gap-1', section: 'bs' },
    { type: 'line', key: 'payables', section: 'bs' },
    { type: 'plug', key: 'otherCurrentLiabilities', label: 'Other current liabilities (derived)', section: 'bs', what: 'total current liabilities', target: reported('currentLiabilities', 'total current liabilities'), of: plus('payables') },
    { type: 'total', key: 'currentLiabilities', label: 'Total current liabilities', section: 'bs', terms: plus('payables', 'otherCurrentLiabilities'), reported: 'currentLiabilities' },
    { type: 'line', key: 'longTermDebt', section: 'bs' },
    {
      type: 'plug', key: 'otherNonCurrentLiabilities', label: 'Other non-current liabilities (derived)', section: 'bs', what: 'total liabilities',
      target: (get, p) => {
        const liabilities = get('@totalLiabilities', p)
        if (liabilities !== null) return { value: liabilities, why: 'reported total liabilities' }
        // Many filers report no total liabilities: total liabilities and equity less equity.
        const le = get('@liabilitiesAndEquity', p)
        const equity = get('@equityIncludingNci', p) ?? get('@equity', p)
        return le === null || equity === null ? null : { value: le - equity, why: 'total liabilities (not reported: total liabilities and equity less total equity)' }
      },
      of: plus('currentLiabilities', 'longTermDebt'),
    },
    { type: 'total', key: 'totalLiabilities', label: 'Total liabilities', section: 'bs', terms: plus('currentLiabilities', 'longTermDebt', 'otherNonCurrentLiabilities'), reported: 'totalLiabilities' },
    { type: 'blank', key: 'bs-gap-2', section: 'bs' },
    { type: 'line', key: 'shareCapital', section: 'bs' },
    { type: 'line', key: 'retainedEarnings', section: 'bs' },
    { type: 'plug', key: 'otherEquity', label: 'Other equity (derived)', section: 'bs', what: 'total equity', target: reported('equity', 'total equity'), of: plus('shareCapital', 'retainedEarnings') },
    { type: 'total', key: 'equity', label: 'Total equity', section: 'bs', terms: plus('shareCapital', 'retainedEarnings', 'otherEquity'), reported: 'equity' },
    {
      type: 'plug', key: 'nciAndOther', label: 'Non-controlling interests and other (derived)', section: 'bs', what: 'total liabilities and equity',
      target: (get, p) => {
        const le = get('@liabilitiesAndEquity', p)
        if (le !== null) return { value: le, why: 'reported total liabilities and equity' }
        const assets = get('@totalAssets', p)
        return assets === null ? null : { value: assets, why: 'reported total assets (total liabilities and equity not reported)' }
      },
      of: plus('totalLiabilities', 'equity'),
    },
    { type: 'total', key: 'liabilitiesAndEquity', label: 'Total liabilities and equity', section: 'bs', terms: plus('totalLiabilities', 'equity', 'nciAndOther'), reported: 'liabilitiesAndEquity' },
    { type: 'blank', key: 'bs-end', section: 'bs' },

    // ---- cash flow
    { type: 'heading', key: 'cf-heading', label: 'Cash flow', section: 'cf' },
    { type: 'line', key: 'cfNetIncome', section: 'cf' },
    { type: 'line', key: 'da', section: 'cf' },
    { type: 'plug', key: 'otherOperating', label: 'Other operating items (derived)', section: 'cf', what: 'net cash from operating activities', target: reported('operatingCf', 'net cash from operating activities'), of: plus('cfNetIncome', 'da') },
    { type: 'total', key: 'operatingCf', label: 'Net cash from operating activities', section: 'cf', terms: plus('cfNetIncome', 'da', 'otherOperating'), reported: 'operatingCf' },
    { type: 'line', key: 'capex', section: 'cf', negate: true },
    { type: 'plug', key: 'otherInvesting', label: 'Other investing items (derived)', section: 'cf', what: 'net cash from investing activities', target: reported('investingCf', 'net cash from investing activities'), of: plus('capex') },
    { type: 'total', key: 'investingCf', label: 'Net cash from investing activities', section: 'cf', terms: plus('capex', 'otherInvesting'), reported: 'investingCf' },
    { type: 'line', key: 'dividends', section: 'cf', negate: true },
    { type: 'plug', key: 'otherFinancing', label: 'Other financing items (derived)', section: 'cf', what: 'net cash from financing activities', target: reported('financingCf', 'net cash from financing activities'), of: plus('dividends') },
    { type: 'total', key: 'financingCf', label: 'Net cash from financing activities', section: 'cf', terms: plus('dividends', 'otherFinancing'), reported: 'financingCf' },
  ]
}

const TOTAL_KEYS = new Set(template().filter((s) => s.type === 'total').map((s) => s.key))
const PLUG_KEYS = new Set(template().filter((s) => s.type === 'plug').map((s) => s.key))

const emptyCell = (): StatementCell => ({ value: null, kind: 'empty', source: null, why: null })

/** Builds the statements; throws with a message for the user when there is nothing to show. */
export function buildStatements(data: CompanyFacts, options: StatementOptions): Statements {
  const taxonomy = taxonomyOf(data)
  const currency = currencyOf(data, taxonomy)
  const warnings: string[] = []
  const factsOf = (lineKey: string): Array<{ id: string; facts: Fact[] }> => {
    const line = LINES[lineKey]
    const unit = unitFor(line.kind, currency)
    return conceptsOf(line, taxonomy).map((id) => ({ id, facts: data.concepts[id]?.units[unit] ?? [] }))
  }
  const all: Fact[] = []
  // The calendar comes from the statements' own facts, not cover-page figures dated after them.
  for (const key of Object.keys(LINES)) if (LINES[key].kind !== 'cover') for (const { facts } of factsOf(key)) all.push(...facts)
  if (!all.length) throw new Error(`${data.name} has no ${taxonomy === 'us-gaap' ? 'US GAAP' : 'IFRS'} financial statement figures in ${currency} on SEC EDGAR.`)
  const calendar = calendarOf(all)
  const periods = selectPeriods(all, calendar, options.frequency, Math.max(1, Math.min(40, Math.floor(options.count))))
  if (!periods.length) throw new Error(`SEC EDGAR has no ${options.frequency === 'annual' ? 'annual' : 'quarterly'} periods for ${data.name}.`)

  // Each mapped line: per period, the first concept (in priority order) that has a value.
  const lines: Record<string, Array<PeriodValue | null>> = {}
  for (const key of Object.keys(LINES)) {
    const line = LINES[key]
    const values: Array<PeriodValue | null> = periods.map(() => null)
    for (const { id, facts } of factsOf(key)) {
      if (!facts.length) continue
      const found = conceptValues(facts, id, line.kind, periods, calendar, options.frequency)
      found.forEach((v, i) => {
        if (v && !values[i]) values[i] = v
      })
    }
    lines[key] = values
  }
  // Total equity including non-controlling interests, for deriving total liabilities.
  if (taxonomy === 'us-gaap') {
    const id = 'us-gaap:StockholdersEquityIncludingPortionAttributableToNoncontrollingInterest'
    const facts = data.concepts[id]?.units[currency] ?? []
    lines.equityIncludingNci = facts.length ? conceptValues(facts, id, 'instant', periods, calendar, options.frequency) : periods.map(() => null)
  } else {
    const facts = data.concepts['ifrs-full:Equity']?.units[currency] ?? []
    lines.equityIncludingNci = facts.length ? conceptValues(facts, 'ifrs-full:Equity', 'instant', periods, calendar, options.frequency) : periods.map(() => null)
  }

  // Walk the template, period by period.
  const values = new Map<string, Array<number | null>>()
  const get: Getter = (key, p) => (key.startsWith('@') ? lines[key.slice(1)]?.[p]?.value ?? null : values.get(key)?.[p] ?? null)
  /** A row with a value in some period; a row with none is a line the filer doesn't report. */
  const present = (key: string) => values.get(key)?.some((v) => v !== null) ?? false
  /** Usable in a sum: a value, or 0 for a line the filer never reports. */
  const usable = (key: string, p: number) => get(key, p) !== null || !present(key)
  const rows: StatementRow[] = []
  const wanted = new Set(options.statements)
  for (const spec of template()) {
    const section = spec.section
    if (spec.type === 'heading' || spec.type === 'blank') {
      rows.push({ key: spec.key, label: spec.type === 'heading' ? spec.label : '', type: spec.type, section, unit: 'money', cells: [] })
      continue
    }
    const cells = periods.map(emptyCell)
    if (spec.type === 'line') {
      const line = LINES[spec.key]
      const sign = spec.negate ? -1 : 1
      periods.forEach((_, p) => {
        const found = lines[spec.key][p]
        if (found) {
          cells[p] = { value: sign * found.value, kind: found.derived ? 'derived' : 'reported', source: found, why: found.derived }
          return
        }
        const fallback = spec.fallback?.(get, p)
        if (fallback) {
          cells[p] = { value: sign * fallback.value, kind: 'derived', source: null, why: fallback.why }
          lines[spec.key][p] = { value: fallback.value, concept: 'derived', accn: '', form: '', filed: '', derived: fallback.why, restated: null }
        }
      })
      values.set(spec.key, cells.map((c) => c.value))
      const unit: Unit = spec.unit ?? (line.kind === 'per-share' ? 'per-share' : line.kind === 'shares' || line.kind === 'cover' ? 'shares' : 'money')
      rows.push({ key: spec.key, label: spec.label ?? line.label, type: 'line', section, unit, cells, negate: spec.negate })
      continue
    }
    if (spec.type === 'plug') {
      const parts = spec.of.map((t) => LABEL_OF[t.key] ?? t.key).join(', ')
      // Only when every line it depends on is there (a line the filer never reports counts as 0).
      const plugAt = (p: number): number | null => {
        const target = spec.target(get, p)
        if (!target || !spec.of.every((t) => (TOTAL_KEYS.has(t.key) ? get(t.key, p) !== null : usable(t.key, p)))) return null
        const value = target.value - spec.of.reduce((n, t) => n + t.sign * (get(t.key, p) ?? 0), 0)
        cells[p] = { value, kind: 'derived', source: null, why: spec.of.length ? `${target.why} less ${parts}` : target.why }
        return value
      }
      const found = periods.map((_, p) => plugAt(p))
      // Kept only where some period needs it (then a period that needs nothing shows 0).
      if (!found.some((v) => v !== null && Math.abs(v) >= TOLERANCE)) periods.forEach((_, p) => (cells[p] = emptyCell()))
      else found.forEach((v, p) => {
        if (v !== null && Math.abs(v) < TOLERANCE) cells[p] = { value: 0, kind: 'derived', source: null, why: `the lines above already add up to ${spec.what}` }
      })
      values.set(spec.key, cells.map((c) => c.value))
      rows.push({ key: spec.key, label: spec.label, type: 'derived', section, unit: 'money', cells })
      continue
    }
    // total: a formula over its lines when they make the total (the filer's reported total, tied by
    // a derived line, or every line reported); the reported total typed in when its lines are missing.
    const own = (p: number) => (spec.reported ? lines[spec.reported]?.[p] ?? null : null)
    const allPlus = spec.terms.every((t) => t.sign === 1)
    periods.forEach((_, p) => {
      let terms = spec.terms
      if (get(terms[0].key, p) === null) {
        if (spec.fallbackBase && get(spec.fallbackBase, p) !== null) terms = [{ key: spec.fallbackBase, sign: 1 }, ...terms.slice(1)]
        // A sum can start from any of its lines when the first is one the filer never reports.
        else if (allPlus && !present(terms[0].key)) terms = terms.filter((t) => present(t.key) || get(t.key, p) !== null)
      }
      const base = terms.length ? get(terms[0].key, p) : null
      const complete = base !== null && (spec.require ?? []).every((key) => get(key, p) !== null) && (own(p)
        ? terms.every((t) => usable(t.key, p))
        : terms.every((t) => PLUG_KEYS.has(t.key) || get(t.key, p) !== null))
      if (complete) {
        cells[p] = { value: terms.reduce((n, t) => n + t.sign * (get(t.key, p) ?? 0), 0), kind: 'formula', source: own(p), why: null, terms }
        return
      }
      const reportedTotal = own(p)
      if (reportedTotal) cells[p] = { value: reportedTotal.value, kind: 'reported', source: reportedTotal, why: 'reported total (its lines are missing)' }
    })
    values.set(spec.key, cells.map((c) => c.value))
    rows.push({ key: spec.key, label: spec.label, type: 'total', section, unit: 'money', cells, reportedAs: spec.reported })
  }

  // Only the statements asked for; drop empty lines, then headings and blanks with nothing under them.
  const kept = rows.filter((r) => wanted.has(r.section) && (r.type === 'heading' || r.type === 'blank' || r.cells.some((c) => c.value !== null)))
  const keptKeys = new Set(kept.map((r) => r.key))
  for (const r of kept) for (const c of r.cells) if (c.terms) c.terms = c.terms.filter((t) => keptKeys.has(t.key))
  const out = kept.filter((r, i) => {
    if (r.type !== 'heading') return true
    for (let j = i + 1; j < kept.length && kept[j].section === r.section; j++) if (kept[j].type !== 'blank') return true
    return false
  }).filter((r, i, list) => r.type !== 'blank' || (i > 0 && list[i - 1].type !== 'blank' && list[i - 1].type !== 'heading' && i < list.length - 1))

  if (data.dropped) warnings.push(`${data.dropped.toLocaleString('en-US')} malformed facts were left out by the server.`)
  const restated = Object.values(lines).flat().filter((v) => v?.restated).length
  if (restated) warnings.push(`${restated} figure${restated === 1 ? ' was' : 's were'} restated in a later filing; the latest filing's value is used.`)
  return { company: { cik: data.cik, ticker: data.ticker, name: data.name }, taxonomy, currency, frequency: options.frequency, periods, rows: out, lines, warnings }
}

/** Short names of rows for "derived" explanations. */
const LABEL_OF: Record<string, string> = {
  cash: 'cash', receivables: 'receivables', inventory: 'inventory', currentAssets: 'total current assets', ppe: 'PP&E',
  payables: 'payables', currentLiabilities: 'total current liabilities', longTermDebt: 'long-term debt',
  shareCapital: 'share capital', retainedEarnings: 'retained earnings', totalLiabilities: 'total liabilities', equity: 'total equity',
  cfNetIncome: 'net income', da: 'D&A', capex: 'capital expenditure', dividends: 'dividends', operatingIncome: 'operating income',
  interest: 'interest expense', pretax: 'pre-tax income', tax: 'income tax',
}
