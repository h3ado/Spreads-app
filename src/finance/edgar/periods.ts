/**
 * Which periods an EDGAR import shows and which fact answers each one (pure).
 *
 * EDGAR's `fy`/`fp` describe the FILING a fact came from, not the fact's own period (a 10-K for
 * FY2024 also reports FY2023 and FY2022), so periods are identified by their dates:
 *
 * - Annual: durations of 350–380 days from annual reports (10-K, 20-F, 40-F and their
 *   amendments); a balance is the instant at a fiscal year end.
 * - Quarterly: durations of 80–100 days; a quarter missing as such is derived from year-to-date
 *   figures (10-Q cash flows are year to date: Q2 = H1 − Q1) and Q4 = FY − 9M YTD, or
 *   FY − (Q1 + Q2 + Q3). Derived values say so. Per-share and share counts are never derived (they
 *   do not add up); balances are the instant at the quarter end (Q4: the 10-K's year end).
 * - Restatements: when several facts answer the same period, the one filed last wins (an
 *   amendment on the same day wins over the original); earlier different values make it
 *   "restated".
 * - Fiscal-year labels: each annual filing's own period (the latest it reports) gives the offset
 *   between the filing's `fy` and the calendar year its period ends in (a January year end may be
 *   called either year); every period is labelled with that offset.
 */
import type { Fact, Frequency, LineKind } from './types'

export const ANNUAL_FORMS = /^(10-K|10-KT|10-K405|20-F|40-F)(\/A)?$/
const DAY = 86_400_000

export const dayOf = (iso: string): number => Math.round(Date.parse(`${iso}T00:00:00Z`) / DAY)
export const isoOf = (day: number): string => new Date(day * DAY).toISOString().slice(0, 10)
export const daysBetween = (start: string, end: string): number => dayOf(end) - dayOf(start) + 1
const isAnnualDuration = (f: Fact) => !!f.start && daysBetween(f.start, f.end) >= 350 && daysBetween(f.start, f.end) <= 380
const isQuarterDuration = (f: Fact) => !!f.start && daysBetween(f.start, f.end) >= 80 && daysBetween(f.start, f.end) <= 100

export interface Period {
  /** The period's end date: also its key. */
  end: string
  /** Start date (null for a fiscal year known only from balances). */
  start: string | null
  fiscalYear: number
  /** 1–4 for quarters, null for years. */
  quarter: number | null
  /** `FY2024`, `Q1 FY2024`. */
  label: string
}

/** The value a fact (or a derivation) gives a line in one period. */
export interface PeriodValue {
  value: number
  /** `us-gaap:Revenues`; a derived value names what it came from. */
  concept: string
  /** Accession number of the filing (the latest one used, for a derived value). */
  accn: string
  form: string
  filed: string
  /** How a derived value was worked out, or null for a reported one. */
  derived: string | null
  /** An earlier filing reported a different value for the same period. */
  restated: { value: number; accn: string } | null
}

/** All facts of the concepts of the import, by `taxonomy:Concept`, in one unit each (chosen by the caller). */
export type FactsByConcept = Map<string, Fact[]>

/** The fact filed last (an amendment wins a tie), and whether an earlier one differed. */
export function latest(facts: Fact[]): { fact: Fact; restated: { value: number; accn: string } | null } | null {
  if (!facts.length) return null
  const sorted = [...facts].sort((a, b) => a.filed.localeCompare(b.filed) || Number(a.form.endsWith('/A')) - Number(b.form.endsWith('/A')) || a.accn.localeCompare(b.accn))
  const fact = sorted[sorted.length - 1]
  const earlier = sorted.slice(0, -1).reverse().find((f) => Math.abs(f.val - fact.val) > Math.max(1e-9, Math.abs(fact.val) * 1e-12))
  return { fact, restated: earlier ? { value: earlier.val, accn: earlier.accn } : null }
}

// ------------------------------------------------------------------ the calendar

export interface Calendar {
  /** Fiscal years with known dates, oldest first (from annual durations, else annual balances). */
  years: Array<{ start: string | null; end: string; fiscalYear: number }>
  /** `fy` minus the calendar year of the period end, from annual filings' own periods. */
  offset: number
}

const yearOf = (iso: string) => Number(iso.slice(0, 4))

/** Annual periods and the fiscal-year labelling, from every fact of the import. */
export function calendarOf(all: Fact[]): Calendar {
  // The filing's own period: the latest end among its annual durations (else its instants).
  const byAccn = new Map<string, { fy: number | null; end: string }>()
  const fromInstants = new Map<string, { fy: number | null; end: string }>()
  for (const f of all) {
    if (!ANNUAL_FORMS.test(f.form) || f.fp !== 'FY') continue
    const into = f.start ? (isAnnualDuration(f) ? byAccn : null) : fromInstants
    const known = into?.get(f.accn)
    if (into && (!known || f.end > known.end)) into.set(f.accn, { fy: f.fy, end: f.end })
  }
  for (const [accn, own] of fromInstants) if (!byAccn.has(accn)) byAccn.set(accn, own)
  const votes = new Map<number, number>()
  for (const { fy, end } of byAccn.values()) if (fy !== null) votes.set(fy - yearOf(end), (votes.get(fy - yearOf(end)) ?? 0) + 1)
  let offset = 0
  let best = 0
  for (const [o, n] of votes) if (n > best || (n === best && Math.abs(o) < Math.abs(offset))) [offset, best] = [o, n]

  const ends = new Map<string, string | null>()
  for (const f of all) {
    if (!ANNUAL_FORMS.test(f.form) || !isAnnualDuration(f)) continue
    if (!ends.has(f.end)) ends.set(f.end, f.start!)
  }
  if (!ends.size) {
    for (const f of all) if (!f.start && ANNUAL_FORMS.test(f.form) && f.fp === 'FY' && !ends.has(f.end)) ends.set(f.end, null)
  }
  // Two year ends a few days apart are the same fiscal year reported twice (keep the later).
  const sorted = [...ends.entries()].sort((a, b) => a[0].localeCompare(b[0]))
  const years: Calendar['years'] = []
  for (const [end, start] of sorted) {
    const last = years[years.length - 1]
    if (last && dayOf(end) - dayOf(last.end) < 300) {
      years[years.length - 1] = { start: last.start ?? start, end, fiscalYear: yearOf(end) + offset }
      continue
    }
    years.push({ start, end, fiscalYear: yearOf(end) + offset })
  }
  return { years, offset }
}

/** Fiscal years extended a year before the first and after the last (for quarters outside them). */
function fiscalYearsAround(calendar: Calendar, until: string): Array<{ start: string; end: string; fiscalYear: number; known: boolean }> {
  const known = calendar.years.filter((y) => y.start).map((y) => ({ start: y.start!, end: y.end, fiscalYear: y.fiscalYear, known: true }))
  if (!known.length) return []
  const shift = (iso: string, years: number) => `${String(yearOf(iso) + years).padStart(4, '0')}${iso.slice(4)}`.replace(/-02-29$/, '-02-28')
  const out = [{ start: shift(known[0].start, -1), end: isoOf(dayOf(known[0].start) - 1), fiscalYear: known[0].fiscalYear - 1, known: false }, ...known]
  while (out[out.length - 1].end < until) {
    const last = out[out.length - 1]
    out.push({ start: isoOf(dayOf(last.end) + 1), end: shift(last.end, 1), fiscalYear: last.fiscalYear + 1, known: false })
  }
  return out
}

// ------------------------------------------------------------------ periods

/**
 * The periods to show: the newest `count` of the frequency, oldest first. Quarters come from
 * quarter-long durations, year-to-date ends and fiscal year ends.
 */
export function selectPeriods(all: Fact[], calendar: Calendar, frequency: Frequency, count: number): Period[] {
  if (frequency === 'annual') {
    const years = calendar.years.map((y) => ({ end: y.end, start: y.start, fiscalYear: y.fiscalYear, quarter: null, label: `FY${y.fiscalYear}` }))
    return years.slice(-count)
  }
  const flows = all.filter((f) => !!f.start)
  const latestEnd = flows.reduce((m, f) => (f.end > m ? f.end : m), '')
  const fiscalYears = fiscalYearsAround(calendar, latestEnd)
  const quarterStarts = new Map<string, string>()
  for (const f of flows) if (isQuarterDuration(f) && !quarterStarts.has(f.end)) quarterStarts.set(f.end, f.start!)
  // Ends that close a quarter: quarter durations, year-to-date durations from a fiscal year start, fiscal year ends.
  const ends = new Set<string>(quarterStarts.keys())
  const fyStarts = new Set(fiscalYears.map((y) => y.start))
  for (const f of flows) if (fyStarts.has(f.start!) && daysBetween(f.start!, f.end) >= 80 && daysBetween(f.start!, f.end) <= 380) ends.add(f.end)
  for (const y of calendar.years) if (y.start) ends.add(y.end)
  const periods: Period[] = []
  for (const y of fiscalYears) {
    const inYear = [...ends].filter((e) => e >= y.start && e <= y.end).sort()
    let previous = isoOf(dayOf(y.start) - 1)
    let n = 0
    for (const end of inYear) {
      const start = quarterStarts.get(end) ?? isoOf(dayOf(previous) + 1)
      const days = daysBetween(start, end)
      if (days < 80 || days > 100) {
        previous = end
        continue
      }
      n = Math.min(4, Math.max(n + 1, Math.round(daysBetween(y.start, end) / 91.3)))
      periods.push({ end, start, fiscalYear: y.fiscalYear, quarter: n, label: `Q${n} FY${y.fiscalYear}` })
      previous = end
    }
  }
  return periods.slice(-count)
}

// ------------------------------------------------------------------ values

const describe = (f: Fact, concept: string, restated: { value: number; accn: string } | null, derived: string | null = null): PeriodValue =>
  ({ value: f.val, concept, accn: f.accn, form: f.form, filed: f.filed, derived, restated })

/**
 * The value of one concept (its facts in one unit) for each period, or null. `kind` decides how a
 * period is matched; flows in quarterly periods may be derived from year-to-date figures.
 */
export function conceptValues(facts: Fact[], concept: string, kind: LineKind, periods: Period[], calendar: Calendar, frequency: Frequency): Array<PeriodValue | null> {
  if (kind === 'instant') {
    return periods.map((p) => {
      const pick = latest(facts.filter((f) => !f.start && f.end === p.end))
      return pick ? describe(pick.fact, concept, pick.restated) : null
    })
  }
  if (kind === 'cover') {
    // A cover-page figure is dated a few weeks after the period it belongs to (before the next one).
    return periods.map((p, i) => {
      const next = periods[i + 1]?.end
      const limit = isoOf(dayOf(p.end) + (frequency === 'annual' ? 120 : 60))
      const candidates = facts.filter((f) => !f.start && f.end > p.end && f.end <= limit && (!next || f.end <= next))
      if (!candidates.length) return null
      const first = candidates.reduce((m, f) => (f.end < m ? f.end : m), candidates[0].end)
      const pick = latest(candidates.filter((f) => f.end === first))
      return pick ? describe(pick.fact, concept, pick.restated) : null
    })
  }
  const durations = facts.filter((f) => !!f.start)
  const exact = (start: string, end: string) => latest(durations.filter((f) => f.start === start && f.end === end))
  if (frequency === 'annual') {
    return periods.map((p) => {
      const pick = latest(durations.filter((f) => f.end === p.end && isAnnualDuration(f) && (!p.start || Math.abs(dayOf(f.start!) - dayOf(p.start)) <= 7)))
      return pick ? describe(pick.fact, concept, pick.restated) : null
    })
  }
  const derive = kind === 'flow'
  const latestEnd = durations.reduce((m, f) => (f.end > m ? f.end : m), periods[periods.length - 1]?.end ?? '')
  const fiscalYears = fiscalYearsAround(calendar, latestEnd)
  return periods.map((p) => {
    const direct = p.start ? exact(p.start, p.end) : null
    if (direct) return describe(direct.fact, concept, direct.restated)
    if (!derive || !p.start) return null
    const year = fiscalYears.find((y) => p.end >= y.start && p.end <= y.end)
    if (!year) return null
    const ytd = exact(year.start, p.end)
    if (!ytd) return null
    // What the year had before this quarter: a reported year-to-date figure, else the earlier quarters.
    const before = isoOf(dayOf(p.start) - 1)
    if (before < year.start) return null
    const prior = exact(year.start, before)
    const span = daysBetween(year.start, p.end) >= 350 ? 'FY' : `${Math.round(daysBetween(year.start, p.end) / 30.4)}M YTD`
    if (prior) {
      const months = Math.round(daysBetween(year.start, before) / 30.4)
      return { value: ytd.fact.val - prior.fact.val, concept, accn: ytd.fact.accn, form: ytd.fact.form, filed: ytd.fact.filed, derived: `${span} ${ytd.fact.accn} less ${months}M YTD ${prior.fact.accn}`, restated: null }
    }
    const earlier = periods.length ? quartersOf(durations, year.start, before) : null
    if (!earlier) return null
    const sum = earlier.reduce((n, q) => n + q.fact.val, 0)
    return { value: ytd.fact.val - sum, concept, accn: ytd.fact.accn, form: ytd.fact.form, filed: ytd.fact.filed, derived: `${span} ${ytd.fact.accn} less the ${earlier.length} earlier quarter${earlier.length === 1 ? '' : 's'} (${earlier.map((q) => q.fact.accn).join(', ')})`, restated: null }
  })
}

/** Reported quarters that exactly tile `from`..`to`, or null when they do not. */
function quartersOf(durations: Fact[], from: string, to: string): Array<{ fact: Fact }> | null {
  const out: Array<{ fact: Fact }> = []
  let cursor = from
  while (cursor <= to) {
    const candidates = durations.filter((f) => f.start === cursor && isQuarterDuration(f) && f.end <= to)
    const pick = latest(candidates.filter((f) => f.end === candidates.reduce((m, c) => (c.end > m ? c.end : m), '')))
    if (!pick) return null
    out.push({ fact: pick.fact })
    cursor = isoOf(dayOf(pick.fact.end) + 1)
    if (out.length > 4) return null
  }
  return cursor === isoOf(dayOf(to) + 1) ? out : null
}
