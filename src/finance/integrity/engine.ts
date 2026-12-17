/**
 * Runs the integrity rules over a workbook view with the workbook's settings (rule on/off,
 * severity, ignored cells) and returns findings, most severe first. Pure and synchronous;
 * one rule failing never stops the others.
 */
import { createContext, type RawFinding } from './context'
import { blockChecks } from './rules/block-checks'
import { circularNoBreaker } from './rules/circular'
import { portfolioChecks } from './rules/portfolio'
import { forecastHardcode } from './rules/forecast-hardcode'
import { inconsistentPeriodicity } from './rules/periodicity'
import { signConvention } from './rules/sign-convention'
import { totalsTie } from './rules/totals-tie'
import { unitMismatch } from './rules/unit-mismatch'
import {
  INTEGRITY_RULE_INFO, INTEGRITY_RULES, integrityFindingId, type IntegrityFinding, type IntegrityResult, type IntegrityRuleId,
  type IntegritySettings, type IntegritySeverity, type IntegrityWorkbook,
} from './types'
import type { RuleContext } from './context'

export const RULE_FUNCTIONS: Record<IntegrityRuleId, (ctx: RuleContext) => void> = {
  'forecast-hardcode': forecastHardcode,
  'unit-mismatch': unitMismatch,
  'sign-convention': signConvention,
  'totals-tie': totalsTie,
  'circular-no-breaker': circularNoBreaker,
  'inconsistent-periodicity': inconsistentPeriodicity,
  'block-checks': blockChecks,
  'portfolio-checks': portfolioChecks,
}

/** Findings kept at most (the counts stop there too). */
export const MAX_FINDINGS = 2_000

const ORDER: Record<IntegritySeverity, number> = { error: 0, warning: 1, info: 2 }
const lower = (severity: IntegritySeverity): IntegritySeverity => (severity === 'error' ? 'warning' : 'info')

export function ruleSetting(settings: IntegritySettings | null | undefined, rule: IntegrityRuleId): { enabled: boolean; severity: IntegritySeverity } {
  const own = settings?.rules[rule]
  return { enabled: own?.enabled ?? true, severity: own?.severity ?? INTEGRITY_RULE_INFO[rule].severity }
}

export interface RunOptions {
  /** Only these rules (still subject to the settings). */
  rules?: readonly IntegrityRuleId[]
  /** Only findings on these sheets. */
  sheetIds?: readonly string[]
  /** Keep ignored findings in the list (marked by the caller from `settings.ignored`). */
  includeIgnored?: boolean
  now?: () => number
}

export function runIntegrity(workbook: IntegrityWorkbook, settings?: IntegritySettings | null, options: RunOptions = {}): IntegrityResult {
  const now = options.now ?? (() => (typeof performance !== 'undefined' ? performance.now() : Date.now()))
  const started = now()
  const ignored = new Set(settings?.ignored ?? [])
  const sheets = options.sheetIds ? new Set(options.sheetIds) : null
  const findings: IntegrityFinding[] = []
  const seen = new Set<string>()
  let ignoredCount = 0
  let full = false
  let current: { rule: IntegrityRuleId; severity: IntegritySeverity } = { rule: 'forecast-hardcode', severity: 'warning' }
  const add = (raw: RawFinding) => {
    if (full || (sheets && !sheets.has(raw.sheetId))) return
    const id = integrityFindingId(raw.rule, raw.sheetId, raw.row, raw.column)
    if (seen.has(id)) return
    seen.add(id)
    if (ignored.has(id)) {
      ignoredCount++
      if (!options.includeIgnored) return
    }
    findings.push({
      rule: raw.rule,
      severity: raw.minor ? lower(current.severity) : current.severity,
      id,
      sheetId: raw.sheetId,
      row: raw.row,
      column: raw.column,
      cells: (raw.cells ?? []).slice(0, 6),
      message: raw.message,
      ...(raw.fix ? { fix: raw.fix } : {}),
    })
    if (findings.length >= MAX_FINDINGS) full = true
  }
  const ctx = createContext(workbook, add)
  let formulas = 0
  for (const sheet of workbook.sheets) formulas += sheet.formulas.length
  for (const rule of INTEGRITY_RULES) {
    if (options.rules && !options.rules.includes(rule)) continue
    const setting = ruleSetting(settings, rule)
    if (!setting.enabled) continue
    current = { rule, severity: setting.severity }
    try {
      RULE_FUNCTIONS[rule](ctx)
    } catch (error) {
      // A rule that trips over an odd workbook costs its own findings only.
      if (typeof console !== 'undefined') console.warn(`[integrity] ${rule} failed:`, error)
    }
    if (full) break
  }
  findings.sort((a, b) => ORDER[a.severity] - ORDER[b.severity] || a.sheetId.localeCompare(b.sheetId) || a.row - b.row || a.column - b.column)
  const counts: Record<IntegritySeverity, number> = { error: 0, warning: 0, info: 0 }
  for (const f of findings) if (!ignored.has(f.id)) counts[f.severity]++
  return { findings, ignored: ignoredCount, counts, formulas, truncated: full || !!workbook.truncated, ms: now() - started }
}
