/**
 * The formula lint rules by id: names for the Customise panel and their severity.
 * Tiny and dependency-free, because the settings (src/app/ui-settings.ts, in the
 * start-up bundle) and the Customise panel import it; the engine is ./engine.ts.
 */

export const LINT_RULES = [
  'unclosed',
  'unknown-function',
  'ref-error',
  'range-short',
  'mixed-anchor',
  'hardcoded-number',
  'sum-includes-total',
  'approx-lookup',
  'empty-ref',
  'forecast-break',
  'unit-mix',
  'double-negative',
] as const

export type LintRuleId = typeof LINT_RULES[number]
export type LintSeverity = 'info' | 'warning'

export const LINT_RULE_INFO: Record<LintRuleId, { label: string; hint: string; severity: LintSeverity }> = {
  unclosed: { label: 'Unclosed brackets and quotes', hint: 'A parenthesis or a text quote is not closed', severity: 'warning' },
  'unknown-function': { label: 'Unknown functions', hint: 'A function name this app does not know', severity: 'warning' },
  'ref-error': { label: '#REF! in a formula', hint: 'A reference that no longer exists', severity: 'warning' },
  'range-short': { label: 'Range shorter or longer than its neighbours', hint: 'SUM(B2:B9) where the formulas beside it use …:B10', severity: 'warning' },
  'mixed-anchor': { label: 'Anchoring ($) unlike its neighbours', hint: 'F1 where the formulas beside it use $F$1', severity: 'warning' },
  'hardcoded-number': { label: 'Number where neighbours use a cell', hint: '0.2 typed in where the formulas beside it use $F$1', severity: 'warning' },
  'sum-includes-total': { label: 'Sum includes itself or a subtotal', hint: 'Double counting or a circular reference', severity: 'warning' },
  'approx-lookup': { label: 'Approximate lookup on unsorted data', hint: 'VLOOKUP/HLOOKUP/MATCH without an exact-match argument', severity: 'warning' },
  'empty-ref': { label: 'Reference to an empty cell', hint: 'A single cell that holds nothing yet', severity: 'info' },
  'forecast-break': { label: 'Formula unlike the rest of the forecast', hint: 'In a timeline’s forecast columns (or under a 2026E / Forecast header), a formula (or typed number) unlike most of the row', severity: 'warning' },
  'unit-mix': { label: 'Thousands added to millions', hint: 'Adds cells whose blocks state different units ($000 and $m) without converting', severity: 'warning' },
  'double-negative': { label: 'Subtracting a negative cost', hint: 'Revenue − COGS where COGS is already entered negative', severity: 'warning' },
}

export const isLintRule = (value: unknown): value is LintRuleId => typeof value === 'string' && (LINT_RULES as readonly string[]).includes(value)
