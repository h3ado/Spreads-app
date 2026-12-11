/**
 * Spreadsheet tests: rules a workbook should keep satisfying ("totals tie",
 * "no errors in the model", "rates between 0 and 1"...), run on every
 * recalculation. Kept in the `SHEET_CHECKS_PLUGIN` resource:
 *
 * { version: 1, rules: CheckRule[] }
 *
 * References are A1 text, optionally with a sheet (`Model!B2:B10`); without a
 * sheet they mean the rule's own sheet (`sheetId`). They are kept as typed and
 * do not follow inserted rows or columns. Pure: no engine, no DOM.
 */

export const CHECKS_RESOURCE = 'SHEET_CHECKS_PLUGIN'

export type CheckKind =
  /** Each cell of `range` equals the matching cell of `other` (a range of the same size, one cell, or a number), within `tolerance`. */
  | 'equals'
  /** SUM(`range`) equals `expected` or the value of the cell `other`, within `tolerance`. */
  | 'sum'
  /** Every number in `range` is between `min` and `max` (either may be left out); text fails, blanks pass. */
  | 'between'
  /** No cell of `range` holds an error value. */
  | 'noErrors'
  /** No cell of `range` is blank. */
  | 'notBlank'
  /** No value appears twice in `range` (blanks ignored; text compared without case). */
  | 'unique'
  /** `formula` evaluates to TRUE (or a non-zero number), calculated by the formula engine on the rule's sheet. */
  | 'formula'

export const CHECK_KINDS: Array<{ kind: CheckKind; label: string }> = [
  { kind: 'equals', label: 'A equals B' },
  { kind: 'sum', label: 'Range sums to' },
  { kind: 'between', label: 'Values between' },
  { kind: 'noErrors', label: 'No errors in range' },
  { kind: 'notBlank', label: 'Not blank' },
  { kind: 'unique', label: 'Unique values' },
  { kind: 'formula', label: 'Custom formula is TRUE' },
]

export type Severity = 'error' | 'warning'

export interface CheckRule {
  id: string
  name: string
  kind: CheckKind
  severity: Severity
  /** Shown with a failure, instead of the generated description. */
  message?: string
  /** Off rules are kept but not run. Default on. */
  enabled?: boolean
  /** Sheet that unqualified references (and a custom formula) belong to. */
  sheetId: string
  /** The cells the rule is about (and the cells marked when it fails). For `formula`: optional cells to mark. */
  range?: string
  /** `equals`: B. `sum`: the cell holding the expected total. */
  other?: string
  /** `equals` with a number for B, `sum` with a fixed total. */
  expected?: number
  /** Allowed absolute difference for `equals` and `sum`. Default 0 (with float noise of 1e-9 allowed). */
  tolerance?: number
  min?: number
  max?: number
  /** `formula`: with or without the leading "=". */
  formula?: string
}

export interface ChecksState {
  version: 1
  rules: CheckRule[]
}

export const emptyChecks = (): ChecksState => ({ version: 1, rules: [] })

const KINDS = new Set(CHECK_KINDS.map((k) => k.kind))

export function readChecks(value: unknown): ChecksState {
  const raw = value as Partial<ChecksState> | null
  if (!raw || !Array.isArray(raw.rules)) return emptyChecks()
  const rules: CheckRule[] = []
  for (const rule of raw.rules) {
    if (!rule || typeof rule !== 'object' || !KINDS.has(rule.kind) || typeof rule.sheetId !== 'string') continue
    const number = (v: unknown) => (typeof v === 'number' && Number.isFinite(v) ? v : undefined)
    const text = (v: unknown) => (typeof v === 'string' && v.trim() ? v.trim() : undefined)
    const clean: CheckRule = {
      id: text(rule.id) ?? `check-${rules.length + 1}`,
      name: text(rule.name) ?? CHECK_KINDS.find((k) => k.kind === rule.kind)!.label,
      kind: rule.kind,
      severity: rule.severity === 'warning' ? 'warning' : 'error',
      sheetId: rule.sheetId,
    }
    const optional: Partial<CheckRule> = {
      message: text(rule.message), range: text(rule.range), other: text(rule.other), formula: text(rule.formula),
      expected: number(rule.expected), tolerance: number(rule.tolerance), min: number(rule.min), max: number(rule.max),
      enabled: rule.enabled === false ? false : undefined,
    }
    for (const [key, value] of Object.entries(optional)) if (value !== undefined) (clean as unknown as Record<string, unknown>)[key] = value
    rules.push(clean)
  }
  return { version: 1, rules }
}

export type CheckStatus = 'pass' | 'fail' | 'invalid' | 'off'

export interface FailingCell {
  sheetId: string
  row: number
  column: number
}

export interface CheckResult {
  id: string
  name: string
  kind: CheckKind
  severity: Severity
  status: CheckStatus
  /** What failed (or why the rule cannot run), in words. */
  detail: string
  /** Cells to mark (cut at a limit). */
  cells: FailingCell[]
  /** How many cells failed (exact). */
  failed: number
}

export interface ChecksSummary {
  passed: number
  failed: number
  /** Failures with severity "error" / "warning". */
  errors: number
  warnings: number
  invalid: number
  results: CheckResult[]
  /** When the results were worked out. */
  at: number
  elapsedMs: number
}
