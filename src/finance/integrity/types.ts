/**
 * Model integrity checks: the shared types. The checks are pure functions over a
 * read-only view of a workbook (`IntegrityWorkbook`): cells with their formula text,
 * value and number format, defined names, timelines, the iterative-calculation switch
 * and the circular references the engine reported. ./view.ts builds one from Univer;
 * ./plain.ts builds one from plain objects (tests, benchmarks).
 */
import type { Period } from '../timeline/periods'
import type { Periodicity } from '../timeline/model'

export type IntegrityValue = number | string | boolean | null

export interface IntegrityCell {
  /** Calculated or typed value; null when empty. */
  v: IntegrityValue
  /** Formula text with its `=`, or null. */
  f: string | null
  /** Number format pattern, or null for General. */
  fmt: string | null
}

export interface IntegritySheet {
  id: string
  name: string
  /** Last used row and column (0-based, inclusive); -1 when the sheet is empty. */
  lastRow: number
  lastColumn: number
  cell(row: number, column: number): IntegrityCell | null
  /** Every non-empty cell, row by row (left to right within a row). */
  forEach(visit: (row: number, column: number, cell: IntegrityCell) => void): void
  /** Formula cells `[row, column]`, row by row. */
  formulas: ReadonlyArray<readonly [number, number]>
}

export interface IntegrityName {
  name: string
  /** What the name refers to, as typed (`Sheet1!$B$2`, `=0.2`). */
  ref: string
}

export interface IntegrityTimeline {
  name: string
  sheetId: string
  /** First row of the header block and the first row below it. */
  headerRow: number
  firstFreeRow: number
  periodicity: Periodicity
  /** Sheet column per period and the period itself, in order. */
  columns: readonly number[]
  periods: readonly Period[]
  forecastColumns: readonly number[]
}

export interface IntegrityCellRef {
  sheetId: string
  row: number
  column: number
}

export interface IntegrityWorkbook {
  sheets: readonly IntegritySheet[]
  names: readonly IntegrityName[]
  timelines: readonly IntegrityTimeline[]
  /** Workbook calculation settings: iterative calculation on. */
  iterative: boolean
  /** Cells in circular references as the engine last reported them (may be empty with iteration on). */
  circular: readonly IntegrityCellRef[]
  /** True when reading stopped at the formula cap: findings cover only part of the workbook. */
  truncated?: boolean
}

// ------------------------------------------------------------------- rules

export const INTEGRITY_RULES = [
  'forecast-hardcode',
  'unit-mismatch',
  'sign-convention',
  'totals-tie',
  'circular-no-breaker',
  'inconsistent-periodicity',
  'block-checks',
  'portfolio-checks',
] as const

export type IntegrityRuleId = typeof INTEGRITY_RULES[number]
export type IntegritySeverity = 'error' | 'warning' | 'info'
export const INTEGRITY_SEVERITIES: readonly IntegritySeverity[] = ['error', 'warning', 'info']

export const INTEGRITY_RULE_INFO: Record<IntegrityRuleId, { label: string; severity: IntegritySeverity; description: string }> = {
  'forecast-hardcode': {
    label: 'Typed number in a forecast',
    severity: 'warning',
    description: 'A plain number in a forecast column of a row whose other forecast cells are formulas.',
  },
  'unit-mismatch': {
    label: 'Units or scale mixed',
    severity: 'warning',
    description: 'Thousands and millions mixed: a block\'s stated unit against its number formats or magnitudes, or a formula adding cells of differently stated units.',
  },
  'sign-convention': {
    label: 'Sign convention',
    severity: 'warning',
    description: 'Costs entered negative in one place and positive in another, or a negative cost subtracted again (a double negative).',
  },
  'totals-tie': {
    label: 'Totals and checks that don\'t tie',
    severity: 'error',
    description: 'Totals that differ from the sum of their parts, typed-in totals, a balance sheet that does not balance, cash that differs from the cash flow\'s ending cash.',
  },
  'circular-no-breaker': {
    label: 'Circularity without a breaker',
    severity: 'warning',
    description: 'Iterative calculation or a circular reference with no 0/1 switch to break the loop.',
  },
  'inconsistent-periodicity': {
    label: 'Period mix-up in a total',
    severity: 'warning',
    description: 'A total over period columns that mixes months and quarters, or skips or repeats a period of the year.',
  },
  'block-checks': {
    label: 'Consolidation and schedule checks',
    severity: 'error',
    description: 'Check rows of the consolidation and schedule blocks: the group balance sheet balances, eliminations net to zero, intercompany mismatches within the tolerance, schedules that tie.',
  },
  'portfolio-checks': {
    label: 'Portfolio checks',
    severity: 'error',
    description: 'A portfolio tracker\'s weights that do not add to 100%, a totals row that does not tie to its rows, or a lot that sells more than is held.',
  },
}

export interface IntegrityEdit {
  sheetId: string
  row: number
  column: number
  /** A formula (with `=`), a number or text to write. */
  value: string | number
}

export interface IntegrityFix {
  /** Button text: "Use =SUM(C3:C7)". */
  label: string
  edits: IntegrityEdit[]
  /** Defined names to add (`CircBreaker` → `Sheet1!$B$20`). */
  names?: Array<{ name: string; ref: string }>
}

export interface IntegrityFinding {
  rule: IntegrityRuleId
  severity: IntegritySeverity
  /** Stable id for ignoring: `rule|sheetId|row,column`. */
  id: string
  /** Main cell (the one to select). */
  sheetId: string
  row: number
  column: number
  /** Other cells involved (parts of a total, the other block…), at most a few. */
  cells: IntegrityCellRef[]
  /** One line, plain text, saying what is wrong and why it was flagged. */
  message: string
  fix?: IntegrityFix
}

export interface IntegrityRuleSetting {
  enabled: boolean
  severity: IntegritySeverity
}

export interface IntegritySettings {
  version: 1
  rules: Partial<Record<IntegrityRuleId, IntegrityRuleSetting>>
  /** Finding ids (`rule|sheetId|row,column`) the user chose to ignore. */
  ignored: string[]
}

export const emptyIntegritySettings = (): IntegritySettings => ({ version: 1, rules: {}, ignored: [] })

export const integrityFindingId = (rule: string, sheetId: string, row: number, column: number): string => `${rule}|${sheetId}|${row},${column}`

export interface IntegrityResult {
  findings: IntegrityFinding[]
  /** Findings hidden because they are ignored. */
  ignored: number
  counts: Record<IntegritySeverity, number>
  formulas: number
  truncated: boolean
  ms: number
}

export interface IntegrityCheckRequest {
  unitId: string
  settings?: IntegritySettings | null
  /** Circular references as the UI thread's engine reported them. */
  circular?: IntegrityCellRef[]
  /** The workbook's iterative-calculation switch, as the UI thread reads it. */
  iterative?: boolean
  sheetIds?: string[]
  rules?: IntegrityRuleId[]
  /** Formula cells read at most (default 50,000). */
  maxFormulas?: number
  includeIgnored?: boolean
}
