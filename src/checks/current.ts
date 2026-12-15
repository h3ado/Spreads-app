/**
 * The running app's spreadsheet tests, for code that must not load the
 * feature itself: scripts (`workbook.getTestResults()`) and the AI assistant
 * (`list_test_results`) read `checks.results()` through this.
 */
import { columnName } from '../io/a1'
import type { ChecksSummary } from './model'
import type { ChecksStore } from './store'

export interface ChecksApi {
  /** The latest results of the open workbook. */
  results(): ChecksSummary
  /** Runs every rule now. */
  runAll(): Promise<ChecksSummary | null>
  /** Calls `listener` whenever the results change (alerts follow tests through this). */
  subscribe?(listener: () => void): () => void
  /** The tests of a workbook (id and name), for pickers. */
  rules?(unitId: string): Array<{ id: string; name: string }>
}

let current: ChecksApi | null = null

export function setChecksApi(api: ChecksApi | null): void {
  current = api
}

/** Null before the app has started (or in a headless test without the feature). */
export function checksApi(): ChecksApi | null {
  return current
}

let store: ChecksStore | null = null

/** The rule store, for builders that add tests inside their own undo step (src/finance/templates). */
export function setChecksStore(next: ChecksStore | null): void {
  store = next
}

/** Null before the app has started (or in a headless test that has not set one). */
export function checksStore(): ChecksStore | null {
  return store
}

/** The results as plain data for scripts and the AI: one entry per rule, failing cells as A1 text. */
export function plainResults(summary: ChecksSummary, sheetName: (sheetId: string) => string) {
  return {
    passed: summary.passed,
    failed: summary.failed,
    errors: summary.errors,
    warnings: summary.warnings,
    invalid: summary.invalid,
    tests: summary.results.map((r) => ({
      name: r.name,
      kind: r.kind,
      severity: r.severity,
      status: r.status,
      detail: r.detail,
      failedCells: r.failed,
      cells: r.cells.slice(0, 50).map((c) => `${sheetName(c.sheetId)}!${columnName(c.column)}${c.row + 1}`),
    })),
  }
}
