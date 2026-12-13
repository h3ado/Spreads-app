/**
 * Accessibility checker: the issue model shared by the pure rules (rules/), the
 * runner and the panel. Kept free of Univer imports so the rules run headless.
 */
import type { CellRange } from '../io/a1'

export type Severity = 'error' | 'warning' | 'tip'

/** One rule per kind of problem; the labels follow Excel's Accessibility pane where Excel has the rule. */
export type RuleId =
  | 'alt-text'
  | 'table-header'
  | 'merged-cells'
  | 'contrast'
  | 'link-text'
  | 'table-blank'
  | 'color-only'
  | 'sheet-name'
  | 'empty-sheet'

export const RULES: Record<RuleId, { title: string; severity: Severity; excel: string | null }> = {
  'alt-text': { title: 'Missing alternative text', severity: 'error', excel: 'Missing alternative text' },
  'table-header': { title: 'Missing table header', severity: 'error', excel: 'Missing table header' },
  'merged-cells': { title: 'Merged cells', severity: 'warning', excel: 'Merged cells' },
  contrast: { title: 'Hard-to-read text contrast', severity: 'warning', excel: 'Hard-to-read text contrast' },
  'link-text': { title: 'Unclear hyperlink text', severity: 'warning', excel: 'Unclear link text' },
  'table-blank': { title: 'Blank table rows or columns', severity: 'warning', excel: 'Blank table rows or columns' },
  'color-only': { title: 'Colour used as the only signal', severity: 'tip', excel: null },
  'sheet-name': { title: 'Default sheet names', severity: 'tip', excel: 'Default sheet names' },
  'empty-sheet': { title: 'Empty sheets', severity: 'tip', excel: null },
}

/** What kind of floating object an alt-text issue is about. */
export type ObjectKind = 'picture' | 'chart' | 'shape' | 'slicer' | 'linked picture'

/** A change the panel can make for the user (each is one undo step). */
export type QuickFix =
  | { kind: 'altText'; objectKind: ObjectKind }
  | { kind: 'unmerge' }
  | { kind: 'renameSheet' }
  | { kind: 'fontColor'; color: string }

export interface A11yIssue {
  /** Stable while the problem is unchanged (rule + place), so the panel can keep a row open across re-runs. */
  id: string
  rule: RuleId
  severity: Severity
  sheetId: string
  range?: CellRange
  objectId?: string
  /** Short description of the place: "Picture 1", "B3:D3", "Table1". */
  target: string
  message: string
  howToFix: string
  fix?: QuickFix
}

export interface A11yResult {
  issues: A11yIssue[]
  errors: number
  warnings: number
  tips: number
  /** Set when a sheet was too large to scan every cell (the rules stop after a cell budget). */
  truncated: boolean
  at: number
  elapsedMs: number
}

export const SEVERITY_ORDER: Severity[] = ['error', 'warning', 'tip']

export function summarize(issues: A11yIssue[], truncated: boolean, elapsedMs: number): A11yResult {
  return {
    issues,
    errors: issues.filter((i) => i.severity === 'error').length,
    warnings: issues.filter((i) => i.severity === 'warning').length,
    tips: issues.filter((i) => i.severity === 'tip').length,
    truncated,
    at: Date.now(),
    elapsedMs,
  }
}

/** Excel's status-bar wording: errors or warnings mean "Investigate"; tips alone are still "Good to go". */
export function statusText(result: Pick<A11yResult, 'errors' | 'warnings'> | null): string {
  if (!result) return 'Accessibility: Checking…'
  return result.errors || result.warnings ? 'Accessibility: Investigate' : 'Accessibility: Good to go'
}
