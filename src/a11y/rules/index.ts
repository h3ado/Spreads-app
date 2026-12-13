/**
 * Every accessibility rule, in the order the panel lists them. Each is a pure
 * function of a plain workbook snapshot (see context.ts).
 */
import { type A11yIssue, type A11yResult, type RuleId, SEVERITY_ORDER, summarize } from '../model'
import { altTextRule } from './alt-text'
import { colorOnlyRule } from './color-only'
import { type A11ySnapshot, contextOf } from './context'
import { contrastRule } from './contrast'
import { linkTextRule } from './links'
import { mergedCellsRule } from './merged'
import { emptySheetRule, sheetNameRule } from './sheets'
import { tableBlankRule, tableHeaderRule } from './tables'

export type Rule = (snapshot: A11ySnapshot) => A11yIssue[]

export const ALL_RULES: Record<RuleId, Rule> = {
  'alt-text': altTextRule,
  'table-header': tableHeaderRule,
  'merged-cells': mergedCellsRule,
  contrast: contrastRule,
  'link-text': linkTextRule,
  'table-blank': tableBlankRule,
  'color-only': colorOnlyRule,
  'sheet-name': sheetNameRule,
  'empty-sheet': emptySheetRule,
}

/** Runs every rule over a snapshot; issues come sorted by severity, then sheet order. */
export function checkWorkbook(snapshot: A11ySnapshot): A11yResult {
  const started = typeof performance !== 'undefined' ? performance.now() : Date.now()
  const ctx = contextOf(snapshot)
  const sheetIndex = new Map(ctx.sheets.map((s) => [s.id, s.index]))
  const issues: A11yIssue[] = []
  for (const rule of Object.values(ALL_RULES)) {
    try {
      issues.push(...rule(snapshot))
    } catch (error) {
      // One broken rule must not hide the others' results.
      console.warn('Accessibility rule failed', error)
    }
  }
  issues.sort((a, b) => SEVERITY_ORDER.indexOf(a.severity) - SEVERITY_ORDER.indexOf(b.severity) || (sheetIndex.get(a.sheetId) ?? 0) - (sheetIndex.get(b.sheetId) ?? 0))
  const ended = typeof performance !== 'undefined' ? performance.now() : Date.now()
  return summarize(issues, ctx.truncated, ended - started)
}

export type { A11ySnapshot } from './context'
