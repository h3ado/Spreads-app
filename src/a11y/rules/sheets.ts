/**
 * Sheet-level tips.
 *
 * Default sheet names (Excel: Tip): a screen reader announces the sheet name when
 * moving between sheets, so "Sheet2" says nothing. Only reported when the workbook
 * has more than one sheet: in a one-sheet workbook the name is never needed to
 * find your way, and a blank new workbook should read "Good to go".
 *
 * Empty sheets (Tip, not an Excel rule): blank sheets in a workbook with other
 * sheets make a reader page through nothing; delete or hide them.
 */
import type { A11yIssue } from '../model'
import { type A11ySnapshot, contextOf } from './context'

const DEFAULT_NAME = /^(sheet|tabelle|feuil|hoja|foglio|planilha|blad)\s*\d+$/i

export function isDefaultSheetName(name: string): boolean {
  return DEFAULT_NAME.test(name.trim())
}

export function sheetNameRule(snapshot: A11ySnapshot): A11yIssue[] {
  const ctx = contextOf(snapshot)
  const visible = ctx.sheets.filter((s) => !s.hidden)
  if (visible.length < 2) return []
  return visible.filter((sheet) => isDefaultSheetName(sheet.name) && ctx.hasContent(sheet)).map((sheet) => ({
    id: `sheet-name:${sheet.id}`,
    rule: 'sheet-name' as const,
    severity: 'tip' as const,
    sheetId: sheet.id,
    target: sheet.name,
    message: `Sheet "${sheet.name}" has a default name.`,
    howToFix: 'Rename the sheet to say what it holds ("Q1 sales", "Assumptions").',
    fix: { kind: 'renameSheet' as const },
  }))
}

export function emptySheetRule(snapshot: A11ySnapshot): A11yIssue[] {
  const ctx = contextOf(snapshot)
  const visible = ctx.sheets.filter((s) => !s.hidden)
  if (visible.length < 2) return []
  return visible.filter((sheet) => !ctx.hasContent(sheet)).map((sheet) => ({
    id: `empty-sheet:${sheet.id}`,
    rule: 'empty-sheet' as const,
    severity: 'tip' as const,
    sheetId: sheet.id,
    target: sheet.name,
    message: `Sheet "${sheet.name}" is empty.`,
    howToFix: 'Delete the sheet, or hide it if it is kept for later.',
  }))
}
