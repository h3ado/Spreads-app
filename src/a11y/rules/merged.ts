/**
 * Merged cells (Excel: Warning). Screen readers lose their place in merged cells:
 * the column count changes from row to row and the merged area is read once.
 * Inside a table it also breaks the table's structure, so those say so.
 */
import { rangeName } from '../../io/a1'
import type { A11yIssue } from '../model'
import { type A11ySnapshot, contextOf } from './context'

const PER_SHEET = 200

export function mergedCellsRule(snapshot: A11ySnapshot): A11yIssue[] {
  const ctx = contextOf(snapshot)
  const issues: A11yIssue[] = []
  for (const sheet of ctx.sheets) {
    const tables = ctx.tables(sheet.id)
    for (const merge of (sheet.data.mergeData ?? []).slice(0, PER_SHEET)) {
      const range = { startRow: merge.startRow, endRow: merge.endRow, startColumn: merge.startColumn, endColumn: merge.endColumn }
      const table = tables.find((t) => range.startRow <= t.range.endRow && range.endRow >= t.range.startRow && range.startColumn <= t.range.endColumn && range.endColumn >= t.range.startColumn)
      issues.push({
        id: `merged-cells:${sheet.id}:${rangeName(range)}`,
        rule: 'merged-cells',
        severity: 'warning',
        sheetId: sheet.id,
        range,
        target: rangeName(range),
        message: table ? `Merged cells ${rangeName(range)} inside table "${table.name}".` : `Cells ${rangeName(range)} are merged.`,
        howToFix: 'Unmerge the cells. To centre a title over several columns, use Center Across Selection or put it in the first cell.',
        fix: { kind: 'unmerge' },
      })
    }
  }
  return issues
}
