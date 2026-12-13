/**
 * Tables (Univer's SHEET_TABLE_PLUGIN, Excel ListObjects).
 *
 * Missing table header (Excel: Error): the header row is turned off, or header
 * cells are blank. A screen reader announces the header with every cell, so a
 * table without one reads as bare numbers.
 *
 * Blank table rows or columns (Excel: Warning): empty rows or columns inside a
 * table, usually spacing for looks; a screen reader reports the table ending there.
 */
import { columnName, rangeName } from '../../io/a1'
import type { A11yIssue } from '../model'
import { type A11ySnapshot, contextOf, isFilled } from './context'

export function tableHeaderRule(snapshot: A11ySnapshot): A11yIssue[] {
  const ctx = contextOf(snapshot)
  const issues: A11yIssue[] = []
  for (const sheet of ctx.sheets) {
    for (const table of ctx.tables(sheet.id)) {
      const { range } = table
      const name = table.name || 'Table'
      if (table.options?.showHeader === false) {
        issues.push({
          id: `table-header:${sheet.id}:${table.id}`,
          rule: 'table-header',
          severity: 'error',
          sheetId: sheet.id,
          range,
          target: name,
          message: `Table "${name}" has no header row.`,
          howToFix: 'Turn the header row on and give every column a short, unique name.',
        })
        continue
      }
      const blank: number[] = []
      for (let c = range.startColumn; c <= range.endColumn; c++) if (!isFilled(ctx.cell(sheet, range.startRow, c))) blank.push(c)
      if (blank.length) {
        const header = { startRow: range.startRow, endRow: range.startRow, startColumn: range.startColumn, endColumn: range.endColumn }
        issues.push({
          id: `table-header:${sheet.id}:${table.id}:blank`,
          rule: 'table-header',
          severity: 'error',
          sheetId: sheet.id,
          range: header,
          target: `${name} header`,
          message: `Table "${name}" has blank header cells (column${blank.length === 1 ? '' : 's'} ${blank.map(columnName).join(', ')}).`,
          howToFix: 'Type a short, unique name in every header cell so each column is announced with its name.',
        })
      }
    }
  }
  return issues
}

export function tableBlankRule(snapshot: A11ySnapshot): A11yIssue[] {
  const ctx = contextOf(snapshot)
  const issues: A11yIssue[] = []
  for (const sheet of ctx.sheets) {
    for (const table of ctx.tables(sheet.id)) {
      const { range } = table
      const name = table.name || 'Table'
      const first = table.options?.showHeader === false ? range.startRow : range.startRow + 1
      if (first > range.endRow) continue
      const filled = (r: number, c: number) => isFilled(ctx.cell(sheet, r, c))
      const rowBlank = (r: number) => { for (let c = range.startColumn; c <= range.endColumn; c++) if (filled(r, c)) return false; return true }
      const columnBlank = (c: number) => { for (let r = first; r <= range.endRow; r++) if (filled(r, c)) return false; return true }
      const rows: number[] = []
      for (let r = first; r <= range.endRow; r++) if (rowBlank(r)) rows.push(r)
      // A brand-new, still empty table is not "spaced out"; only blank lines between data count.
      if (rows.length === range.endRow - first + 1) continue
      // Trailing blank rows are room to type into, as in a new table; interior ones split it.
      for (let end = range.endRow; rows.length && rows[rows.length - 1] === end; end--) rows.pop()
      const columns: number[] = []
      for (let c = range.startColumn; c <= range.endColumn; c++) if (columnBlank(c)) columns.push(c)
      for (const r of rows) {
        const span = { startRow: r, endRow: r, startColumn: range.startColumn, endColumn: range.endColumn }
        issues.push({
          id: `table-blank:${sheet.id}:${table.id}:r${r}`,
          rule: 'table-blank',
          severity: 'warning',
          sheetId: sheet.id,
          range: span,
          target: rangeName(span),
          message: `Row ${r + 1} of table "${name}" is blank.`,
          howToFix: 'Delete the blank row; use row height or borders for spacing instead.',
        })
      }
      for (const c of columns) {
        const span = { startRow: range.startRow, endRow: range.endRow, startColumn: c, endColumn: c }
        issues.push({
          id: `table-blank:${sheet.id}:${table.id}:c${c}`,
          rule: 'table-blank',
          severity: 'warning',
          sheetId: sheet.id,
          range: span,
          target: rangeName(span),
          message: `Column ${columnName(c)} of table "${name}" has no data.`,
          howToFix: 'Delete the empty column, or fill it in; use column width for spacing instead.',
        })
      }
    }
  }
  return issues
}
