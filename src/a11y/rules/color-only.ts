/**
 * Colour used as the only signal (Tip; Excel's checker has no such rule, WCAG
 * 1.4.1 "Use of Color"). A heuristic, kept conservative: a column of data where
 * some cells are filled with a colour and others are not (or with another
 * colour), and no column in the same rows says the same thing in words. A status
 * column where every red cell says "Late" is fine; red numbers meaning "below
 * target" with nothing else marking them are reported.
 *
 * Not reported: alternating row bands, the first filled cell of a column (taken
 * as its header), columns with fewer than three values, and cells following the
 * finance input convention (blue type, no fill or the model builders' cream input
 * fill: src/finance/convention.ts). That convention is explained by the models'
 * own notes, and every input cell carries it, so its fill marks no values.
 */
import type { ICellData } from '@univerjs/presets'
import { isFinanceInputStyle } from '../../finance/convention'
import { rangeName } from '../../io/a1'
import type { A11yIssue } from '../model'
import { type A11ySnapshot, cellText, contextOf, type RuleContext, type SheetView } from './context'

const MIN_VALUES = 3
const MAX_MARKER_VALUES = 3

interface Column {
  rows: number[]
  fills: string[]
}

function fillOf(ctx: RuleContext, sheet: SheetView, row: number, column: number, cell: ICellData): string {
  const rgb = ctx.style(sheet, row, column, cell).bg?.rgb
  return rgb ? rgb.toLowerCase() : ''
}

/** Whether the rows' fills simply alternate (banded rows, over enough rows to be a pattern), which marks nothing. */
function banded(rows: number[], fills: string[]): boolean {
  if (rows.length < 6) return false
  const byParity = new Map<number, string>()
  for (let i = 0; i < rows.length; i++) {
    const parity = rows[i] % 2
    const seen = byParity.get(parity)
    if (seen === undefined) byParity.set(parity, fills[i])
    else if (seen !== fills[i]) return false
  }
  return true
}

export function colorOnlyRule(snapshot: A11ySnapshot): A11yIssue[] {
  const ctx = contextOf(snapshot)
  const issues: A11yIssue[] = []
  for (const sheet of ctx.sheets) {
    const columns = new Map<number, Column>()
    const texts = new Map<string, string>()
    ctx.eachCell(sheet, (row, column, cell) => {
      const text = cellText(cell)
      if (!text) return
      texts.set(`${row},${column}`, text)
      if (isFinanceInputStyle(ctx.style(sheet, row, column, cell))) return
      const entry = columns.get(column) ?? { rows: [], fills: [] }
      entry.rows.push(row)
      entry.fills.push(fillOf(ctx, sheet, row, column, cell))
      columns.set(column, entry)
    })
    // Columns whose fills split their values into groups, keyed by that split so columns sharing it report once.
    const flagged = new Map<string, { columns: number[]; rows: number[] }>()
    for (const [column, entry] of columns) {
      // The first value of a column is taken as its header.
      const order = entry.rows.map((row, i) => ({ row, fill: entry.fills[i] })).sort((a, b) => a.row - b.row).slice(1)
      if (order.length < MIN_VALUES) continue
      const fills = order.map((o) => o.fill)
      if (new Set(fills).size < 2) continue
      const rows = order.map((o) => o.row)
      if (banded(rows, fills)) continue
      // Is there a column that names the groups in words? Its values for each fill must not overlap.
      const groups = [...new Set(fills)]
      const marked = [...columns.keys()].some((other) => {
        const valuesByGroup = groups.map(() => new Set<string>())
        for (let i = 0; i < rows.length; i++) {
          const text = texts.get(`${rows[i]},${other}`)
          if (text === undefined) return false
          valuesByGroup[groups.indexOf(fills[i])].add(text.trim().toLowerCase())
        }
        const seen = new Set<string>()
        for (const values of valuesByGroup) {
          for (const v of values) {
            if (seen.has(v)) return false
            seen.add(v)
          }
        }
        // Categories, not a column of distinct numbers that happens to differ everywhere.
        return valuesByGroup.some((values) => values.size <= MAX_MARKER_VALUES) && seen.size < rows.length
      })
      if (marked) continue
      const key = order.map((o) => `${o.row}:${o.fill}`).join('|')
      const entryOut = flagged.get(key) ?? { columns: [], rows }
      entryOut.columns.push(column)
      flagged.set(key, entryOut)
    }
    for (const { columns: cols, rows } of flagged.values()) {
      cols.sort((a, b) => a - b)
      // Adjacent columns become one range; others one issue each.
      const spans: Array<[number, number]> = []
      for (const c of cols) {
        const last = spans[spans.length - 1]
        if (last && last[1] === c - 1) last[1] = c
        else spans.push([c, c])
      }
      for (const [startColumn, endColumn] of spans) {
        const range = { startRow: Math.min(...rows), endRow: Math.max(...rows), startColumn, endColumn }
        issues.push({
          id: `color-only:${sheet.id}:${rangeName(range)}`,
          rule: 'color-only',
          severity: 'tip',
          sheetId: sheet.id,
          range,
          target: rangeName(range),
          message: `Fill colours in ${rangeName(range)} seem to mark some values, with nothing else saying what they mean.`,
          howToFix: 'Add a column or a symbol that says the same thing in words (for example "Over budget"), or explain the colours in a note next to the data.',
        })
      }
    }
  }
  return issues
}
