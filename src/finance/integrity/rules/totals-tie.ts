/**
 * `totals-tie`: totals and checks that don't tie.
 *
 *  1. Subtotal rows (labels Total…/Subtotal/Net…/Gross…, or rows of SUM formulas over the
 *     cells above). Their parts are the line items above in the same block, back to the
 *     previous total, a heading or a blank row (percentages and ratio lines skipped).
 *     - A typed-in total is compared with the sum of its parts (Net/Gross also with the
 *       first part less the rest, and with the previous total included), with a tolerance
 *       of half the last decimal its number format shows. Not tying: reported; tying:
 *       reported one level lower, since it will not update.
 *     - A SUM (or a chain of +) that leaves out line items of its block: reported with a
 *       fix that sums the whole block.
 *  2. Balance sheet: Total assets against Total liabilities and equity (or Total
 *     liabilities + Total equity), per period column; each period that differs is one
 *     finding with the difference.
 *  3. Cash: the balance sheet's cash line against the cash flow's ending cash, matched
 *     by period header (or column), on a sheet or block that has Total assets.
 */
import { columnLabel } from '../../../audit/formula/parse'
import { numeric, quote, type RuleContext, show } from '../context'
import { additiveTerms, areaText, treeOf } from '../refs'
import type { SheetLayout } from '../structure'
import { balanceLabel, formatDecimals, isPercentFormat, isRatioLabel, totalKind } from '../text'
import type { IntegrityCell } from '../types'

const MAX_SEGMENT = 200

const tolerance = (cell: IntegrityCell | null) => 0.5 * 10 ** -Math.min(6, formatDecimals(cell?.fmt ?? null))

interface Segment {
  /** Line-item rows with a number in the column, top to bottom. */
  rows: number[]
  /** First row of the run (for a fix's range). */
  top: number
  /** The total row that ends the previous run, if the walk stopped at one. */
  previousTotal: number | null
}

/** The line items above `row` in `column`, back to the previous total, a heading or the block's top. */
function segmentAbove(layout: SheetLayout, row: number, column: number): Segment {
  const block = layout.blockOf(row)
  const top = block?.top ?? row
  const rows: number[] = []
  let first = row
  let previousTotal: number | null = null
  const headers = new Set(layout.headers.map((h) => h.row))
  for (let r = row - 1; r >= top && row - r <= MAX_SEGMENT; r--) {
    const info = layout.rows.get(r)
    if (!info || info.heading || headers.has(r)) break
    if (info.label && totalKind(info.label)) {
      previousTotal = r
      break
    }
    first = r
    const cell = layout.sheet.cell(r, column)
    if (numeric(cell) === null || isPercentFormat(cell!.fmt) || (info.label && isRatioLabel(info.label))) continue
    rows.unshift(r)
  }
  return { rows, top: first, previousTotal }
}

export function totalsTie(ctx: RuleContext): void {
  for (const sheet of ctx.workbook.sheets) {
    const layout = ctx.layout(sheet.id)
    if (!layout) continue
    for (const info of layout.rows.values()) {
      if (!info.data.length) continue
      const kind = info.label ? totalKind(info.label) : null
      for (const column of info.data) {
        const cell = sheet.cell(info.row, column)
        const value = numeric(cell)
        if (value === null || !cell) continue
        if (!kind && !(cell.f && /^=\s*SUM\(/i.test(cell.f))) continue
        if (info.label && isRatioLabel(info.label)) continue
        const segment = segmentAbove(layout, info.row, column)
        if (!segment.rows.length) continue
        const at = (r: number) => ({ sheetId: sheet.id, row: r, column })
        const sumFix = { label: `Use =SUM(${areaText({ startRow: segment.top, endRow: info.row - 1, startColumn: column, endColumn: column })})`, edits: [{ sheetId: sheet.id, row: info.row, column, value: `=SUM(${areaText({ startRow: segment.top, endRow: info.row - 1, startColumn: column, endColumn: column })})` }] }
        const name = `${columnLabel(column)}${info.row + 1}`

        if (!cell.f) {
          if (!kind) continue
          const parts = segment.rows.map((r) => numeric(sheet.cell(r, column))!)
          const candidates = [parts.reduce((a, b) => a + b, 0)]
          if (kind === 'net') {
            candidates.push(parts[0] - parts.slice(1).reduce((a, b) => a + b, 0))
            const previous = segment.previousTotal !== null ? numeric(sheet.cell(segment.previousTotal, column)) : null
            if (previous !== null) candidates.push(previous + candidates[0], previous - candidates[0])
          }
          const tol = tolerance(cell)
          const ties = candidates.some((c) => Math.abs(c - value) <= tol)
          ctx.add({
            rule: 'totals-tie',
            minor: ties,
            sheetId: sheet.id,
            row: info.row,
            column,
            cells: segment.rows.slice(0, 4).map(at),
            message: ties
              ? `${quote(info.label)} in ${name} is typed in (${show(value)}); it matches the ${segment.rows.length} lines above today but will not update when they change.`
              : `${quote(info.label)} in ${name} is typed in as ${show(value)}, but the ${segment.rows.length} lines above it add up to ${show(candidates[0])} (difference ${show(value - candidates[0])}).`,
            ...(kind === 'total' ? { fix: sumFix } : {}),
          })
          continue
        }

        // A formula: which line items does it read? Net/Gross lines are differences of earlier
        // results (EBT + tax), so only Total/Subtotal lines and SUMs are held to their block.
        const isSum = /^=\s*SUM\(/i.test(cell.f)
        if (kind === 'net' && !isSum) continue
        const tree = treeOf(cell.f)
        const terms = tree ? additiveTerms(tree) : null
        if (!terms || terms.some((t) => t.sign < 0)) continue
        const covered = new Set<number>()
        let inColumn = true
        for (const term of terms) {
          const area = ctx.area((term.node as { text: string }).text, sheet.id)
          if (!area || area.sheetId !== sheet.id || area.startColumn !== column || area.endColumn !== column) {
            inColumn = false
            break
          }
          for (let r = area.startRow; r <= area.endRow; r++) covered.add(r)
        }
        if (!inColumn || !covered.size) continue
        // Only formulas that total this block: they read some of its line items and nothing above it.
        if (!segment.rows.some((r) => covered.has(r)) || [...covered].some((r) => r < segment.top || r >= info.row)) continue
        const missing = segment.rows.filter((r) => !covered.has(r))
        if (!missing.length) continue
        const left = missing.reduce((n, r) => n + numeric(sheet.cell(r, column))!, 0)
        const labels = missing.slice(0, 3).map((r) => `${columnLabel(column)}${r + 1}${layout.rows.get(r)?.label ? ` ${quote(layout.rows.get(r)!.label)}` : ''}`)
        ctx.add({
          rule: 'totals-tie',
          sheetId: sheet.id,
          row: info.row,
          column,
          cells: missing.slice(0, 4).map(at),
          message: `${info.label ? quote(info.label) : 'The total'} in ${name} leaves out ${missing.length === 1 ? 'a line' : `${missing.length} lines`} of its block (${labels.join(', ')}${missing.length > 3 ? '…' : ''}), so it is ${show(Math.abs(left))} ${left >= 0 ? 'short' : 'over'}.`,
          fix: sumFix,
        })
      }
    }
    balanceChecks(ctx, sheet.id)
  }
}

/** Rows of a sheet by balance-sheet label, first match each. */
function balanceRows(layout: SheetLayout): Partial<Record<NonNullable<ReturnType<typeof balanceLabel>>, number>> {
  const found: Partial<Record<NonNullable<ReturnType<typeof balanceLabel>>, number>> = {}
  for (const info of [...layout.rows.values()].sort((a, b) => a.row - b.row)) {
    if (!info.label || !info.data.length) continue
    const kind = balanceLabel(info.label)
    if (kind && found[kind] === undefined) found[kind] = info.row
  }
  return found
}

function balanceChecks(ctx: RuleContext, sheetId: string): void {
  const layout = ctx.layout(sheetId)!
  const rows = balanceRows(layout)
  if (rows.assets === undefined) return
  const assets = rows.assets
  const sheet = layout.sheet
  const dataOf = (row: number) => layout.rows.get(row)?.data ?? []

  // Total assets = total liabilities and equity
  const leRow = rows['liabilities+equity']
  const otherSide = (column: number): { value: number; cells: number[]; label: string } | null => {
    if (leRow !== undefined) {
      const v = numeric(sheet.cell(leRow, column))
      return v === null ? null : { value: v, cells: [leRow], label: layout.rows.get(leRow)!.label! }
    }
    if (rows.liabilities !== undefined && rows.equity !== undefined) {
      const l = numeric(sheet.cell(rows.liabilities, column))
      const e = numeric(sheet.cell(rows.equity, column))
      return l === null || e === null ? null : { value: l + e, cells: [rows.liabilities, rows.equity], label: 'Total liabilities + Total equity' }
    }
    return null
  }
  for (const column of dataOf(assets)) {
    const a = numeric(sheet.cell(assets, column))
    const other = otherSide(column)
    if (a === null || !other) continue
    const diff = a - other.value
    if (Math.abs(diff) <= tolerance(sheet.cell(assets, column))) continue
    const period = layout.periodLabel(assets, column)
    ctx.add({
      rule: 'totals-tie',
      sheetId,
      row: assets,
      column,
      cells: other.cells.map((r) => ({ sheetId, row: r, column })),
      message: `The balance sheet does not balance in ${period ? `${period} (column ${columnLabel(column)})` : `column ${columnLabel(column)}`}: Total assets ${show(a)} against ${other.label} ${show(other.value)}, a difference of ${show(diff)}.`,
    })
  }

  // Cash on the balance sheet = ending cash in the cash flow
  const cash = rows.cash
  if (cash === undefined) return
  for (const sheetB of ctx.workbook.sheets) {
    const other = ctx.layout(sheetB.id)
    if (!other) continue
    const ending = balanceRows(other)['ending-cash']
    if (ending === undefined) continue
    const sameSheet = sheetB.id === sheetId
    for (const column of dataOf(cash)) {
      const key = layout.periodKey(cash, column)
      const shown = layout.periodLabel(cash, column)
      const columnB = sameSheet || !key ? column : other.rows.get(ending)!.data.find((c) => other.periodKey(ending, c) === key)
      if (columnB === undefined) continue
      const a = numeric(sheet.cell(cash, column))
      const b = numeric(sheetB.cell(ending, columnB))
      if (a === null || b === null) continue
      const diff = a - b
      if (Math.abs(diff) <= tolerance(sheet.cell(cash, column))) continue
      ctx.add({
        rule: 'totals-tie',
        sheetId,
        row: cash,
        column,
        cells: [{ sheetId: sheetB.id, row: ending, column: columnB }],
        message: `Cash on the balance sheet (${show(a)}) differs from the cash flow's ${quote(other.rows.get(ending)!.label)} at ${ctx.address({ sheetId: sheetB.id, row: ending, column: columnB }, sheetId)} (${show(b)}) by ${show(diff)}${shown ? ` in ${shown}` : ''}.`,
      })
    }
    return
  }
}
