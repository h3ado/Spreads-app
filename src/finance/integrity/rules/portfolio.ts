/**
 * `portfolio-checks`: a portfolio tracker's own checks (src/finance/portfolio), read through the
 * names it writes (`Pf_…`, with `_2`… for a second portfolio), from the calculated values:
 *
 * - `Pf_Weights`: the tickers' weights add to 100% (when the portfolio has a market value).
 * - `Pf_Totals` against `Pf_Rows`: each total equals the sum of the rows above it (a total typed
 *   over, or a row left out of the SUM).
 * - `Pf_Oversold`: no lot sells more of a ticker than is held at that point (the FIFO helper
 *   column is 1 there).
 *
 * Cells holding an error (a price still loading, #N/A from a missing manual price) are left to
 * the error checks: a weight or total check is skipped while any of its cells is an error.
 */
import { quote, type RuleContext, show } from '../context'
import { areaOf } from '../refs'

const NAME = /^Pf_(Weights|Totals|Rows|Oversold)(_\d+)?$/
const TOLERANCE = 0.000001
const isError = (v: unknown) => typeof v === 'string' && /^#[A-Z/0!?_]+/.test(v)

export function portfolioChecks(ctx: RuleContext): void {
  const { workbook } = ctx
  if (!workbook.names.length) return
  const sheetIdOf = (sheet: string | undefined) => (sheet === undefined ? null : workbook.sheets.find((s) => s.name.toLowerCase() === sheet.toLowerCase())?.id ?? null)
  const portfolios = new Map<string, Partial<Record<'Weights' | 'Totals' | 'Rows' | 'Oversold', ReturnType<typeof areaOf>>>>()
  for (const n of workbook.names) {
    const m = NAME.exec(n.name)
    if (!m) continue
    const area = areaOf(n.ref.replace(/^=/, ''), sheetIdOf)
    if (!area) continue
    const entry = portfolios.get(m[2] ?? '') ?? {}
    entry[m[1] as 'Weights'] = area
    portfolios.set(m[2] ?? '', entry)
  }
  for (const [suffix, p] of portfolios) {
    const label = `Pf_…${suffix}`
    const value = (sheetId: string, row: number, column: number) => ctx.cell(sheetId, row, column)?.v ?? null

    // ---- totals tie (and the market value the weights need)
    let marketValue: number | null = null
    if (p.Totals && p.Rows) {
      const t = p.Totals
      const r = p.Rows
      for (let c = t.startColumn; c <= t.endColumn; c++) {
        const total = value(t.sheetId, t.startRow, c)
        if (isError(total)) continue
        let sum = 0
        let broken = false
        for (let row = r.startRow; row <= r.endRow; row++) {
          const v = value(r.sheetId, row, c)
          if (isError(v)) broken = true
          else if (typeof v === 'number') sum += v
        }
        if (broken) continue
        if (c === t.startColumn + 1 && typeof total === 'number') marketValue = total
        const shown = typeof total === 'number' ? total : 0
        if (Math.abs(shown - sum) > TOLERANCE * Math.max(1, Math.abs(sum))) {
          ctx.add({
            rule: 'portfolio-checks', sheetId: t.sheetId, row: t.startRow, column: c,
            cells: [{ sheetId: r.sheetId, row: r.startRow, column: c }],
            message: `The portfolio total ${quote(String(value(r.sheetId, r.startRow - 1, c) ?? '') || null)} is ${typeof total === 'number' ? show(total) : 'not a number'} but its rows add up to ${show(sum)} (${label}Totals): a total typed over, or a row left out.`,
          })
        }
      }
    }

    // ---- weights add to 100%
    if (p.Weights && marketValue !== null && marketValue !== 0) {
      const w = p.Weights
      let sum = 0
      let broken = false
      for (let row = w.startRow; row <= w.endRow; row++) {
        for (let c = w.startColumn; c <= w.endColumn; c++) {
          const v = value(w.sheetId, row, c)
          if (isError(v)) broken = true
          else if (typeof v === 'number') sum += v
        }
      }
      if (!broken && Math.abs(sum - 1) > TOLERANCE) {
        ctx.add({
          rule: 'portfolio-checks', sheetId: w.sheetId, row: w.startRow, column: w.startColumn,
          message: `The portfolio's weights add up to ${show(sum * 100)}%, not 100% (${label}Weights): a weight typed over, or a weight that does not divide by the total market value.`,
        })
      }
    }

    // ---- nothing sold beyond the holding
    if (p.Oversold) {
      const o = p.Oversold
      let first: number | null = null
      let count = 0
      for (let row = o.startRow; row <= o.endRow; row++) {
        const v = value(o.sheetId, row, o.startColumn)
        if (typeof v === 'number' && v !== 0) {
          count++
          first ??= row
        }
      }
      if (first !== null) {
        ctx.add({
          rule: 'portfolio-checks', sheetId: o.sheetId, row: first, column: o.startColumn,
          message: `Row ${first + 1} sells more than is held of its ticker at that point${count > 1 ? ` (and ${count - 1} more lot${count === 2 ? '' : 's'})` : ''}: check the quantity, the side, or that an earlier buy is missing (lots count in row order).`,
        })
      }
    }
  }
}
