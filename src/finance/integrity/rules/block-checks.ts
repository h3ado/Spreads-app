/**
 * `block-checks`: the check rows the app's guided blocks write, read through their defined names.
 *
 * - `<Prefix>_Check` and `<Prefix>_Check_<What>` (a cell or a row, or a few rows): every number
 *   must be 0 (within `<Prefix>_CheckTolerance` when the block has one, else 0.000001). A
 *   consolidation's group balance sheet balances (`Cons_Check_Balance`) and its eliminations net
 *   to zero (`Cons_Check_Elims`); a schedule's roll-forward ties (`Dep_Check`, `Lease_Check`…).
 * - `<Prefix>_IC_Mismatch` against `<Prefix>_Tolerance`: an intercompany receivable that differs
 *   from the counterparty's payable (or revenue from cost) after translation by more than the
 *   tolerance (a warning: the difference is shown on its own line, so the group still balances).
 *
 * Prefixes are the blocks' own (`Cons`, `Dep`, `Lease`, `DefRev`, `Cap`, with a number when a
 * workbook has more than one), so names a user typed are not read. One finding per name, at the
 * first cell that fails.
 */
import { quote, type RuleContext, show } from '../context'
import { areaOf } from '../refs'

const PREFIX = /^(?:Cons|Dep|Lease|DefRev|Cap)\d*$/
const DEFAULT_TOLERANCE = 0.000001
const MAX_CELLS = 20_000

const WHAT: Record<string, string> = {
  balance: 'the group balance sheet does not balance (assets − liabilities − equity)',
  elims: 'the eliminations do not net to zero',
}

export function blockChecks(ctx: RuleContext): void {
  const { workbook } = ctx
  if (!workbook.names.length || !workbook.sheets.length) return
  const byName = new Map(workbook.names.map((n) => [n.name.toLowerCase(), n]))
  const sheetIdOf = (sheet: string | undefined) => (sheet === undefined ? null : workbook.sheets.find((s) => s.name.toLowerCase() === sheet.toLowerCase())?.id ?? null)
  const area = (ref: string) => areaOf(ref.replace(/^=/, ''), sheetIdOf)
  const single = (name: string): number | null => {
    const found = byName.get(name.toLowerCase())
    const a = found ? area(found.ref) : null
    const v = a ? ctx.cell(a.sheetId, a.startRow, a.startColumn)?.v : null
    return typeof v === 'number' && Number.isFinite(v) ? v : null
  }
  /** The first cell of a named area whose value fails `bad`, with how many fail. */
  const scan = (ref: string, bad: (v: unknown) => boolean) => {
    const a = area(ref)
    if (!a) return null
    let first: { row: number; column: number; v: unknown } | null = null
    let count = 0
    let seen = 0
    for (let r = a.startRow; r <= a.endRow; r++) {
      for (let c = a.startColumn; c <= a.endColumn; c++) {
        if (++seen > MAX_CELLS) break
        const v = ctx.cell(a.sheetId, r, c)?.v ?? null
        if (bad(v)) {
          count++
          first ??= { row: r, column: c, v }
        }
      }
    }
    return first ? { sheetId: a.sheetId, ...first, count } : null
  }
  const isError = (v: unknown) => typeof v === 'string' && /^#[A-Z/0!?_]+/.test(v)

  for (const n of workbook.names) {
    const check = /^([A-Za-z]+\d*)_Check(?:_([A-Za-z]+))?$/.exec(n.name)
    if (check && PREFIX.test(check[1])) {
      const tolerance = Math.max(DEFAULT_TOLERANCE, Math.abs(single(`${check[1]}_CheckTolerance`) ?? 0))
      const failed = scan(n.ref, (v) => isError(v) || (typeof v === 'number' && Math.abs(v) > tolerance))
      if (!failed) continue
      const label = ctx.labelOf(failed.sheetId, failed.row)
      const what = WHAT[(check[2] ?? '').toLowerCase()] ?? 'it should be 0'
      const value = typeof failed.v === 'number' ? show(failed.v) : String(failed.v)
      ctx.add({
        rule: 'block-checks', sheetId: failed.sheetId, row: failed.row, column: failed.column,
        message: `${quote(label)} (${n.name}) is ${value}${failed.count > 1 ? ` here and in ${failed.count - 1} more cell${failed.count === 2 ? '' : 's'}` : ''}: ${what}.`,
      })
      continue
    }
    const mismatch = /^([A-Za-z]+\d*)_IC_Mismatch$/.exec(n.name)
    if (mismatch && PREFIX.test(mismatch[1])) {
      const tolerance = Math.abs(single(`${mismatch[1]}_Tolerance`) ?? 0)
      const failed = scan(n.ref, (v) => isError(v) || (typeof v === 'number' && Math.abs(v) > tolerance + DEFAULT_TOLERANCE))
      if (!failed) continue
      const value = typeof failed.v === 'number' ? show(failed.v) : String(failed.v)
      ctx.add({
        rule: 'block-checks', minor: true, sheetId: failed.sheetId, row: failed.row, column: failed.column,
        message: `An intercompany balance or trading amount differs from its counterparty's by ${value} after translation, more than the tolerance ${show(tolerance)} (${mismatch[1]}_Tolerance)${failed.count > 1 ? `; ${failed.count} periods` : ''}. The difference is on the "unreconciled intercompany" lines.`,
      })
    }
  }
}
