/**
 * `sign-convention`: costs entered with both signs.
 *
 *  1. Between blocks: each block's typed cost lines (labels such as cost, expense, COGS,
 *     SG&A, opex, depreciation, interest expense, tax) are mostly negative or mostly
 *     positive; when blocks disagree, the blocks on the smaller side are reported
 *     (fewer blocks, then fewer lines). Only lines whose cells are mostly typed count:
 *     a schedule linked in with `=-Costs!B5` follows its source on purpose.
 *  2. Within a line: a typed cost line with at least four non-zero numbers, three
 *     quarters of one sign, and a few periods of the other sign.
 *  3. Double negative: a profit line (Gross profit, EBITDA, Net income, a Total; not a
 *     cash flow, where adding back a negative non-cash cost is right) subtracting a cost
 *     line whose values are negative (`=Revenue - COGS` with COGS entered as -400), which
 *     adds the cost back. Quick fix: `+` instead of that `-`.
 */
import { columnLabel } from '../../../audit/formula/parse'
import { numeric, quote, type RawFinding, type RuleContext, show } from '../context'
import { treeOf } from '../refs'
import { isExpenseLabel, isProfitLabel } from '../text'
import type { Node } from '../../../audit/formula/parse'

const MAJORITY = 0.75

interface CostLine {
  sheetId: string
  row: number
  label: string
  sign: 1 | -1
  columns: number[]
}

export function signConvention(ctx: RuleContext): void {
  const blocks = new Map<string, { sheetId: string; top: number; lines: CostLine[] }>()

  for (const sheet of ctx.workbook.sheets) {
    const layout = ctx.layout(sheet.id)
    if (!layout) continue
    for (const info of layout.rows.values()) {
      if (!info.label || !info.data.length || !isExpenseLabel(info.label)) continue
      const values = info.data.flatMap((c) => {
        const cell = sheet.cell(info.row, c)
        const v = numeric(cell)
        return v !== null && v !== 0 ? [{ column: c, v, typed: !cell!.f }] : []
      })
      if (values.length < 2) continue
      const typed = values.filter((x) => x.typed)
      const positive = values.filter((x) => x.v > 0).length
      const share = positive / values.length
      const sign: 1 | -1 | 0 = share >= MAJORITY ? 1 : share <= 1 - MAJORITY ? -1 : 0

      // 2. a few periods of the other sign in a typed line
      if (sign && typed.length >= 4 && typed.length >= values.length * 0.75) {
        const odd = typed.filter((x) => Math.sign(x.v) !== sign)
        if (odd.length && odd.length <= typed.length / 4) {
          for (const x of odd) {
            ctx.add({
              rule: 'sign-convention',
              sheetId: sheet.id,
              row: info.row,
              column: x.column,
              cells: typed.filter((y) => !odd.includes(y)).slice(0, 3).map((y) => ({ sheetId: sheet.id, row: info.row, column: y.column })),
              message: `${show(x.v)} in ${columnLabel(x.column)}${info.row + 1} is ${x.v > 0 ? 'positive' : 'negative'}, but ${quote(info.label)} is entered ${sign > 0 ? 'positive' : 'negative'} in ${typed.length - odd.length} other periods.`,
            })
          }
        }
      }

      if (!sign || typed.length < values.length / 2) continue
      const block = layout.blockOf(info.row)
      const key = `${sheet.id}|${block?.top ?? info.row}`
      let entry = blocks.get(key)
      if (!entry) blocks.set(key, (entry = { sheetId: sheet.id, top: block?.top ?? info.row, lines: [] }))
      entry.lines.push({ sheetId: sheet.id, row: info.row, label: info.label, sign, columns: values.map((x) => x.column) })
    }
  }

  // 1. blocks that disagree
  const signed = [...blocks.values()].flatMap((b) => {
    const plus = b.lines.filter((l) => l.sign > 0).length
    const minus = b.lines.length - plus
    if (plus && minus && Math.max(plus, minus) / b.lines.length < 2 / 3) return []
    return [{ ...b, sign: plus >= minus ? 1 : -1 }]
  })
  const positive = signed.filter((b) => b.sign > 0)
  const negative = signed.filter((b) => b.sign < 0)
  if (positive.length && negative.length) {
    const lines = (list: typeof signed) => list.reduce((n, b) => n + b.lines.length, 0)
    const minority = positive.length !== negative.length
      ? (positive.length < negative.length ? positive : negative)
      : lines(positive) !== lines(negative) ? (lines(positive) < lines(negative) ? positive : negative) : (positive[0].sheetId + positive[0].top > negative[0].sheetId + negative[0].top ? positive : negative)
    const majority = minority === positive ? negative : positive
    const example = majority[0].lines[0]
    for (const block of minority) {
      const first = block.lines.find((l) => Math.sign(l.sign) === Math.sign(block.sign)) ?? block.lines[0]
      ctx.add({
        rule: 'sign-convention',
        sheetId: block.sheetId,
        row: first.row,
        column: first.columns[0],
        cells: [...block.lines.slice(1, 3).map((l) => ({ sheetId: l.sheetId, row: l.row, column: l.columns[0] })), { sheetId: example.sheetId, row: example.row, column: example.columns[0] }],
        message: `Costs in this block (${block.lines.slice(0, 3).map((l) => quote(l.label)).join(', ')}) are entered ${block.sign > 0 ? 'positive' : 'negative'}, but ${quote(example.label)} at ${ctx.address({ sheetId: example.sheetId, row: example.row, column: example.columns[0] }, block.sheetId)} and other costs are entered ${block.sign > 0 ? 'negative' : 'positive'}: totals that add or subtract them will be wrong somewhere.`,
      })
    }
  }

  // 3. subtracting a cost that is already negative (parsing only formulas that mention a cost row)
  const costRows = new Map<string, Set<number>>()
  for (const sheet of ctx.workbook.sheets) {
    const rows = new Set<number>()
    for (const info of ctx.layout(sheet.id)?.rows.values() ?? []) if (info.label && isExpenseLabel(info.label)) rows.add(info.row)
    costRows.set(sheet.id, rows)
  }
  const anyCost = [...costRows.values()].some((rows) => rows.size > 0)
  const mentionsCost = (formula: string, sheetId: string): boolean => {
    const local = costRows.get(sheetId)!
    const crossSheet = formula.includes('!')
    for (const m of formula.matchAll(/\$?[A-Za-z]{1,3}\$?(\d{1,7})\b/g)) {
      const row = Number(m[1]) - 1
      if (local.has(row)) return true
      if (crossSheet) for (const rows of costRows.values()) if (rows.has(row)) return true
    }
    return false
  }
  for (const sheet of anyCost ? ctx.workbook.sheets : []) {
    for (const [row, column] of sheet.formulas) {
      const formula = sheet.cell(row, column)?.f
      if (!formula || !formula.includes('-') || !mentionsCost(formula, sheet.id)) continue
      const own = ctx.labelOf(sheet.id, row)
      if (!own || !isProfitLabel(own)) continue
      const tree = treeOf(formula)
      if (!tree) continue
      const finding = doubleNegative(ctx, sheet.id, row, column, formula, tree)
      if (finding) ctx.add(finding)
    }
  }
}

/** The operand a binary minus subtracts, when it is a cell or SUM of one range. */
function subtracted(node: Node): { text: string; start: number; end: number } | null {
  if (node.kind === 'paren') return subtracted(node.inner)
  if (node.kind === 'ref') return node
  if (node.kind === 'call' && node.name.toUpperCase() === 'SUM' && node.args.length === 1 && node.args[0]?.kind === 'ref') return node.args[0]
  return null
}

export function doubleNegative(ctx: Pick<RuleContext, 'area' | 'cell' | 'labelOf' | 'address'>, sheetId: string, row: number, column: number, formula: string, tree: Node): RawFinding | null {
  let found: RawFinding | null = null
  const visit = (node: Node) => {
    if (found) return
    if (node.kind === 'binary' && node.op === '-') {
      const operand = subtracted(node.right)
      const area = operand ? ctx.area(operand.text, sheetId) : null
      if (operand && area && area.endRow - area.startRow <= 50 && area.endColumn - area.startColumn <= 50) {
        const label = ctx.labelOf(area.sheetId, area.startRow)
        const values: number[] = []
        for (let r = area.startRow; r <= area.endRow; r++) {
          for (let c = area.startColumn; c <= area.endColumn; c++) {
            const v = numeric(ctx.cell(area.sheetId, r, c))
            if (v !== null && v !== 0) values.push(v)
          }
        }
        const sameLabel = area.startRow === area.endRow || Array.from({ length: area.endRow - area.startRow + 1 }, (_, i) => ctx.labelOf(area.sheetId, area.startRow + i)).every((l) => !!l && isExpenseLabel(l))
        if (label && isExpenseLabel(label) && sameLabel && values.length && values.every((v) => v < 0)) {
          // The minus sits between the two operands: the last '-' before the right operand.
          const minus = formula.lastIndexOf('-', node.right.start)
          const fixed = minus >= 0 ? `${formula.slice(0, minus)}+${formula.slice(minus + 1)}` : null
          const target = { sheetId: area.sheetId, row: area.startRow, column: area.startColumn }
          found = {
            rule: 'sign-convention',
            sheetId,
            row,
            column,
            cells: [target],
            message: `Subtracts ${quote(label)} (${ctx.address(target, sheetId)} = ${show(values[0])}), which is already entered negative, so the cost is added back. Use + here, or enter the cost as a positive number.`,
            ...(fixed ? { fix: { label: `Use ${fixed}`, edits: [{ sheetId, row, column, value: fixed }] } } : {}),
          }
          return
        }
      }
    }
    for (const child of children(node)) visit(child)
  }
  visit(tree)
  return found
}

function children(node: Node): Node[] {
  switch (node.kind) {
    case 'binary': return [node.left, node.right]
    case 'unary': case 'postfix': return [node.operand]
    case 'paren': return [node.inner]
    case 'call': return node.args.filter((a): a is Node => !!a)
    case 'invoke': return [node.callee, ...node.args.filter((a): a is Node => !!a)]
    default: return []
  }
}
