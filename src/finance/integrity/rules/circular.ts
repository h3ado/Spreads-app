/**
 * `circular-no-breaker`: iterative calculation is on, or the engine reported circular
 * references, and a loop of formulas has no circuit breaker.
 *
 * Loops are found here (strongly connected formula cells over the references each
 * formula reads, names included), because with iteration on the engine reports none.
 * A loop has a breaker when one of its formulas reads a named switch (`CircBreaker`,
 * `Circ_Switch`, any name with circ/breaker/switch in it) or has an IF whose condition
 * reads a typed 0/1 (or TRUE/FALSE) cell.
 *
 * Quick fix, when the loop's interest cells can be told by their row label: a labelled
 * switch cell under the sheet's used range named `CircBreaker` (value 1), and each of
 * those interest formulas wrapped in `IF(CircBreaker=1, …, 0)`. Otherwise only the message.
 */
import { columnLabel, type Node, quoteSheet } from '../../../audit/formula/parse'
import { quote, type RuleContext } from '../context'
import { type Area, areasOf, namesIn, treeOf } from '../refs'
import type { IntegrityCellRef, IntegrityFix } from '../types'

const BREAKER_NAME = /circ|breaker|switch/i
const INTEREST = /\binterest\b/i
const NOT_INTEREST = /\brate\b|%|\bincome\b/i
/** Loops larger than this are reported without looking for a breaker inside them cell by cell. */
const MAX_LOOP = 5_000

const key = (sheetId: string, row: number, column: number) => `${sheetId}|${row}|${column}`

export function circularNoBreaker(ctx: RuleContext): void {
  const { workbook } = ctx
  if (!workbook.iterative && !workbook.circular.length) return
  const loops = findLoops(ctx)
  if (!loops.length) return

  const names = new Map(workbook.names.map((n) => [n.name.toUpperCase(), n]))
  const nameAreas = new Map<string, Area>()
  for (const n of workbook.names) {
    const first = workbook.sheets[0]?.id
    const area = first ? areasOf(n.ref.startsWith('=') ? n.ref : `=${n.ref}`, (sheet) => (sheet === undefined ? null : workbook.sheets.find((s) => s.name.toLowerCase() === sheet.toLowerCase())?.id ?? null))[0] : undefined
    if (area) nameAreas.set(n.name.toUpperCase(), area)
  }
  const switchNames = [...names.keys()].filter((n) => BREAKER_NAME.test(n) && singleCell(nameAreas.get(n)))

  // Loops without a breaker; those whose interest sits on one row (one loop per period) are one finding.
  const groups = new Map<string, Array<{ loop: IntegrityCellRef[]; interest: IntegrityCellRef[] }>>()
  for (const loop of loops) {
    if (hasBreaker(ctx, loop, switchNames, nameAreas)) continue
    const interest = (loop.length <= MAX_LOOP ? loop.filter((c) => {
      const label = ctx.labelOf(c.sheetId, c.row)
      return !!label && INTEREST.test(label) && !NOT_INTEREST.test(label)
    }) : []).sort((a, b) => a.column - b.column)
    const groupKey = interest.length ? `${interest[0].sheetId}|${interest[0].row}` : `loop${groups.size}`
    const list = groups.get(groupKey) ?? []
    list.push({ loop, interest })
    groups.set(groupKey, list)
  }

  for (const group of groups.values()) {
    const loop = group.flatMap((g) => g.loop)
    const interest = group.flatMap((g) => g.interest).sort((a, b) => a.column - b.column)
    const main = interest[0] ?? [...loop].sort((a, b) => a.sheetId.localeCompare(b.sheetId) || a.row - b.row || a.column - b.column)[0]
    const label = ctx.labelOf(main.sheetId, main.row)
    const unused = switchNames.length ? ` (${switchNames[0]} exists, but no formula in the loop reads it)` : ''
    const loops = group.length > 1 ? ` in ${group.length} loops` : ''
    ctx.add({
      rule: 'circular-no-breaker',
      sheetId: main.sheetId,
      row: main.row,
      column: main.column,
      cells: loop.filter((c) => c !== main).slice(0, 4),
      message: `${workbook.iterative ? 'Iterative calculation is on and' : 'There is a circular reference:'} ${loop.length} formula${loop.length === 1 ? '' : 's'}${loops} (${interest.length ? `the interest in ${quote(label)}` : ctx.address(main)}…) depend on their own results with no circuit breaker${unused}. Add a 0/1 switch cell and wrap the interest in IF(switch=1, …, 0), so the loop can be cut when it blows up.`,
      ...(interest.length ? { fix: breakerFix(ctx, interest, switchNames.includes('CIRCBREAKER') ? 'CircBreaker' : null) } : {}),
    })
  }
}

const singleCell = (area: Area | undefined) => !!area && area.startRow === area.endRow && area.startColumn === area.endColumn

function hasBreaker(ctx: RuleContext, loop: IntegrityCellRef[], switchNames: string[], nameAreas: Map<string, Area>): boolean {
  const switches = new Set(switchNames)
  for (const cell of loop.slice(0, MAX_LOOP)) {
    const formula = ctx.cell(cell.sheetId, cell.row, cell.column)?.f
    if (!formula) continue
    if (namesIn(formula).some((n) => switches.has(n))) return true
    if (!/\bIF\s*\(/i.test(formula)) continue
    const tree = treeOf(formula)
    if (tree && ifReadsSwitch(ctx, tree, cell.sheetId, nameAreas)) return true
  }
  return false
}

/** An IF whose condition reads a typed 0/1 or TRUE/FALSE cell. */
function ifReadsSwitch(ctx: RuleContext, node: Node, sheetId: string, nameAreas: Map<string, Area>): boolean {
  if (node.kind === 'call' && node.name.toUpperCase() === 'IF' && node.args[0]) {
    let found = false
    const visit = (n: Node) => {
      if (found) return
      let area: Area | null | undefined = null
      if (n.kind === 'ref') area = ctx.area(n.text, sheetId)
      else if (n.kind === 'name') area = nameAreas.get(n.text.replace(/^.*!/, '').toUpperCase())
      if (area && singleCell(area)) {
        const cell = ctx.cell(area.sheetId, area.startRow, area.startColumn)
        if (cell && !cell.f && (cell.v === 0 || cell.v === 1 || typeof cell.v === 'boolean')) found = true
      }
      for (const child of kids(n)) visit(child)
    }
    visit(node.args[0])
    if (found) return true
  }
  return kids(node).some((child) => ifReadsSwitch(ctx, child, sheetId, nameAreas))
}

function kids(node: Node): Node[] {
  switch (node.kind) {
    case 'binary': return [node.left, node.right]
    case 'unary': case 'postfix': return [node.operand]
    case 'paren': return [node.inner]
    case 'call': return node.args.filter((a): a is Node => !!a)
    case 'invoke': return [node.callee, ...node.args.filter((a): a is Node => !!a)]
    default: return []
  }
}

function breakerFix(ctx: RuleContext, interest: IntegrityCellRef[], existing: string | null): IntegrityFix {
  const name = existing ?? 'CircBreaker'
  const target = interest[0]
  const sheet = ctx.sheet(target.sheetId)!
  const layout = ctx.layout(target.sheetId)
  const labelColumn = Math.max(0, layout?.rows.get(target.row)?.labelColumn ?? 0)
  const row = sheet.lastRow + 2
  const edits: IntegrityFix['edits'] = []
  const names: NonNullable<IntegrityFix['names']> = []
  if (!existing) {
    edits.push({ sheetId: sheet.id, row, column: labelColumn, value: 'Circularity breaker (1 = on, 0 = off)' })
    edits.push({ sheetId: sheet.id, row, column: labelColumn + 1, value: 1 })
    names.push({ name, ref: `${quoteSheet(sheet.name)}!$${columnLabel(labelColumn + 1)}$${row + 1}` })
  }
  for (const cell of interest.filter((c) => c.sheetId === target.sheetId && c.row === target.row).slice(0, 600)) {
    const formula = ctx.cell(cell.sheetId, cell.row, cell.column)!.f!
    edits.push({ sheetId: cell.sheetId, row: cell.row, column: cell.column, value: `=IF(${name}=1,${formula.slice(1)},0)` })
  }
  return { label: existing ? `Wrap the interest in IF(${name}=1, …, 0)` : `Add ${name} and wrap the interest in IF(${name}=1, …, 0)`, edits, names }
}

/** Strongly connected sets of formula cells (with more than one cell, or reading themselves). */
export function findLoops(ctx: RuleContext): IntegrityCellRef[][] {
  const { workbook } = ctx
  const nodes: IntegrityCellRef[] = []
  const index = new Map<string, number>()
  // Formula rows per sheet and column, sorted, to find the formula cells inside a range quickly.
  const columns = new Map<string, Map<number, number[]>>()
  for (const sheet of workbook.sheets) {
    const bySheet = new Map<number, number[]>()
    columns.set(sheet.id, bySheet)
    for (const [row, column] of sheet.formulas) {
      index.set(key(sheet.id, row, column), nodes.length)
      nodes.push({ sheetId: sheet.id, row, column })
      let list = bySheet.get(column)
      if (!list) bySheet.set(column, (list = []))
      list.push(row)
    }
    for (const list of bySheet.values()) list.sort((a, b) => a - b)
  }
  const names = new Map(workbook.names.map((n) => [n.name.toUpperCase(), n.ref.startsWith('=') ? n.ref : `=${n.ref}`]))
  const edges = (i: number): number[] => {
    const cell = nodes[i]
    const formula = ctx.cell(cell.sheetId, cell.row, cell.column)?.f
    if (!formula) return []
    const areas = ctx.sheetIdOf(cell.sheetId)
    const out: number[] = []
    const visitArea = (area: Area) => {
      const bySheet = columns.get(area.sheetId)
      if (!bySheet) return
      for (const [column, rows] of bySheet) {
        if (column < area.startColumn || column > area.endColumn) continue
        let lo = 0
        let hi = rows.length
        while (lo < hi) {
          const mid = (lo + hi) >> 1
          if (rows[mid] < area.startRow) lo = mid + 1
          else hi = mid
        }
        for (let k = lo; k < rows.length && rows[k] <= area.endRow; k++) out.push(index.get(key(area.sheetId, rows[k], column))!)
      }
    }
    for (const area of areasOf(formula, areas)) visitArea(area)
    for (const name of namesIn(formula)) {
      const ref = names.get(name)
      if (ref) for (const area of areasOf(ref, (sheet) => (sheet === undefined ? null : workbook.sheets.find((s) => s.name.toLowerCase() === sheet.toLowerCase())?.id ?? null))) visitArea(area)
    }
    return out
  }

  // Tarjan's algorithm, iterative.
  const order = new Int32Array(nodes.length).fill(-1)
  const low = new Int32Array(nodes.length)
  const onStack = new Uint8Array(nodes.length)
  const stack: number[] = []
  const loops: IntegrityCellRef[][] = []
  let counter = 0
  const adjacency = new Map<number, number[]>()
  const next = (i: number) => {
    let list = adjacency.get(i)
    if (!list) adjacency.set(i, (list = edges(i)))
    return list
  }
  for (let start = 0; start < nodes.length; start++) {
    if (order[start] !== -1) continue
    const work: Array<[number, number]> = [[start, 0]]
    order[start] = low[start] = counter++
    stack.push(start)
    onStack[start] = 1
    while (work.length) {
      const frame = work[work.length - 1]
      const [v] = frame
      const out = next(v)
      if (frame[1] < out.length) {
        const w = out[frame[1]++]
        if (order[w] === -1) {
          order[w] = low[w] = counter++
          stack.push(w)
          onStack[w] = 1
          work.push([w, 0])
        } else if (onStack[w]) low[v] = Math.min(low[v], order[w])
        continue
      }
      work.pop()
      if (work.length) {
        const parent = work[work.length - 1][0]
        low[parent] = Math.min(low[parent], low[v])
      }
      if (low[v] === order[v]) {
        const members: number[] = []
        let w: number
        do {
          w = stack.pop()!
          onStack[w] = 0
          members.push(w)
        } while (w !== v)
        if (members.length > 1 || next(v).includes(v)) loops.push(members.map((m) => nodes[m]))
      }
    }
    adjacency.clear()
  }
  return loops
}
