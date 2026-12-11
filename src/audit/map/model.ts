/**
 * The model map: how a workbook flows, as blocks of cells and the dependencies
 * between them.
 *
 *  - Every cell that matters gets a role: an input is a constant some formula
 *    reads, a calculation is a formula that something reads, an output is a
 *    formula nothing reads. Constants nothing reads (labels, notes) are left out.
 *  - Neighbouring cells (left/right/up/down) on one sheet with the same role form
 *    a block, labelled from the row labels and column headers around it.
 *  - Each formula's references (from the reference graph, so exactly what the
 *    engine reads) are aggregated into block-to-block edges, counted per formula.
 *  - A sheet with more blocks than the cap keeps its biggest, best-connected ones
 *    and folds the rest into one "N more …" node per role, before anything is laid
 *    out or drawn; the workbook as a whole has a cap too.
 *  - Layout (layout.ts): one swimlane per sheet, inputs on the left, outputs on the
 *    right, each block in the column after the furthest block it reads.
 *
 * Pure: plain data in (the graph and what each sheet holds), plain data out. Runs in
 * the formula worker through the audit engine (engine.ts `modelMap`).
 */
import { RTree } from '@univerjs/presets'
import { columnLabel as columnName, toRelativeForm } from '../formula/parse'
import { type GraphRange, intersects, type ReferenceGraph } from '../graph'
import { blockLabel, type TextAt } from './labels'
import { layoutMap } from './layout'

export type MapRole = 'input' | 'calc' | 'output'

/** What the map needs from one sheet. */
export interface MapSheet {
  sheetId: string
  name: string
  /** Every non-empty constant cell (not a formula, not inside a spill), `[row, column]`. */
  constants: Array<[number, number]>
  /** The value of a constant cell, for labels. */
  text: TextAt
  /** Formula text of a formula cell (filled formulas included), for examples. */
  formula(row: number, column: number): string | null
}

export interface MapNode {
  id: number
  sheetId: string
  role: MapRole
  label: string
  /** `B4:D9` on its sheet, or a summary for a folded node. */
  address: string
  /** Rectangles covering its cells, for selecting them (at most MAX_SELECT). */
  ranges: GraphRange[]
  cells: number
  /** Up to three formulas that differ in what they do (`B5: =SUM(B2:B4)`). */
  examples: string[]
  /** For a folded node: how many blocks it stands for. 0 otherwise. */
  folded: number
  rank: number
  x: number
  y: number
  width: number
  height: number
}

export interface MapEdge {
  from: number
  to: number
  /** Formulas in `to` that read something in `from`. */
  count: number
  /** Drawn right to left: part of a loop, or reading a block further right. */
  back: boolean
}

export interface MapLane {
  sheetId: string
  name: string
  y: number
  height: number
  /** Blocks on the sheet before folding. */
  blocks: number
}

export interface ModelMapStats {
  formulas: number
  inputs: number
  blocks: number
  nodes: number
  edges: number
  folded: number
  /** Milliseconds per phase, and in total (set by the caller for the graph build). */
  ms: Record<string, number>
}

export interface ModelMap {
  nodes: MapNode[]
  edges: MapEdge[]
  lanes: MapLane[]
  width: number
  height: number
  stats: ModelMapStats
}

export interface ModelMapOptions {
  /** Blocks shown per sheet before the rest are folded. */
  maxNodesPerSheet?: number
  /** Blocks shown in the whole workbook; lowers the per-sheet cap when there are many sheets. */
  maxNodes?: number
}

export const DEFAULT_MAX_PER_SHEET = 30
export const DEFAULT_MAX_NODES = 240
const MAX_SELECT = 60
/** A range up to this many cells is looked at cell by cell; bigger ones by the blocks' bounding boxes. */
const SMALL_RANGE = 4096
const COLUMNS = 16384
const key = (row: number, column: number) => row * COLUMNS + column
const area = (r: GraphRange) => (r.endRow - r.startRow + 1) * (r.endColumn - r.startColumn + 1)

const address = (box: { startRow: number; endRow: number; startColumn: number; endColumn: number }) => {
  const a = `${columnName(box.startColumn)}${box.startRow + 1}`
  const b = `${columnName(box.endColumn)}${box.endRow + 1}`
  return a === b ? a : `${a}:${b}`
}

const ROLE_WORDS: Record<MapRole, [string, string]> = { input: ['input block', 'input blocks'], calc: ['calculation block', 'calculation blocks'], output: ['output block', 'output blocks'] }

/** Big ranges per sheet in an R-tree, for "is this cell read by anything?". */
class Coverage {
  private readonly small = new Map<string, Set<number>>()
  private readonly big = new Map<string, GraphRange[]>()
  private trees = new Map<string, RTree>()
  private readonly seen = new Set<string>()

  add(range: GraphRange): void {
    if (area(range) <= SMALL_RANGE) {
      let set = this.small.get(range.sheetId)
      if (!set) this.small.set(range.sheetId, (set = new Set()))
      for (let r = range.startRow; r <= range.endRow; r++) for (let c = range.startColumn; c <= range.endColumn; c++) set.add(key(r, c))
      return
    }
    const id = `${range.sheetId}!${range.startRow},${range.startColumn},${range.endRow},${range.endColumn}`
    if (this.seen.has(id)) return
    this.seen.add(id)
    let list = this.big.get(range.sheetId)
    if (!list) this.big.set(range.sheetId, (list = []))
    list.push(range)
  }

  /** Call once after the last add. */
  index(): void {
    for (const [sheetId, list] of this.big) {
      const tree = new RTree(false)
      tree.bulkInsert(list.map((range, id) => ({ unitId: 'u', sheetId, range: { startRow: range.startRow, endRow: range.endRow, startColumn: range.startColumn, endColumn: range.endColumn }, id })))
      this.trees.set(sheetId, tree)
    }
  }

  has(sheetId: string, row: number, column: number): boolean {
    if (this.small.get(sheetId)?.has(key(row, column))) return true
    const tree = this.trees.get(sheetId)
    if (!tree) return false
    return tree.bulkSearch([{ unitId: 'u', sheetId, range: { startRow: row, endRow: row, startColumn: column, endColumn: column } }]).size > 0
  }

  touches(range: GraphRange): boolean {
    const set = this.small.get(range.sheetId)
    if (set && area(range) <= SMALL_RANGE) {
      for (let r = range.startRow; r <= range.endRow; r++) for (let c = range.startColumn; c <= range.endColumn; c++) if (set.has(key(r, c))) return true
    }
    const tree = this.trees.get(range.sheetId)
    return !!tree && tree.bulkSearch([{ unitId: 'u', sheetId: range.sheetId, range: { startRow: range.startRow, endRow: range.endRow, startColumn: range.startColumn, endColumn: range.endColumn } }]).size > 0
  }
}

interface Block {
  id: number
  sheetId: string
  role: MapRole
  cells: number
  box: { startRow: number; endRow: number; startColumn: number; endColumn: number }
  /** Member cells as keys (only kept until rectangles and examples are worked out). */
  members: number[]
}

/** Rows of runs merged downwards: a few rectangles that cover exactly the given cells. */
function rectangles(sheetId: string, members: number[], limit: number): GraphRange[] | null {
  const byRow = new Map<number, number[]>()
  for (const k of members) {
    const row = Math.floor(k / COLUMNS)
    let list = byRow.get(row)
    if (!list) byRow.set(row, (list = []))
    list.push(k % COLUMNS)
  }
  const open = new Map<string, GraphRange>()
  const done: GraphRange[] = []
  for (const row of [...byRow.keys()].sort((a, b) => a - b)) {
    const columns = byRow.get(row)!.sort((a, b) => a - b)
    const runs: Array<[number, number]> = []
    for (const c of columns) {
      const last = runs[runs.length - 1]
      if (last && last[1] === c - 1) last[1] = c
      else runs.push([c, c])
    }
    const next = new Map<string, GraphRange>()
    for (const [start, end] of runs) {
      const id = `${start},${end}`
      const previous = open.get(id)
      if (previous && previous.endRow === row - 1) {
        previous.endRow = row
        next.set(id, previous)
        open.delete(id)
      } else next.set(id, { sheetId, startRow: row, endRow: row, startColumn: start, endColumn: end })
    }
    for (const range of open.values()) done.push(range)
    open.clear()
    for (const [id, range] of next) open.set(id, range)
    if (done.length + open.size > limit) return null
  }
  return [...done, ...open.values()]
}

/** The model map of a workbook. `sheets` in workbook order. */
export function buildModelMap(graph: ReferenceGraph, sheets: MapSheet[], options: ModelMapOptions = {}): ModelMap {
  const ms: Record<string, number> = {}
  let phase = performance.now()
  const lap = (name: string) => {
    const now = performance.now()
    ms[name] = Math.round((now - phase) * 10) / 10
    phase = now
  }
  const known = new Set(sheets.map((sheet) => sheet.sheetId))

  // 1. Which cells are read by some formula.
  const coverage = new Coverage()
  for (const entry of graph.entries) {
    for (const range of entry.ranges) if (known.has(range.sheetId)) coverage.add(range)
    for (const range of entry.dynamic ?? []) if (known.has(range.sheetId)) coverage.add(range)
  }
  coverage.index()
  // Reading any cell of a spill reads the formula that spills it.
  const spillRead = new Set<string>()
  for (const spill of graph.spills) {
    const single = spill.range.startRow === spill.range.endRow && spill.range.startColumn === spill.range.endColumn
    if (!single && coverage.touches(spill.range)) spillRead.add(`${spill.sheetId}!${key(spill.row, spill.column)}`)
  }
  lap('coverage')

  // 2. Roles, per sheet.
  const roles = new Map<string, Map<number, MapRole>>()
  for (const sheet of sheets) roles.set(sheet.sheetId, new Map())
  let formulas = 0
  for (const entry of graph.entries) {
    const sheetRoles = roles.get(entry.sheetId)
    if (!sheetRoles) continue
    formulas++
    const k = key(entry.row, entry.column)
    const read = coverage.has(entry.sheetId, entry.row, entry.column) || spillRead.has(`${entry.sheetId}!${k}`)
    sheetRoles.set(k, read ? 'calc' : 'output')
  }
  let inputs = 0
  for (const sheet of sheets) {
    const sheetRoles = roles.get(sheet.sheetId)!
    for (const [row, column] of sheet.constants) {
      const k = key(row, column)
      if (sheetRoles.has(k) || !coverage.has(sheet.sheetId, row, column)) continue
      sheetRoles.set(k, 'input')
      inputs++
    }
  }
  lap('roles')

  // 3. Blocks: same-role neighbours, by union-find.
  const blocks: Block[] = []
  const blockOfCell = new Map<string, Map<number, number>>()
  for (const sheet of sheets) {
    const sheetRoles = roles.get(sheet.sheetId)!
    const keys = [...sheetRoles.keys()]
    const index = new Map<number, number>()
    keys.forEach((k, i) => index.set(k, i))
    const parent = keys.map((_, i) => i)
    const find = (i: number): number => {
      while (parent[i] !== i) {
        parent[i] = parent[parent[i]]
        i = parent[i]
      }
      return i
    }
    keys.forEach((k, i) => {
      const role = sheetRoles.get(k)
      const column = k % COLUMNS
      for (const neighbour of [column > 0 ? k - 1 : -1, k - COLUMNS]) {
        if (neighbour < 0) continue
        const j = index.get(neighbour)
        if (j === undefined || sheetRoles.get(neighbour) !== role) continue
        const a = find(i)
        const b = find(j)
        if (a !== b) parent[a] = b
      }
    })
    const byRoot = new Map<number, Block>()
    const cellBlocks = new Map<number, number>()
    keys.forEach((k, i) => {
      const root = find(i)
      let block = byRoot.get(root)
      const row = Math.floor(k / COLUMNS)
      const column = k % COLUMNS
      if (!block) {
        block = { id: blocks.length, sheetId: sheet.sheetId, role: sheetRoles.get(k)!, cells: 0, box: { startRow: row, endRow: row, startColumn: column, endColumn: column }, members: [] }
        blocks.push(block)
        byRoot.set(root, block)
      }
      block.cells++
      block.members.push(k)
      const box = block.box
      if (row < box.startRow) box.startRow = row
      if (row > box.endRow) box.endRow = row
      if (column < box.startColumn) box.startColumn = column
      if (column > box.endColumn) box.endColumn = column
      cellBlocks.set(k, block.id)
    })
    blockOfCell.set(sheet.sheetId, cellBlocks)
  }
  lap('blocks')

  // 4. Edges between blocks, one count per formula that reads the block.
  const blocksBySheet = new Map<string, Block[]>()
  for (const block of blocks) {
    let list = blocksBySheet.get(block.sheetId)
    if (!list) blocksBySheet.set(block.sheetId, (list = []))
    list.push(block)
  }
  const bigRangeBlocks = new Map<string, number[]>()
  const blocksReadBy = (range: GraphRange): number[] => {
    const cellBlocks = blockOfCell.get(range.sheetId)
    if (!cellBlocks) return []
    if (area(range) <= SMALL_RANGE) {
      const found = new Set<number>()
      for (let r = range.startRow; r <= range.endRow; r++) {
        for (let c = range.startColumn; c <= range.endColumn; c++) {
          const id = cellBlocks.get(key(r, c))
          if (id !== undefined) found.add(id)
          else if (graph.spills.length) {
            const spill = graph.spillOf({ sheetId: range.sheetId, row: r, column: c })
            const owner = spill ? blockOfCell.get(spill.sheetId)?.get(key(spill.row, spill.column)) : undefined
            if (owner !== undefined) found.add(owner)
          }
        }
      }
      return [...found]
    }
    const id = `${range.sheetId}!${range.startRow},${range.startColumn},${range.endRow},${range.endColumn}`
    let found = bigRangeBlocks.get(id)
    if (!found) {
      found = (blocksBySheet.get(range.sheetId) ?? []).filter((block) => intersects({ sheetId: block.sheetId, ...block.box }, range)).map((block) => block.id)
      bigRangeBlocks.set(id, found)
    }
    return found
  }
  const edgeCounts = new Map<number, number>()
  const EDGE_KEY = blocks.length + 1
  for (const entry of graph.entries) {
    const to = blockOfCell.get(entry.sheetId)?.get(key(entry.row, entry.column))
    if (to === undefined) continue
    const from = new Set<number>()
    for (const range of entry.ranges) for (const id of blocksReadBy(range)) from.add(id)
    for (const range of entry.dynamic ?? []) for (const id of blocksReadBy(range)) from.add(id)
    for (const id of from) {
      if (id === to) continue
      const k = id * EDGE_KEY + to
      edgeCounts.set(k, (edgeCounts.get(k) ?? 0) + 1)
    }
  }
  lap('edges')

  // 5. Fold the smaller, less connected blocks of crowded sheets.
  const degree = new Map<number, number>()
  for (const [k, count] of edgeCounts) {
    const from = Math.floor(k / EDGE_KEY)
    const to = k % EDGE_KEY
    degree.set(from, (degree.get(from) ?? 0) + count)
    degree.set(to, (degree.get(to) ?? 0) + count)
  }
  const sheetCount = Math.max(1, [...blocksBySheet.keys()].length)
  const perSheet = Math.max(6, Math.min(options.maxNodesPerSheet ?? DEFAULT_MAX_PER_SHEET, Math.floor((options.maxNodes ?? DEFAULT_MAX_NODES) / sheetCount)))
  /** Block id -> node id. */
  const nodeOf = new Map<number, number>()
  const nodes: MapNode[] = []
  let folded = 0
  for (const sheet of sheets) {
    const list = blocksBySheet.get(sheet.sheetId) ?? []
    if (!list.length) continue
    const score = (block: Block) => block.cells + 4 * (degree.get(block.id) ?? 0)
    const kept = list.length <= perSheet ? list : [...list].sort((a, b) => score(b) - score(a) || a.id - b.id).slice(0, perSheet - 3)
    const keptIds = new Set(kept.map((block) => block.id))
    for (const block of kept.sort((a, b) => a.box.startRow - b.box.startRow || a.box.startColumn - b.box.startColumn)) {
      const id = nodes.length
      nodeOf.set(block.id, id)
      const ranges = rectangles(sheet.sheetId, block.members, MAX_SELECT) ?? [{ sheetId: sheet.sheetId, ...block.box }]
      nodes.push({
        id,
        sheetId: sheet.sheetId,
        role: block.role,
        label: blockLabel(sheet.text, block.box) ?? address(block.box),
        address: address(block.box),
        ranges,
        cells: block.cells,
        examples: block.role === 'input' ? [] : examplesOf(sheet, block.members),
        folded: 0,
        rank: 0, x: 0, y: 0, width: 0, height: 0,
      })
    }
    // Everything else on the sheet: one node per role.
    for (const role of ['input', 'calc', 'output'] as const) {
      const rest = list.filter((block) => !keptIds.has(block.id) && block.role === role)
      if (!rest.length) continue
      folded += rest.length
      const id = nodes.length
      for (const block of rest) nodeOf.set(block.id, id)
      const members = rest.flatMap((block) => block.members)
      nodes.push({
        id,
        sheetId: sheet.sheetId,
        role,
        label: `${rest.length} more ${ROLE_WORDS[role][rest.length === 1 ? 0 : 1]}`,
        address: `${rest.length} blocks, ${members.length.toLocaleString('en-US')} cells`,
        ranges: rest.slice(0, MAX_SELECT).map((block) => ({ sheetId: sheet.sheetId, ...block.box })),
        cells: members.length,
        examples: role === 'input' ? [] : examplesOf(sheet, members),
        folded: rest.length,
        rank: 0, x: 0, y: 0, width: 0, height: 0,
      })
    }
  }
  for (const block of blocks) block.members = []
  const merged = new Map<number, number>()
  const NODE_KEY = nodes.length + 1
  for (const [k, count] of edgeCounts) {
    const from = nodeOf.get(Math.floor(k / EDGE_KEY))!
    const to = nodeOf.get(k % EDGE_KEY)!
    if (from === to) continue
    const nk = from * NODE_KEY + to
    merged.set(nk, (merged.get(nk) ?? 0) + count)
  }
  const edges: MapEdge[] = [...merged].map(([k, count]) => ({ from: Math.floor(k / NODE_KEY), to: k % NODE_KEY, count, back: false }))
  lap('fold')

  const laneSheets = sheets.filter((sheet) => blocksBySheet.has(sheet.sheetId)).map((sheet) => ({ sheetId: sheet.sheetId, name: sheet.name, blocks: blocksBySheet.get(sheet.sheetId)!.length }))
  const { lanes, width, height } = layoutMap(nodes, edges, laneSheets)
  lap('layout')
  return {
    nodes,
    edges,
    lanes,
    width,
    height,
    stats: { formulas, inputs, blocks: blocks.length, nodes: nodes.length, edges: edges.length, folded, ms },
  }
}

/** Up to three formulas from a block that do different things, as `B5: =SUM(B2:B4)`. */
function examplesOf(sheet: MapSheet, members: number[]): string[] {
  const out: string[] = []
  const seen = new Set<string>()
  const step = Math.max(1, Math.floor(members.length / 40))
  for (let i = 0; i < members.length && out.length < 3 && i < step * 40; i += step) {
    const row = Math.floor(members[i] / COLUMNS)
    const column = members[i] % COLUMNS
    const formula = sheet.formula(row, column)
    if (!formula) continue
    const shape = toRelativeForm(formula, row, column)
    if (seen.has(shape)) continue
    seen.add(shape)
    out.push(`${columnName(column)}${row + 1}: ${formula.length > 120 ? `${formula.slice(0, 119)}…` : formula}`)
  }
  return out
}
