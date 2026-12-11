/**
 * Lays out the model map: one horizontal swimlane per sheet (workbook order),
 * columns by rank. Inputs are rank 0; a calculation sits one column right of the
 * furthest block it reads; outputs share the last column. Loops are broken where
 * Kahn's algorithm gets stuck, and edges that end up pointing left are marked
 * `back` so they can be drawn as arcs. Inside a lane and column, blocks are
 * stacked in sheet order (top to bottom, then left to right), wrapping into
 * sub-columns after MAX_STACK so a crowded sheet grows sideways, not into a tower.
 *
 * Pure, and in place: sets rank, x, y, width and height on the nodes and `back` on the edges.
 */
import type { MapEdge, MapLane, MapNode } from './model'

export const NODE_WIDTH = 190
export const NODE_HEIGHT = 50
export const COLUMN_GAP = 90
export const ROW_GAP = 14
export const LANE_LABEL = 150
export const LANE_TOP = 30
export const LANE_BOTTOM = 18
export const MARGIN = 16
/** Blocks stacked in one column of a lane before it wraps into another sub-column. */
export const MAX_STACK = 6
const SUB_GAP = 16

export function layoutMap(nodes: MapNode[], edges: MapEdge[], sheets: Array<{ sheetId: string; name: string; blocks: number }>): { lanes: MapLane[]; width: number; height: number } {
  // Ranks: longest path from the inputs, with loops broken.
  const incoming = new Map<number, number[]>()
  const outgoing = new Map<number, number[]>()
  for (const edge of edges) {
    ;(incoming.get(edge.to) ?? incoming.set(edge.to, []).get(edge.to)!).push(edge.from)
    ;(outgoing.get(edge.from) ?? outgoing.set(edge.from, []).get(edge.from)!).push(edge.to)
  }
  const rank = new Map<number, number>()
  const waiting = new Map(nodes.map((node) => [node.id, node.role === 'input' ? 0 : (incoming.get(node.id)?.length ?? 0)]))
  const queue = nodes.filter((node) => waiting.get(node.id) === 0).map((node) => node.id)
  for (const id of queue) rank.set(id, 0)
  const settle = (id: number) => {
    for (const next of outgoing.get(id) ?? []) {
      if (rank.has(next) && nodes[next].role === 'input') continue
      rank.set(next, Math.max(rank.get(next) ?? 0, (rank.get(id) ?? 0) + 1))
      const left = (waiting.get(next) ?? 0) - 1
      waiting.set(next, left)
      if (left === 0) queue.push(next)
    }
  }
  for (let i = 0; i < queue.length; i++) {
    settle(queue[i])
    // Stuck on a loop: release the waiting node with the most ranked predecessors, in sheet order.
    if (i === queue.length - 1 && queue.length < nodes.length) {
      const stuck = nodes.filter((node) => (waiting.get(node.id) ?? 0) > 0 && !queue.includes(node.id))
      if (!stuck.length) break
      const pick = stuck.reduce((best, node) => {
        const ready = (incoming.get(node.id) ?? []).filter((from) => queue.includes(from)).length
        const bestReady = (incoming.get(best.id) ?? []).filter((from) => queue.includes(from)).length
        return ready > bestReady ? node : best
      })
      waiting.set(pick.id, 0)
      if (!rank.has(pick.id)) rank.set(pick.id, 1)
      queue.push(pick.id)
    }
  }
  let lastCalc = 0
  for (const node of nodes) {
    node.rank = node.role === 'input' ? 0 : Math.max(1, rank.get(node.id) ?? 1)
    if (node.role !== 'output') lastCalc = Math.max(lastCalc, node.rank)
  }
  for (const node of nodes) if (node.role === 'output') node.rank = lastCalc + 1
  for (const edge of edges) edge.back = nodes[edge.to].rank <= nodes[edge.from].rank
  const columns = Math.max(1, ...nodes.map((node) => node.rank + 1))

  // Lanes: stack each column's blocks in sheet order; a tall stack wraps into side-by-side sub-columns.
  const perLane = sheets.map((sheet) => {
    const stacks = new Map<number, MapNode[]>()
    for (const node of nodes) if (node.sheetId === sheet.sheetId) (stacks.get(node.rank) ?? stacks.set(node.rank, []).get(node.rank)!).push(node)
    for (const stack of stacks.values()) {
      // Folded nodes ("12 more …") go last in their column.
      stack.sort((a, b) => (a.folded ? 1 : 0) - (b.folded ? 1 : 0) || a.ranges[0].startRow - b.ranges[0].startRow || a.ranges[0].startColumn - b.ranges[0].startColumn)
    }
    return stacks
  })
  const subColumns = Array.from({ length: columns }, (_, rank) => Math.max(1, ...perLane.map((stacks) => Math.ceil((stacks.get(rank)?.length ?? 0) / MAX_STACK))))
  const columnX: number[] = []
  let x = MARGIN + LANE_LABEL
  for (let rank = 0; rank < columns; rank++) {
    columnX.push(x)
    x += subColumns[rank] * (NODE_WIDTH + SUB_GAP) - SUB_GAP + COLUMN_GAP
  }
  const lanes: MapLane[] = []
  let y = MARGIN
  sheets.forEach((sheet, laneIndex) => {
    let tallest = 1
    for (const [rank, stack] of perLane[laneIndex]) {
      const wrap = Math.ceil(stack.length / subColumns[rank])
      stack.forEach((node, i) => {
        node.width = NODE_WIDTH
        node.height = NODE_HEIGHT
        node.x = columnX[rank] + Math.floor(i / wrap) * (NODE_WIDTH + SUB_GAP)
        node.y = y + LANE_TOP + (i % wrap) * (NODE_HEIGHT + ROW_GAP)
      })
      tallest = Math.max(tallest, wrap)
    }
    const height = LANE_TOP + tallest * (NODE_HEIGHT + ROW_GAP) - ROW_GAP + LANE_BOTTOM
    lanes.push({ sheetId: sheet.sheetId, name: sheet.name, y, height, blocks: sheet.blocks })
    y += height + 8
  })
  return { lanes, width: x - COLUMN_GAP + MARGIN, height: y - 8 + MARGIN }
}
