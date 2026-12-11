/**
 * The Layout helper for dashboards: snap floating objects to a grid, align and
 * distribute them, make them the same size. Pure: boxes in, boxes out (same
 * order). Boxes are sheet pixels, as drawings' `transform` (headers included).
 */
export interface Box {
  left: number
  top: number
  width: number
  height: number
}

export type AlignEdge = 'left' | 'center' | 'right' | 'top' | 'middle' | 'bottom'

const snapTo = (value: number, grid: number, origin: number) => origin + Math.round((value - origin) / grid) * grid

/**
 * Snaps each box's top-left corner and size to the grid. `origin` is where the
 * grid starts (the corner of cell A1: the header sizes), so a 20 px grid lines
 * objects up with default rows.
 */
export function snapToGrid(boxes: readonly Box[], grid: number, origin = { x: 0, y: 0 }): Box[] {
  if (!(grid > 0)) return boxes.map((box) => ({ ...box }))
  return boxes.map((box) => {
    const left = snapTo(box.left, grid, origin.x)
    const top = snapTo(box.top, grid, origin.y)
    const right = snapTo(box.left + box.width, grid, origin.x)
    const bottom = snapTo(box.top + box.height, grid, origin.y)
    return { left, top, width: Math.max(grid, right - left), height: Math.max(grid, bottom - top) }
  })
}

/** Aligns boxes to the outermost edge (or the centre line) of the selection, as Office does. */
export function align(boxes: readonly Box[], edge: AlignEdge): Box[] {
  if (boxes.length < 2) return boxes.map((box) => ({ ...box }))
  const minX = Math.min(...boxes.map((b) => b.left))
  const maxX = Math.max(...boxes.map((b) => b.left + b.width))
  const minY = Math.min(...boxes.map((b) => b.top))
  const maxY = Math.max(...boxes.map((b) => b.top + b.height))
  return boxes.map((box) => {
    switch (edge) {
      case 'left': return { ...box, left: minX }
      case 'right': return { ...box, left: maxX - box.width }
      case 'center': return { ...box, left: Math.round((minX + maxX) / 2 - box.width / 2) }
      case 'top': return { ...box, top: minY }
      case 'bottom': return { ...box, top: maxY - box.height }
      case 'middle': return { ...box, top: Math.round((minY + maxY) / 2 - box.height / 2) }
    }
  })
}

/**
 * Spreads boxes so the gaps between them are equal, keeping the first and last
 * (by position) where they are. Needs three or more.
 */
export function distribute(boxes: readonly Box[], axis: 'horizontal' | 'vertical'): Box[] {
  const out = boxes.map((box) => ({ ...box }))
  if (boxes.length < 3) return out
  const start = axis === 'horizontal' ? 'left' : 'top'
  const size = axis === 'horizontal' ? 'width' : 'height'
  const order = out.map((_, i) => i).sort((a, b) => out[a][start] - out[b][start])
  const first = out[order[0]]
  const last = out[order[order.length - 1]]
  const span = last[start] + last[size] - first[start]
  const total = order.reduce((sum, i) => sum + out[i][size], 0)
  const gap = (span - total) / (order.length - 1)
  let at = first[start] + first[size] + gap
  for (const i of order.slice(1, -1)) {
    out[i][start] = Math.round(at)
    at += out[i][size] + gap
  }
  return out
}

/** Gives every box the size of the first (the one clicked first), in width, height or both. */
export function equalSize(boxes: readonly Box[], dimension: 'width' | 'height' | 'both', reference = 0): Box[] {
  const ref = boxes[reference]
  if (!ref) return []
  return boxes.map((box) => ({
    ...box,
    width: dimension === 'height' ? box.width : ref.width,
    height: dimension === 'width' ? box.height : ref.height,
  }))
}

export type LayoutAction =
  | { kind: 'snap'; grid: number }
  | { kind: 'align'; edge: AlignEdge }
  | { kind: 'distribute'; axis: 'horizontal' | 'vertical' }
  | { kind: 'size'; dimension: 'width' | 'height' | 'both' }

export function applyLayout(boxes: readonly Box[], action: LayoutAction, origin = { x: 0, y: 0 }): Box[] {
  switch (action.kind) {
    case 'snap': return snapToGrid(boxes, action.grid, origin)
    case 'align': return align(boxes, action.edge)
    case 'distribute': return distribute(boxes, action.axis)
    case 'size': return equalSize(boxes, action.dimension)
  }
}
