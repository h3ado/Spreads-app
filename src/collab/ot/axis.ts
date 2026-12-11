/**
 * Row and column index arithmetic for the structural mutations (insert, remove,
 * move rows or columns), modelled exactly on what Univer's handlers do to the
 * row/column data and the cell matrix: insert shifts every index at or after the
 * insertion point, remove deletes a block and shifts what follows up, move is
 * `moveMatrixArray` (the block is taken out and put back before `to`, in
 * pre-move coordinates).
 */

export type Axis = 'row' | 'col'

export type Structural =
  | { kind: 'insert'; sheet: string; axis: Axis; at: number; count: number }
  | { kind: 'remove'; sheet: string; axis: Axis; at: number; count: number }
  | { kind: 'move'; sheet: string; axis: Axis; from: number; count: number; to: number }

/** A piece of the source axis [start, end] (end may be Infinity) and where it goes: an offset, or null when removed. */
interface Segment {
  start: number
  end: number
  delta: number | null
}

export function segments(op: Structural): Segment[] {
  if (op.kind === 'insert') return [{ start: 0, end: op.at - 1, delta: 0 }, { start: op.at, end: Infinity, delta: op.count }]
  if (op.kind === 'remove') {
    return [
      { start: 0, end: op.at - 1, delta: 0 },
      { start: op.at, end: op.at + op.count - 1, delta: null },
      { start: op.at + op.count, end: Infinity, delta: -op.count },
    ]
  }
  const { from, count, to } = op
  if (to < from) {
    return [
      { start: 0, end: to - 1, delta: 0 },
      { start: to, end: from - 1, delta: count },
      { start: from, end: from + count - 1, delta: to - from },
      { start: from + count, end: Infinity, delta: 0 },
    ]
  }
  if (to <= from + count) return [{ start: 0, end: Infinity, delta: 0 }]
  return [
    { start: 0, end: from - 1, delta: 0 },
    { start: from, end: from + count - 1, delta: to - count - from },
    { start: from + count, end: to - 1, delta: -count },
    { start: to, end: Infinity, delta: 0 },
  ]
}

/** New index of `index`, or null when the operation removed it. */
export function mapIndex(op: Structural, index: number): number | null {
  for (const segment of segments(op)) {
    if (index >= segment.start && index <= segment.end) return segment.delta === null ? null : index + segment.delta
  }
  return index
}

/** New positions of the indices start..end (inclusive), as sorted, merged runs. */
export function mapInterval(op: Structural, start: number, end: number): Array<[number, number]> {
  const runs: Array<[number, number]> = []
  for (const segment of segments(op)) {
    const s = Math.max(start, segment.start)
    const e = Math.min(end, segment.end)
    if (s > e || segment.delta === null) continue
    runs.push([s + segment.delta, e + segment.delta])
  }
  runs.sort((a, b) => a[0] - b[0])
  const merged: Array<[number, number]> = []
  for (const run of runs) {
    const last = merged[merged.length - 1]
    if (last && run[0] <= last[1] + 1) last[1] = Math.max(last[1], run[1])
    else merged.push([run[0], run[1]])
  }
  return merged
}

/** The span of indices a move rearranges: [lo, hi). Outside it nothing changes. */
export function moveRegion(op: Extract<Structural, { kind: 'move' }>): [number, number] {
  return [Math.min(op.from, op.to), Math.max(op.from + op.count, op.to)]
}

/** Whether the operation maps every index in [start, end] by the same offset (none removed). */
export function uniformOver(op: Structural, start: number, end: number): boolean {
  let delta: number | null | undefined
  for (const segment of segments(op)) {
    const s = Math.max(start, segment.start)
    const e = Math.min(end, segment.end)
    if (s > e) continue
    if (segment.delta === null) return false
    if (delta === undefined) delta = segment.delta
    else if (delta !== segment.delta) return false
  }
  return true
}

/** Remaps the integer keys of a sparse array object (Univer's IObjectArrayPrimitiveType); removed keys are dropped. */
export function remapKeys<T>(object: Record<string, T> | null | undefined, op: Structural): Record<string, T> {
  const out: Record<string, T> = {}
  if (!object) return out
  for (const [key, value] of Object.entries(object)) {
    const index = Number(key)
    if (!Number.isInteger(index)) {
      out[key] = value
      continue
    }
    const next = mapIndex(op, index)
    if (next !== null) out[next] = value
  }
  return out
}

/** Interval difference: the parts of [a1, a2] not in [b1, b2]. */
export function subtractInterval(a1: number, a2: number, b1: number, b2: number): Array<[number, number]> {
  if (b2 < a1 || b1 > a2) return [[a1, a2]]
  const out: Array<[number, number]> = []
  if (a1 < b1) out.push([a1, b1 - 1])
  if (a2 > b2) out.push([b2 + 1, a2])
  return out
}
