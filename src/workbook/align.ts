/**
 * Sequence alignment for workbook compare: which rows (or columns) of the old
 * sheet correspond to which of the new one, so that one inserted row shows as
 * one inserted row rather than as every row below it changed.
 *
 * Rows are first reduced to integer signatures (equal content, equal number).
 * `matchSequences` then finds a longest common subsequence the way text diff
 * tools do, staying close to linear on real data: common prefix and suffix
 * are matched first, then lines that occur exactly once on both sides anchor
 * the rest (patience diff, LIS of the anchors), gaps between anchors are
 * handled recursively and, once small, by the textbook dynamic programme.
 * `pairGaps` finally pairs leftover rows that are similar but not equal (an
 * edited row), so they are reported as changed cells instead of a delete plus
 * an insert.
 *
 * Pure: no engine, no DOM.
 */

/** Gaps whose area (rows x rows) is at most this go through the exact LCS table. */
const DP_LIMIT = 250_000
/** Gaps paired by similarity (rather than position) when both sides are at most this long. */
const SIMILARITY_LIMIT = 60

/** Pairs `[i, j]` with `a[i] === b[j]`, increasing in both, as long as this method finds. */
export function matchSequences(a: ArrayLike<number>, b: ArrayLike<number>): Array<[number, number]> {
  const pairs: Array<[number, number]> = []
  const visit = (a0: number, a1: number, b0: number, b1: number): void => {
    // Common prefix and suffix.
    while (a0 < a1 && b0 < b1 && a[a0] === b[b0]) pairs.push([a0++, b0++])
    const tail: Array<[number, number]> = []
    while (a0 < a1 && b0 < b1 && a[a1 - 1] === b[b1 - 1]) tail.push([--a1, --b1])
    if (a0 < a1 && b0 < b1) {
      if ((a1 - a0) * (b1 - b0) <= DP_LIMIT) lcsTable(a, b, a0, a1, b0, b1, pairs)
      else {
        const anchors = uniqueAnchors(a, b, a0, a1, b0, b1)
        if (anchors.length) {
          let i = a0
          let j = b0
          for (const [ai, bj] of anchors) {
            visit(i, ai, j, bj)
            pairs.push([ai, bj])
            i = ai + 1
            j = bj + 1
          }
          visit(i, a1, j, b1)
        } else greedy(a, b, a0, a1, b0, b1, pairs)
      }
    }
    for (let k = tail.length - 1; k >= 0; k--) pairs.push(tail[k])
  }
  visit(0, a.length, 0, b.length)
  return pairs
}

/** Exact LCS by dynamic programming over a small gap. */
function lcsTable(a: ArrayLike<number>, b: ArrayLike<number>, a0: number, a1: number, b0: number, b1: number, out: Array<[number, number]>): void {
  const n = a1 - a0
  const m = b1 - b0
  const table = new Uint32Array((n + 1) * (m + 1))
  const w = m + 1
  for (let i = n - 1; i >= 0; i--) {
    for (let j = m - 1; j >= 0; j--) {
      table[i * w + j] = a[a0 + i] === b[b0 + j] ? table[(i + 1) * w + j + 1] + 1 : Math.max(table[(i + 1) * w + j], table[i * w + j + 1])
    }
  }
  let i = 0
  let j = 0
  while (i < n && j < m) {
    if (a[a0 + i] === b[b0 + j]) {
      out.push([a0 + i, b0 + j])
      i++
      j++
    } else if (table[(i + 1) * w + j] >= table[i * w + j + 1]) i++
    else j++
  }
}

/** Values that occur once on each side of the gap, as pairs on the longest increasing run (patience diff). */
function uniqueAnchors(a: ArrayLike<number>, b: ArrayLike<number>, a0: number, a1: number, b0: number, b1: number): Array<[number, number]> {
  const inA = new Map<number, number>()
  for (let i = a0; i < a1; i++) inA.set(a[i], inA.has(a[i]) ? -1 : i)
  const inB = new Map<number, number>()
  for (let j = b0; j < b1; j++) inB.set(b[j], inB.has(b[j]) ? -1 : j)
  const candidates: Array<[number, number]> = []
  for (let i = a0; i < a1; i++) {
    const at = inA.get(a[i])
    const bj = inB.get(a[i])
    if (at === i && bj !== undefined && bj >= 0) candidates.push([i, bj])
  }
  return longestIncreasing(candidates)
}

/** Longest subsequence of pairs (sorted by first) whose second values increase. O(n log n). */
function longestIncreasing(pairs: Array<[number, number]>): Array<[number, number]> {
  const tails: number[] = []
  const previous = new Int32Array(pairs.length).fill(-1)
  for (let k = 0; k < pairs.length; k++) {
    const value = pairs[k][1]
    let low = 0
    let high = tails.length
    while (low < high) {
      const mid = (low + high) >> 1
      if (pairs[tails[mid]][1] < value) low = mid + 1
      else high = mid
    }
    if (low > 0) previous[k] = tails[low - 1]
    tails[low] = k
  }
  const out: Array<[number, number]> = []
  for (let k = tails.length ? tails[tails.length - 1] : -1; k >= 0; k = previous[k]) out.push(pairs[k])
  return out.reverse()
}

/** A large gap with nothing unique in it: match equal values forward, the first one found each time. */
function greedy(a: ArrayLike<number>, b: ArrayLike<number>, a0: number, a1: number, b0: number, b1: number, out: Array<[number, number]>): void {
  const positions = new Map<number, number[]>()
  for (let j = b1 - 1; j >= b0; j--) {
    const list = positions.get(b[j])
    if (list) list.push(j)
    else positions.set(b[j], [j])
  }
  let j = b0
  for (let i = a0; i < a1; i++) {
    const list = positions.get(a[i])
    while (list?.length && list[list.length - 1] < j) list.pop()
    if (list?.length) {
      const at = list.pop()!
      out.push([i, at])
      j = at + 1
    }
  }
}

/** The result of aligning two axes: `pairs` are corresponding (old, new) indices, in order. */
export interface AxisAlignment {
  pairs: Array<[number, number]>
  /** Old indices with no counterpart (deleted). */
  deleted: number[]
  /** New indices with no counterpart (inserted). */
  inserted: number[]
}

/**
 * Turns exact matches into a full alignment: between two matches, leftover old and new
 * items are paired as "changed" (by similarity when the gap is small, by position
 * otherwise) and whatever is left over is deleted or inserted.
 */
export function pairGaps(
  oldCount: number,
  newCount: number,
  matches: Array<[number, number]>,
  similarity?: (oldIndex: number, newIndex: number) => number,
): AxisAlignment {
  const pairs: Array<[number, number]> = []
  const deleted: number[] = []
  const inserted: number[] = []
  let i = 0
  let j = 0
  const gap = (i1: number, j1: number) => {
    const n = i1 - i
    const m = j1 - j
    if (n === 0 || m === 0 || !similarity || n === m || n > SIMILARITY_LIMIT || m > SIMILARITY_LIMIT) {
      const shared = Math.min(n, m)
      for (let k = 0; k < shared; k++) pairs.push([i + k, j + k])
      for (let k = shared; k < n; k++) deleted.push(i + k)
      for (let k = shared; k < m; k++) inserted.push(j + k)
      return
    }
    // Best pairing of the shorter side into the longer one by total similarity (order kept).
    const score = new Float64Array((n + 1) * (m + 1))
    const w = m + 1
    for (let x = n - 1; x >= 0; x--) {
      for (let y = m - 1; y >= 0; y--) {
        score[x * w + y] = Math.max(score[(x + 1) * w + y], score[x * w + y + 1], similarity(i + x, j + y) + score[(x + 1) * w + y + 1])
      }
    }
    let x = 0
    let y = 0
    while (x < n && y < m) {
      const here = score[x * w + y]
      const s = similarity(i + x, j + y)
      if (s > 0 && here === s + score[(x + 1) * w + y + 1]) {
        pairs.push([i + x++, j + y++])
      } else if (here === score[(x + 1) * w + y]) deleted.push(i + x++)
      else inserted.push(j + y++)
    }
    while (x < n) deleted.push(i + x++)
    while (y < m) inserted.push(j + y++)
  }
  for (const [mi, mj] of matches) {
    gap(mi, mj)
    pairs.push([mi, mj])
    i = mi + 1
    j = mj + 1
  }
  gap(oldCount, newCount)
  return { pairs, deleted, inserted }
}

/** Interns strings as small integers (equal strings, equal numbers). */
export class Interner {
  private readonly ids = new Map<string, number>()
  id(text: string): number {
    let id = this.ids.get(text)
    if (id === undefined) {
      id = this.ids.size
      this.ids.set(text, id)
    }
    return id
  }
}
