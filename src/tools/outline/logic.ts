/**
 * Row and column outlines (Group / Ungroup), as plain data.
 *
 * Like Excel, the model is an outline level per row (or column), not a list of
 * groups: grouping adds one to the level of every row in the selection, and the
 * groups shown in the gutter are derived as "maximal runs of rows whose level is
 * at least k". Levels are stored run-length encoded, so a 100,000-row subtotal
 * outline is a few thousand numbers.
 */

/** `[start, end, level]`, inclusive. A list of runs is sorted, non-overlapping and has no level-0 runs. */
export type Run = [start: number, end: number, level: number]

export const MAX_LEVEL = 8

export interface AxisOutline {
  levels: Run[]
  /** Collapsed groups, identified by their level and first index. */
  collapsed: Array<[level: number, start: number]>
  /**
   * Rows (columns) that are hidden because a group was collapsed, as level-1 runs.
   * Rows the user hid by hand are never listed here, so expanding a group does not reveal them.
   */
  hidden: Run[]
  /** Whether the summary row sits below (right of) its detail rows; decides where the +/- button goes. */
  summaryAfter: boolean
}

export interface SheetOutline {
  rows: AxisOutline
  columns: AxisOutline
}

export interface Group {
  level: number
  start: number
  end: number
}

export function emptyAxis(): AxisOutline {
  return { levels: [], collapsed: [], hidden: [], summaryAfter: true }
}

export function emptyOutline(): SheetOutline {
  return { rows: emptyAxis(), columns: emptyAxis() }
}

export function isEmptyOutline(outline: SheetOutline | null | undefined): boolean {
  return !outline || (!outline.rows.levels.length && !outline.columns.levels.length && !outline.rows.hidden.length && !outline.columns.hidden.length)
}

// ---------------------------------------------------------------------- runs

/** Sorts, drops level 0 and merges neighbours of equal level. */
export function normalize(runs: Run[]): Run[] {
  const sorted = runs.filter((run) => run[2] > 0 && run[1] >= run[0]).sort((a, b) => a[0] - b[0])
  const merged: Run[] = []
  for (const run of sorted) {
    const last = merged[merged.length - 1]
    if (last && last[1] + 1 === run[0] && last[2] === run[2]) last[1] = run[1]
    else merged.push([run[0], run[1], run[2]])
  }
  return merged
}

export function levelAt(runs: Run[], index: number): number {
  let low = 0
  let high = runs.length - 1
  while (low <= high) {
    const mid = (low + high) >> 1
    if (runs[mid][1] < index) low = mid + 1
    else if (runs[mid][0] > index) high = mid - 1
    else return runs[mid][2]
  }
  return 0
}

export function maxLevel(runs: Run[]): number {
  let max = 0
  for (const run of runs) max = Math.max(max, run[2])
  return max
}

/** Applies `change` to the level of every index in `start..end`, including indices that have no level yet. */
export function mapLevels(runs: Run[], start: number, end: number, change: (level: number) => number): Run[] {
  const result: Run[] = []
  let cursor = start
  const emit = (from: number, to: number, level: number) => {
    if (to >= from) result.push([from, to, Math.max(0, Math.min(MAX_LEVEL, change(level)))])
  }
  for (const [s, e, level] of runs) {
    if (e < start || s > end) {
      result.push([s, e, level])
      continue
    }
    if (s < start) result.push([s, start - 1, level])
    const from = Math.max(s, start)
    const to = Math.min(e, end)
    emit(cursor, from - 1, 0)
    emit(from, to, level)
    cursor = to + 1
    if (e > end) result.push([end + 1, e, level])
  }
  emit(cursor, end, 0)
  return normalize(result)
}

/**
 * Shifts runs for `count` indices inserted before `at`. A run that surrounds the
 * insertion point grows (`extend`) or is split around the new indices.
 */
export function insertInto(runs: Run[], at: number, count: number, extend = true): Run[] {
  const result: Run[] = []
  for (const [s, e, level] of runs) {
    if (s >= at) result.push([s + count, e + count, level])
    else if (e < at) result.push([s, e, level])
    else if (extend) result.push([s, e + count, level])
    else result.push([s, at - 1, level], [at + count, e + count, level])
  }
  return normalize(result)
}

export function removeFrom(runs: Run[], at: number, count: number): Run[] {
  const last = at + count - 1
  const result: Run[] = []
  for (const [s, e, level] of runs) {
    if (e < at) result.push([s, e, level])
    else if (s > last) result.push([s - count, e - count, level])
    else {
      const keptBefore = Math.max(0, at - s)
      const keptAfter = Math.max(0, e - last)
      if (keptBefore + keptAfter > 0) result.push([Math.min(s, at), Math.min(s, at) + keptBefore + keptAfter - 1, level])
    }
  }
  return normalize(result)
}

/** The runs inside `start..end`, re-based so that `start` becomes 0. */
export function sliceRuns(runs: Run[], start: number, end: number): Run[] {
  const result: Run[] = []
  for (const [s, e, level] of runs) {
    if (e < start || s > end) continue
    result.push([Math.max(s, start) - start, Math.min(e, end) - start, level])
  }
  return result
}

export function pasteRuns(runs: Run[], at: number, slice: Run[]): Run[] {
  return normalize([...runs, ...slice.map(([s, e, level]): Run => [s + at, e + at, level])])
}

/** Every group, outermost first: for each level k, the maximal stretches of indices whose level is at least k. */
export function groupsOf(runs: Run[]): Group[] {
  const groups: Group[] = []
  const top = maxLevel(runs)
  for (let level = 1; level <= top; level++) {
    let open: Group | null = null
    for (const [s, e, runLevel] of runs) {
      if (runLevel < level) continue
      if (open && open.end + 1 === s) open.end = e
      else {
        if (open) groups.push(open)
        open = { level, start: s, end: e }
      }
    }
    if (open) groups.push(open)
  }
  return groups
}

// ------------------------------------------------------------------- editing

export function groupRange(axis: AxisOutline, start: number, end: number): AxisOutline {
  return { ...axis, levels: mapLevels(axis.levels, start, end, (level) => level + 1) }
}

export function ungroupRange(axis: AxisOutline, start: number, end: number): AxisOutline {
  return { ...axis, levels: mapLevels(axis.levels, start, end, (level) => level - 1) }
}

/** Whether grouping `start..end` would change anything (it does not once every index is at the deepest level). */
export function canGroup(axis: AxisOutline, start: number, end: number): boolean {
  for (let i = start; i <= end; i++) {
    const level = levelAt(axis.levels, i)
    if (level < MAX_LEVEL) return true
    // Skip to the end of this run rather than visiting every index of a long selection.
    const run = axis.levels.find((r) => r[0] <= i && r[1] >= i)
    if (run) i = run[1]
  }
  return false
}

export interface VisibilityChange {
  axis: AxisOutline
  /** Index ranges to hide and to show again, inclusive. */
  hide: Array<[number, number]>
  show: Array<[number, number]>
}

function spans(runs: Run[]): Array<[number, number]> {
  return runs.map(([s, e]): [number, number] => [s, e])
}

/**
 * Makes the hidden rows match a set of collapsed groups. Rows inside a collapsed
 * group are hidden unless something else already hides them (`isHidden`: hidden
 * by hand), and only rows this outline hid earlier are shown again.
 */
export function applyCollapsed(axis: AxisOutline, collapsed: Array<[number, number]>, isHidden: (index: number) => boolean): VisibilityChange {
  const groups = groupsOf(axis.levels)
  const valid = collapsed.filter(([level, start]) => groups.some((g) => g.level === level && g.start === start))
  const wanted = normalize(groups
    .filter((g) => valid.some(([level, start]) => g.level === level && g.start === start))
    .map((g): Run => [g.start, g.end, 1]))
  // After normalising, overlapping collapsed groups (a group and one nested in it) may still overlap; flatten them.
  const flat: Run[] = []
  for (const run of wanted) {
    const last = flat[flat.length - 1]
    if (last && run[0] <= last[1] + 1) last[1] = Math.max(last[1], run[1])
    else flat.push([run[0], run[1], 1])
  }
  const hide: Run[] = []
  for (const [s, e] of flat) {
    for (let i = s; i <= e; i++) {
      if (levelAt(axis.hidden, i) || isHidden(i)) continue
      const last = hide[hide.length - 1]
      if (last && last[1] + 1 === i) last[1] = i
      else hide.push([i, i, 1])
    }
  }
  const show: Run[] = []
  const stay: Run[] = []
  for (const [s, e] of axis.hidden) {
    for (let i = s; i <= e; i++) {
      const target = levelAt(flat, i) ? stay : show
      const last = target[target.length - 1]
      if (last && last[1] + 1 === i) last[1] = i
      else target.push([i, i, 1])
    }
  }
  return {
    axis: { ...axis, collapsed: valid, hidden: normalize([...stay, ...hide]) },
    hide: spans(hide),
    show: spans(show),
  }
}

export function isCollapsed(axis: AxisOutline, group: Group): boolean {
  return axis.collapsed.some(([level, start]) => level === group.level && start === group.start)
}

export function setCollapsed(axis: AxisOutline, group: Group, collapse: boolean, isHidden: (index: number) => boolean): VisibilityChange {
  const others = axis.collapsed.filter(([level, start]) => !(level === group.level && start === group.start))
  return applyCollapsed(axis, collapse ? [...others, [group.level, group.start]] : others, isHidden)
}

/** The numbered buttons: level `n` shows everything shallower than `n` and collapses every group at depth `n` or deeper. */
export function showLevel(axis: AxisOutline, level: number, isHidden: (index: number) => boolean): VisibilityChange {
  const collapsed = groupsOf(axis.levels).filter((g) => g.level >= level).map((g): [number, number] => [g.level, g.start])
  return applyCollapsed(axis, collapsed, isHidden)
}

/** After the levels changed: forget collapsed groups that no longer exist and show what only they were hiding. */
export function reconcile(axis: AxisOutline, isHidden: (index: number) => boolean): VisibilityChange {
  return applyCollapsed(axis, axis.collapsed, isHidden)
}

// --------------------------------------------------- following the worksheet

function shiftCollapsed(axis: AxisOutline, map: (start: number) => number | null): Array<[number, number]> {
  const result: Array<[number, number]> = []
  for (const [level, start] of axis.collapsed) {
    const moved = map(start)
    if (moved !== null) result.push([level, moved])
  }
  return result
}

export function insertIndices(axis: AxisOutline, at: number, count: number): AxisOutline {
  return {
    ...axis,
    levels: insertInto(axis.levels, at, count, true),
    // New rows inside a collapsed group are visible; they are not ours to hide.
    hidden: insertInto(axis.hidden, at, count, false),
    collapsed: shiftCollapsed(axis, (start) => (start >= at ? start + count : start)),
  }
}

export function removeIndices(axis: AxisOutline, at: number, count: number): AxisOutline {
  const levels = removeFrom(axis.levels, at, count)
  const groups = groupsOf(levels)
  const collapsed = shiftCollapsed(axis, (start) => (start >= at + count ? start - count : start >= at ? at : start))
    .filter(([level, start]) => groups.some((g) => g.level === level && g.start === start))
  return { ...axis, levels, hidden: removeFrom(axis.hidden, at, count), collapsed }
}

/** Moves `count` indices starting at `from` so that they end up before what was index `to`. */
export function moveIndices(axis: AxisOutline, from: number, count: number, to: number): AxisOutline {
  if (to >= from && to <= from + count) return axis
  const destination = to > from ? to - count : to
  const carry = (runs: Run[]) => pasteRuns(insertInto(removeFrom(runs, from, count), destination, count, false), destination, sliceRuns(runs, from, from + count - 1))
  const levels = carry(axis.levels)
  const groups = groupsOf(levels)
  const collapsed = shiftCollapsed(axis, (start) => {
    if (start >= from && start < from + count) return start - from + destination
    const without = start >= from + count ? start - count : start
    return without >= destination ? without + count : without
  }).filter(([level, start]) => groups.some((g) => g.level === level && g.start === start))
  return { ...axis, levels, hidden: carry(axis.hidden), collapsed }
}

// -------------------------------------------------------------- auto outline

const AGGREGATE = /\b(?:SUM|SUBTOTAL|AVERAGE|COUNT|COUNTA|MAX|MIN|PRODUCT|AGGREGATE)\s*\(([^()]*)\)/gi
const RANGE_REF = /(?<![!A-Za-z0-9_.'])\$?([A-Z]{1,3})\$?(\d+):\$?([A-Z]{1,3})\$?(\d+)(?![A-Za-z0-9_(])/gi

function columnNumber(name: string): number {
  let n = 0
  for (const ch of name.toUpperCase()) n = n * 26 + (ch.charCodeAt(0) - 64)
  return n - 1
}

export interface AutoOutline {
  rows: Run[]
  columns: Run[]
  /** False when the summary formulas sit above (left of) their detail cells. */
  rowsSummaryAfter: boolean
  columnsSummaryAfter: boolean
}

/**
 * Derives an outline from summary formulas, like Excel's Auto Outline: a cell
 * with `=SUM(B2:B5)` directly in line with that range makes rows 2-5 a group
 * when it sits above or below them, and columns a group when it sits to their
 * side. Ranges nested inside larger ones become deeper levels.
 *
 * @param formulas formula text per cell (`null` for cells without one)
 * @param origin sheet position of `formulas[0][0]`
 */
export function autoOutline(formulas: (string | null)[][], origin: { row: number; column: number } = { row: 0, column: 0 }): AutoOutline {
  const rowSpans = new Map<string, [number, number]>()
  const columnSpans = new Map<string, [number, number]>()
  let rowsBefore = 0
  let rowsAfter = 0
  let columnsBefore = 0
  let columnsAfter = 0
  for (let r = 0; r < formulas.length; r++) {
    const line = formulas[r]
    for (let c = 0; c < line.length; c++) {
      const formula = line[c]
      if (!formula || formula.length < 8) continue
      const row = origin.row + r
      const column = origin.column + c
      AGGREGATE.lastIndex = 0
      for (let call = AGGREGATE.exec(formula); call; call = AGGREGATE.exec(formula)) {
        RANGE_REF.lastIndex = 0
        for (let ref = RANGE_REF.exec(call[1]); ref; ref = RANGE_REF.exec(call[1])) {
          const c1 = Math.min(columnNumber(ref[1]), columnNumber(ref[3]))
          const c2 = Math.max(columnNumber(ref[1]), columnNumber(ref[3]))
          const r1 = Math.min(Number(ref[2]), Number(ref[4])) - 1
          const r2 = Math.max(Number(ref[2]), Number(ref[4])) - 1
          if (column >= c1 && column <= c2 && (row > r2 || row < r1)) {
            rowSpans.set(`${r1}:${r2}`, [r1, r2])
            if (row > r2) rowsAfter += 1
            else rowsBefore += 1
          } else if (row >= r1 && row <= r2 && (column > c2 || column < c1)) {
            columnSpans.set(`${c1}:${c2}`, [c1, c2])
            if (column > c2) columnsAfter += 1
            else columnsBefore += 1
          }
        }
      }
    }
  }
  const toRuns = (found: Map<string, [number, number]>) => {
    let runs: Run[] = []
    for (const [start, end] of found.values()) runs = mapLevels(runs, start, end, (level) => level + 1)
    return runs
  }
  return {
    rows: toRuns(rowSpans),
    columns: toRuns(columnSpans),
    rowsSummaryAfter: rowsAfter >= rowsBefore,
    columnsSummaryAfter: columnsAfter >= columnsBefore,
  }
}

// --------------------------------------------------------------- persistence

function cleanAxis(value: unknown): AxisOutline {
  const axis = (value ?? {}) as Partial<AxisOutline>
  const runs = (list: unknown): Run[] => (Array.isArray(list)
    ? normalize(list.filter((run): run is Run => Array.isArray(run) && run.length === 3 && run.every((n) => Number.isInteger(n) && n >= 0))
      .map(([s, e, level]): Run => [s, e, Math.min(level, MAX_LEVEL)]))
    : [])
  return {
    levels: runs(axis.levels),
    hidden: runs(axis.hidden),
    collapsed: Array.isArray(axis.collapsed)
      ? axis.collapsed.filter((pair): pair is [number, number] => Array.isArray(pair) && pair.length === 2 && pair.every((n) => Number.isInteger(n)))
      : [],
    summaryAfter: axis.summaryAfter !== false,
  }
}

/** Reads an outline from saved data, tolerating anything malformed. */
export function cleanOutline(value: unknown): SheetOutline {
  const outline = (value ?? {}) as Partial<SheetOutline>
  return { rows: cleanAxis(outline.rows), columns: cleanAxis(outline.columns) }
}
