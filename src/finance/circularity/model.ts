/**
 * Circularity state, pure: from the circular-reference cells the engine reported after a
 * calculation (with the statistics ./hook.ts adds), the workbook's iteration settings and
 * the circuit breaker, work out the loops, how each one calculated, the chip's text and
 * whether to suggest breaking the loop. No Univer, no DOM.
 */
import type { CircularStats } from './hook'

export interface CircularRecord extends CircularStats {
  sheetId: string
  row: number
  column: number
  /** The engine's strongly connected group. */
  groupId: string
  iterations: number
  converged?: boolean
}

export interface IterationSettings {
  iterativeCalculation: boolean
  maxIterations: number
  maxChange: number
}

export interface BreakerInfo {
  /** The defined name (`CircBreaker`). */
  name: string
  sheetId: string
  row: number
  column: number
  /** What the switch cell holds (1 = loop live, 0 = broken); null when it is not 0/1. */
  value: number | null
}

export type GroupStatus = 'converged' | 'not-converged' | 'diverging' | 'error' | 'off' | 'broken' | 'stored'

export interface GroupView {
  groupId: string
  cells: Array<{ sheetId: string; row: number; column: number }>
  status: GroupStatus
  iterations: number
  /** Largest change in the last iteration; null when unknown. */
  lastChange: number | null
  changes: number[]
  error: string | null
}

/** Groups of the same rows on one sheet: one loop per period of a schedule is one loop here. */
export interface LoopView {
  id: string
  sheetId: string
  rows: number[]
  groups: GroupView[]
  cellCount: number
  status: GroupStatus
  iterations: number
  lastChange: number | null
}

export type ChipTone = 'ok' | 'warning' | 'error' | 'info'

export interface CircularityState {
  /** No loops at all (the chip is hidden). */
  none: boolean
  iterative: boolean
  settings: IterationSettings
  breaker: BreakerInfo | null
  loops: LoopView[]
  /** Text of the chip; empty when hidden. */
  chip: string
  tone: ChipTone
  /** Some loop is diverging or ended in an error: suggest breaking it (never done automatically). */
  suggestBreak: boolean
}

/** How the changes of the last iterations move: settling, growing, or neither. */
export type Trend = 'settling' | 'growing' | 'stuck' | 'unknown'

/** Looks at the largest changes of the last iterations (NaN/null = a value changed type). */
export function trendOf(changes: ReadonlyArray<number | null>): Trend {
  const tail = changes.slice(-8).map((c) => (c === null ? Number.NaN : c))
  if (tail.length < 3) return 'unknown'
  if (tail.some((c) => !Number.isFinite(c))) return 'growing'
  let up = 0
  let down = 0
  for (let i = 1; i < tail.length; i++) {
    if (tail[i] > tail[i - 1] * (1 + 1e-9)) up++
    else if (tail[i] < tail[i - 1] * (1 - 1e-9)) down++
  }
  const first = tail[0]
  const last = tail[tail.length - 1]
  if (up >= (tail.length - 1) * 0.75 && last > first * 1.5) return 'growing'
  return down >= (tail.length - 1) * 0.75 && last < first ? 'settling' : 'stuck'
}

const finiteOrNull = (value: number | null | undefined): number | null => (typeof value === 'number' && Number.isFinite(value) ? value : null)

export function groupStatus(record: CircularRecord, iterative: boolean, changes: ReadonlyArray<number | null>): GroupStatus {
  if (record.broken) return 'broken'
  if (!iterative) return 'off'
  if (record.error) return 'error'
  if (record.converged === undefined) return 'stored'
  if (record.converged) return 'converged'
  return trendOf(changes) === 'growing' ? 'diverging' : 'not-converged'
}

const WORST: GroupStatus[] = ['error', 'diverging', 'not-converged', 'off', 'stored', 'broken', 'converged']

export function worst(statuses: GroupStatus[]): GroupStatus {
  return WORST.find((status) => statuses.includes(status)) ?? 'converged'
}

/** Numbers as the chip shows them: 0.37, 0.0004, 1.3E+29. */
export function showChange(value: number | null): string {
  if (value === null || !Number.isFinite(value)) return '—'
  if (value === 0) return '0'
  const abs = Math.abs(value)
  if (abs >= 1e6 || abs < 1e-4) return value.toExponential(1).replace('e', 'E')
  return Number(value.toPrecision(2)).toString()
}

export function circularityState(records: readonly CircularRecord[], settings: IterationSettings, breaker: BreakerInfo | null): CircularityState {
  const iterative = settings.iterativeCalculation
  const byGroup = new Map<string, CircularRecord[]>()
  for (const record of records) {
    const list = byGroup.get(record.groupId) ?? []
    list.push(record)
    byGroup.set(record.groupId, list)
  }
  const groups: GroupView[] = []
  for (const [groupId, list] of byGroup) {
    const cells = list.map(({ sheetId, row, column }) => ({ sheetId, row, column }))
      .sort((a, b) => a.sheetId.localeCompare(b.sheetId) || a.row - b.row || a.column - b.column)
    const withChanges = list.find((r) => Array.isArray(r.changes))
    const changes = (withChanges?.changes ?? []).map((c) => (typeof c === 'number' ? c : Number.NaN))
    const head = list[0]
    const status = groupStatus({ ...head, broken: list.some((r) => r.broken), error: list.find((r) => r.error)?.error }, iterative, changes)
    groups.push({
      groupId,
      cells,
      status,
      iterations: Math.max(...list.map((r) => r.iterations ?? 0)),
      lastChange: finiteOrNull(list.find((r) => typeof r.lastChange === 'number')?.lastChange ?? null),
      changes,
      error: list.find((r) => r.error)?.error ?? null,
    })
  }

  // One loop per sheet and set of rows (a debt schedule has one group per period).
  const loopMap = new Map<string, LoopView>()
  for (const group of groups) {
    const sheetId = group.cells[0]?.sheetId ?? ''
    const sheets = new Set(group.cells.map((c) => c.sheetId))
    const rows = [...new Set(group.cells.map((c) => c.row))].sort((a, b) => a - b)
    const loopKey = `${[...sheets].sort().join(',')}|${rows.join(',')}`
    let loop = loopMap.get(loopKey)
    if (!loop) {
      loop = { id: loopKey, sheetId, rows, groups: [], cellCount: 0, status: 'converged', iterations: 0, lastChange: null }
      loopMap.set(loopKey, loop)
    }
    loop.groups.push(group)
  }
  const loops = [...loopMap.values()]
  for (const loop of loops) {
    loop.groups.sort((a, b) => (a.cells[0]?.column ?? 0) - (b.cells[0]?.column ?? 0))
    loop.cellCount = loop.groups.reduce((n, g) => n + g.cells.length, 0)
    loop.status = worst(loop.groups.map((g) => g.status))
    loop.iterations = Math.max(0, ...loop.groups.map((g) => g.iterations))
    const changes = loop.groups.map((g) => g.lastChange).filter((c): c is number => c !== null)
    loop.lastChange = changes.length ? Math.max(...changes) : null
  }
  loops.sort((a, b) => WORST.indexOf(a.status) - WORST.indexOf(b.status) || a.sheetId.localeCompare(b.sheetId) || (a.rows[0] ?? 0) - (b.rows[0] ?? 0))

  const state: CircularityState = { none: loops.length === 0, iterative, settings, breaker, loops, chip: '', tone: 'info', suggestBreak: false }
  if (state.none) return state
  const statuses = loops.map((l) => l.status)
  const overall = worst(statuses)
  const unconverged = loops.filter((l) => l.status === 'not-converged' || l.status === 'diverging' || l.status === 'error')
  const largest = (list: LoopView[]) => {
    const values = list.map((l) => l.lastChange).filter((c): c is number => c !== null)
    return values.length ? Math.max(...values) : null
  }
  state.suggestBreak = statuses.includes('diverging') || statuses.includes('error')
  const breakerOff = breaker?.value === 0
  if (statuses.every((s) => s === 'broken') || (breakerOff && overall === 'converged')) {
    state.chip = `Circular: broken (${breaker?.name ?? 'breaker'} = 0)`
    state.tone = 'info'
  } else if (overall === 'error') {
    const error = loops.flatMap((l) => l.groups).find((g) => g.error)?.error ?? '#NUM!'
    state.chip = `Circular: NOT converged (${error})`
    state.tone = 'error'
  } else if (overall === 'diverging') {
    state.chip = `Circular: diverging (Δ ${showChange(largest(unconverged))})`
    state.tone = 'error'
  } else if (overall === 'not-converged') {
    state.chip = `Circular: NOT converged (Δ ${showChange(largest(unconverged))})`
    state.tone = 'warning'
  } else if (overall === 'off') {
    state.chip = 'Circular references (iteration off)'
    state.tone = 'warning'
  } else if (overall === 'stored') {
    state.chip = 'Circular: values as saved'
    state.tone = 'info'
  } else {
    const iterations = Math.max(...loops.map((l) => l.iterations))
    state.chip = `Circular: converged in ${iterations} it.`
    state.tone = 'ok'
  }
  return state
}

/** "Converged in 6 iterations (last change 0.0006)" and so on, for the panel. */
export function describeStatus(loop: Pick<LoopView, 'status' | 'iterations' | 'lastChange'> & { error?: string | null }, settings: IterationSettings): string {
  const change = loop.lastChange === null ? '' : ` (last change ${showChange(loop.lastChange)})`
  switch (loop.status) {
    case 'converged': return `Converged in ${loop.iterations} iteration${loop.iterations === 1 ? '' : 's'}${change}`
    case 'not-converged': return `Not converged after ${loop.iterations} iterations${change}; the limit is a change of ${settings.maxChange} or less`
    case 'diverging': return `Diverging: the change grows with every iteration${change}`
    case 'error': return `Ends in an error value${loop.error ? ` (${loop.error})` : ''}`
    case 'off': return 'Not calculated: iterative calculation is off, so the cells keep their last values'
    case 'broken': return 'Broken by the circuit breaker: calculated without the loop'
    case 'stored': return 'Values as saved in the file (not recalculated since it was opened)'
  }
}
