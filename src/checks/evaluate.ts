/**
 * Runs check rules against cell values. Pure: the values come through a
 * `CheckReader` (the live sheet on the UI thread, plain data in tests), and a
 * custom formula's result is worked out by the formula engine beforehand
 * (runner.ts) and passed in.
 */
import { columnName } from '../io/a1'
import { rangeOf } from '../links/model'
import type { CheckResult, CheckRule, FailingCell } from './model'

export type CheckValue = number | string | boolean | null | { error: string }

export interface CheckReader {
  /** Sheet id for a sheet name (case-insensitive), or null. */
  sheetIdOf(name: string): string | null
  value(sheetId: string, row: number, column: number): CheckValue
  /** Last used row and column of a sheet, for whole-column/row references. */
  extent(sheetId: string): { endRow: number; endColumn: number }
}

export interface ResolvedRange {
  sheetId: string
  startRow: number
  endRow: number
  startColumn: number
  endColumn: number
}

/** Most cells marked per rule; counts stay exact. */
export const MARK_LIMIT = 2000
/** Most cells one rule reads. */
const READ_LIMIT = 1_000_000
const NOISE = 1e-9

/** `Sheet 1'!A1:B2`, `Model!B2`, `B2:B10`, `A:A` on the rule's sheet. */
export function resolveRef(text: string | undefined, defaultSheetId: string, reader: CheckReader): ResolvedRange | null {
  if (!text) return null
  const trimmed = text.trim().replace(/^=/, '')
  const m = /^(?:'((?:[^']|'')+)'|([^'!]+))!(.+)$/.exec(trimmed)
  const sheetId = m ? reader.sheetIdOf((m[1] ?? m[2]).replace(/''/g, "'")) : defaultSheetId
  if (!sheetId) return null
  const extent = reader.extent(sheetId)
  const range = rangeOf(m ? m[3] : trimmed, Math.max(0, extent.endRow), Math.max(0, extent.endColumn))
  return range ? { sheetId, ...range } : null
}

export const isErrorValue = (value: CheckValue): value is { error: string } => typeof value === 'object' && value !== null
const isBlank = (value: CheckValue) => value === null || value === ''

function* cellsOf(range: ResolvedRange): Generator<FailingCell> {
  let n = 0
  for (let row = range.startRow; row <= range.endRow; row++) {
    for (let column = range.startColumn; column <= range.endColumn; column++) {
      if (++n > READ_LIMIT) return
      yield { sheetId: range.sheetId, row, column }
    }
  }
}

const numberOf = (value: CheckValue): number | null => {
  if (typeof value === 'number') return value
  if (typeof value === 'boolean') return null
  return null
}

const show = (value: CheckValue) => (value === null ? '(blank)' : isErrorValue(value) ? value.error : typeof value === 'boolean' ? (value ? 'TRUE' : 'FALSE') : String(value))
const address = (cell: FailingCell) => `${columnName(cell.column)}${cell.row + 1}`
const within = (a: number, b: number, tolerance: number) => Math.abs(a - b) <= tolerance + NOISE * Math.max(1, Math.abs(a), Math.abs(b))

export function evaluateRule(rule: CheckRule, reader: CheckReader, formulaResult?: CheckValue): CheckResult {
  const base = { id: rule.id, name: rule.name, kind: rule.kind, severity: rule.severity }
  if (rule.enabled === false) return { ...base, status: 'off', detail: 'Off', cells: [], failed: 0 }
  const invalid = (detail: string): CheckResult => ({ ...base, status: 'invalid', detail, cells: [], failed: 0 })
  const failures: FailingCell[] = []
  let failed = 0
  let firstProblem = ''
  const fail = (cell: FailingCell, problem: string) => {
    failed++
    if (failures.length < MARK_LIMIT) failures.push(cell)
    if (!firstProblem) firstProblem = problem
  }
  const result = (summary: () => string): CheckResult => (failed
    ? { ...base, status: 'fail', detail: rule.message || summary(), cells: failures, failed }
    : { ...base, status: 'pass', detail: 'Passed', cells: [], failed: 0 })
  const tolerance = Math.abs(rule.tolerance ?? 0)

  if (rule.kind === 'formula') {
    if (!rule.formula) return invalid('No formula')
    const marked = resolveRef(rule.range, rule.sheetId, reader)
    const ok = formulaResult === true || (typeof formulaResult === 'number' && formulaResult !== 0) || (typeof formulaResult === 'string' && formulaResult.toUpperCase() === 'TRUE')
    if (ok) return result(() => '')
    const cells = marked ? [...cellsOf(marked)].slice(0, MARK_LIMIT) : []
    failures.push(...cells)
    failed = Math.max(1, cells.length)
    return { ...base, status: 'fail', detail: rule.message || `The formula gives ${formulaResult === undefined ? 'no result' : show(formulaResult)}`, cells: failures, failed }
  }

  const range = resolveRef(rule.range, rule.sheetId, reader)
  if (!range) return invalid(`The range "${rule.range ?? ''}" is not a reference here`)

  switch (rule.kind) {
    case 'equals': {
      const other = rule.other ? resolveRef(rule.other, rule.sheetId, reader) : null
      if (rule.other && !other) return invalid(`"${rule.other}" is not a reference here`)
      if (!other && rule.expected === undefined) return invalid('Nothing to compare with')
      const rows = range.endRow - range.startRow
      const columns = range.endColumn - range.startColumn
      const single = other && other.startRow === other.endRow && other.startColumn === other.endColumn
      if (other && !single && (other.endRow - other.startRow !== rows || other.endColumn - other.startColumn !== columns)) return invalid('A and B are not the same size')
      for (const cell of cellsOf(range)) {
        const a = reader.value(cell.sheetId, cell.row, cell.column)
        const b: CheckValue = other
          ? reader.value(other.sheetId, single ? other.startRow : other.startRow + cell.row - range.startRow, single ? other.startColumn : other.startColumn + cell.column - range.startColumn)
          : rule.expected!
        const x = numberOf(a)
        const y = numberOf(b)
        const same = x !== null && y !== null
          ? within(x, y, tolerance)
          : isErrorValue(a) || isErrorValue(b) ? false : show(a).toLowerCase() === show(b).toLowerCase()
        if (!same) fail(cell, `${address(cell)} is ${show(a)}, expected ${show(b)}`)
      }
      return result(() => `${failed} cell(s) differ: ${firstProblem}${tolerance ? ` (tolerance ${tolerance})` : ''}`)
    }
    case 'sum': {
      let total = 0
      for (const cell of cellsOf(range)) {
        const value = reader.value(cell.sheetId, cell.row, cell.column)
        if (isErrorValue(value)) return { ...base, status: 'fail', detail: rule.message || `${address(cell)} is ${value.error}, so the sum is too`, cells: [cell], failed: 1 }
        if (typeof value === 'number') total += value
      }
      let expected = rule.expected
      if (rule.other) {
        const target = resolveRef(rule.other, rule.sheetId, reader)
        if (!target) return invalid(`"${rule.other}" is not a reference here`)
        const value = reader.value(target.sheetId, target.startRow, target.startColumn)
        if (typeof value !== 'number') return { ...base, status: 'fail', detail: rule.message || `The expected total ${rule.other} is ${show(value)}`, cells: [{ sheetId: target.sheetId, row: target.startRow, column: target.startColumn }], failed: 1 }
        expected = value
      }
      if (expected === undefined) return invalid('No expected total')
      if (within(total, expected, tolerance)) return result(() => '')
      const cells = [...cellsOf(range)].slice(0, MARK_LIMIT)
      return { ...base, status: 'fail', detail: rule.message || `Sums to ${total}, expected ${expected}${tolerance ? ` ± ${tolerance}` : ''}`, cells, failed: cells.length }
    }
    case 'between': {
      if (rule.min === undefined && rule.max === undefined) return invalid('No minimum or maximum')
      for (const cell of cellsOf(range)) {
        const value = reader.value(cell.sheetId, cell.row, cell.column)
        if (isBlank(value)) continue
        const n = numberOf(value)
        if (n === null || (rule.min !== undefined && n < rule.min) || (rule.max !== undefined && n > rule.max)) fail(cell, `${address(cell)} is ${show(value)}`)
      }
      return result(() => `${failed} value(s) outside ${rule.min ?? '-∞'} to ${rule.max ?? '∞'}: ${firstProblem}`)
    }
    case 'noErrors':
      for (const cell of cellsOf(range)) {
        const value = reader.value(cell.sheetId, cell.row, cell.column)
        if (isErrorValue(value)) fail(cell, `${address(cell)} is ${value.error}`)
      }
      return result(() => `${failed} error(s): ${firstProblem}`)
    case 'notBlank':
      for (const cell of cellsOf(range)) if (isBlank(reader.value(cell.sheetId, cell.row, cell.column))) fail(cell, `${address(cell)} is blank`)
      return result(() => `${failed} blank cell(s), first ${firstProblem.replace(/ is blank$/, '')}`)
    case 'unique': {
      const seen = new Map<string, FailingCell>()
      const flagged = new Set<string>()
      for (const cell of cellsOf(range)) {
        const value = reader.value(cell.sheetId, cell.row, cell.column)
        if (isBlank(value)) continue
        const key = typeof value === 'string' ? `s${value.toLowerCase()}` : `${typeof value}${show(value)}`
        const first = seen.get(key)
        if (!first) {
          seen.set(key, cell)
          continue
        }
        const firstKey = `${first.row},${first.column}`
        if (!flagged.has(firstKey)) {
          flagged.add(firstKey)
          fail(first, `${show(value)} appears more than once (${address(first)}, ${address(cell)})`)
        }
        fail(cell, `${show(value)} appears more than once`)
      }
      return result(() => `${failed} duplicate cell(s): ${firstProblem}`)
    }
  }
  return invalid('Unknown rule')
}

/** The sheets and cells a rule reads, for re-running only rules an edit touched. */
export function sheetsOf(rule: CheckRule, reader: CheckReader): Set<string> {
  const out = new Set<string>([rule.sheetId])
  for (const ref of [rule.range, rule.other]) {
    const resolved = resolveRef(ref, rule.sheetId, reader)
    if (resolved) out.add(resolved.sheetId)
  }
  return out
}
