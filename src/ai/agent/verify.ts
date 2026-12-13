/**
 * Task self-checks: code, not the model, reads back what a step changed. A snapshot is
 * taken before each step; afterwards the workbook is compared with it: sheets added or
 * removed, the ranges the step wrote, cells that now show errors, spreadsheet tests
 * (src/checks) that now fail, check cells (a formula showing FALSE on a row labelled
 * "check") and charts, pivots and queries created. Only what is new counts as a
 * problem, so errors the workbook already had do not stop a task.
 */
import { checksApi, plainResults } from '../../checks/current'
import { cellAddress, formatRange, quoteSheet } from '../a1'
import type { ToolContext } from '../tools/read'
import type { Change } from '../tools/write'
import { activeWorkbook, readCell, spillsOf } from '../tools/workbook'

const ERROR_VALUE = /^#(?:N\/A|NULL!|DIV\/0!|VALUE!|REF!|NAME\?|NUM!|SPILL!|CALC!|CYCLE!)/
/** Cells read per sheet at most (a huge sheet is checked only in part). */
const MAX_CELLS_PER_SHEET = 200_000
const MAX_LISTED = 20
const CHECK_LABEL = /\bcheck|balances?\b|\bties?\b|reconcil/i

export interface ProblemCell {
  cell: string
  value: string
  formula: string | null
  /** Check cells: the row's label. */
  label?: string
}

export interface Snapshot {
  sheets: Array<{ id: string; name: string }>
  /** Cells showing errors, by `sheetId:row:column`. */
  errors: Map<string, ProblemCell>
  /** Check cells showing FALSE, by `sheetId:row:column`. */
  checks: Map<string, ProblemCell>
  /** Failing spreadsheet tests by name; null where the feature is not loaded. */
  tests: Map<string, { detail: string; cells: string[] }> | null
  charts: number
  pivots: number
  queries: string[]
  /** Cells not read because a sheet is too large. */
  partial: boolean
}

export interface Verification {
  ok: boolean
  newSheets: Array<{ id: string; name: string }>
  removedSheets: string[]
  /** The ranges the step's applied changes targeted. */
  changed: string[]
  newErrors: ProblemCell[]
  newErrorCount: number
  /** Errors the snapshot had that are gone now. */
  fixedErrors: number
  failingTests: Array<{ name: string; detail: string; cells: string[] }>
  failingChecks: ProblemCell[]
  charts: number
  pivots: number
  queries: string[]
  /** One line for the panel. */
  summary: string
  partial: boolean
}

/** The first text to the left of a cell on its row (its label), or ''. */
function rowLabel(sheet: ReturnType<ReturnType<typeof activeWorkbook>['getSheets']>[number], row: number, column: number): string {
  for (let c = column - 1; c >= 0 && c >= column - 12; c--) {
    const raw = sheet.getSheet().getCellRaw(row, c)
    if (raw && typeof raw.v === 'string' && raw.v.trim() && !raw.f) return raw.v.trim()
  }
  return ''
}

export async function snapshot(ctx: ToolContext): Promise<Snapshot> {
  const workbook = activeWorkbook(ctx.univerAPI)
  const errors = new Map<string, ProblemCell>()
  const checks = new Map<string, ProblemCell>()
  let partial = false
  const sheets = workbook.getSheets()
  for (const sheet of sheets) {
    const id = sheet.getSheetId()
    const spills = spillsOf(ctx.univerAPI, sheet)
    let read = 0
    sheet.getSheet().getCellMatrix().forValue((row, column) => {
      if (++read > MAX_CELLS_PER_SHEET) {
        partial = true
        return false
      }
      const cell = readCell(sheet, row, column, spills)
      const where = `${quoteSheet(sheet.getSheetName())}!${cellAddress(row, column)}`
      if (typeof cell.value === 'string' && ERROR_VALUE.test(cell.value)) {
        errors.set(`${id}:${row}:${column}`, { cell: where, value: cell.value, formula: cell.formula })
      } else if (cell.formula && cell.value === false) {
        const label = rowLabel(sheet, row, column)
        if (CHECK_LABEL.test(label) || CHECK_LABEL.test(cell.formula)) checks.set(`${id}:${row}:${column}`, { cell: where, value: 'FALSE', formula: cell.formula, label })
      }
      return undefined
    })
  }
  let tests: Snapshot['tests'] = null
  const api = checksApi()
  if (api) {
    const nameOf = new Map(sheets.map((s) => [s.getSheetId(), s.getSheetName()]))
    const summary = (await api.runAll().catch(() => null)) ?? api.results()
    const plain = plainResults(summary, (sheetId) => nameOf.get(sheetId) ?? sheetId)
    tests = new Map(plain.tests.filter((t) => t.status === 'fail' || t.status === 'invalid').map((t) => [t.name, { detail: t.detail, cells: t.cells.slice(0, 10) }]))
  }
  const features = ctx.features
  return {
    sheets: sheets.map((s) => ({ id: s.getSheetId(), name: s.getSheetName() })),
    errors,
    checks,
    tests,
    charts: features?.charts().length ?? 0,
    pivots: features?.pivots().length ?? 0,
    queries: features?.queries?.()?.list().map((q) => q.name) ?? [],
    partial,
  }
}

function changedRanges(ctx: ToolContext, changes: readonly Change[]): string[] {
  const workbook = activeWorkbook(ctx.univerAPI)
  const out: string[] = []
  for (const change of changes) {
    for (const target of change.targets) {
      const sheet = workbook.getSheetBySheetId(target.sheetId)
      if (!sheet) continue
      const text = formatRange({ sheet: sheet.getSheetName(), ...target })
      if (!out.includes(text)) out.push(text)
    }
  }
  return out.slice(0, MAX_LISTED)
}

const plural = (n: number, word: string) => `${n} ${word}${n === 1 ? '' : 's'}`

/** Compares the workbook now with the snapshot taken before a step; `applied` are the step's applied changes. */
export async function verify(ctx: ToolContext, before: Snapshot, applied: readonly Change[]): Promise<Verification> {
  const after = await snapshot(ctx)
  const oldIds = new Set(before.sheets.map((s) => s.id))
  const newIds = new Set(after.sheets.map((s) => s.id))
  const newSheets = after.sheets.filter((s) => !oldIds.has(s.id))
  const removedSheets = before.sheets.filter((s) => !newIds.has(s.id)).map((s) => s.name)
  const newErrorKeys = [...after.errors.keys()].filter((key) => !before.errors.has(key))
  const fixedErrors = [...before.errors.keys()].filter((key) => !after.errors.has(key)).length
  const failingChecks = [...after.checks.entries()].filter(([key]) => !before.checks.has(key)).map(([, cell]) => cell)
  const failingTests = after.tests ? [...after.tests.entries()].filter(([name]) => !before.tests?.has(name)).map(([name, t]) => ({ name, ...t })) : []
  const queries = after.queries.filter((name) => !before.queries.includes(name))
  const v: Verification = {
    ok: !newErrorKeys.length && !failingTests.length && !failingChecks.length,
    newSheets,
    removedSheets,
    changed: changedRanges(ctx, applied),
    newErrors: newErrorKeys.slice(0, MAX_LISTED).map((key) => after.errors.get(key)!),
    newErrorCount: newErrorKeys.length,
    fixedErrors,
    failingTests: failingTests.slice(0, MAX_LISTED),
    failingChecks: failingChecks.slice(0, MAX_LISTED),
    charts: Math.max(0, after.charts - before.charts),
    pivots: Math.max(0, after.pivots - before.pivots),
    queries,
    summary: '',
    partial: before.partial || after.partial,
  }
  v.summary = summarize(v)
  return v
}

function summarize(v: Verification): string {
  const made = [
    v.newSheets.length && `${plural(v.newSheets.length, 'new sheet')} (${v.newSheets.map((s) => s.name).join(', ')})`,
    v.charts && plural(v.charts, 'chart'),
    v.pivots && plural(v.pivots, 'pivot table'),
    v.queries.length && plural(v.queries.length, 'query'),
    v.removedSheets.length && `${plural(v.removedSheets.length, 'sheet')} removed`,
  ].filter(Boolean) as string[]
  const problems = [
    v.newErrorCount && `${plural(v.newErrorCount, 'new error cell')} (${v.newErrors.slice(0, 3).map((e) => `${e.cell} ${e.value}`).join(', ')}${v.newErrorCount > 3 ? ', …' : ''})`,
    v.failingTests.length && `${plural(v.failingTests.length, 'spreadsheet test')} now failing`,
    v.failingChecks.length && `${plural(v.failingChecks.length, 'check cell')} showing FALSE (${v.failingChecks.slice(0, 3).map((c) => c.cell).join(', ')})`,
  ].filter(Boolean) as string[]
  const fixed = v.fixedErrors ? `; ${plural(v.fixedErrors, 'error')} cleared` : ''
  if (problems.length) return `Self-check found ${problems.join('; ')}${made.length ? `. Made: ${made.join(', ')}` : ''}`
  return `Self-check passed${made.length ? `: ${made.join(', ')}` : ''}${fixed}${v.partial ? ' (large sheets checked in part)' : ''}`
}

/** The verification as Claude reads it in the next turn (compact JSON). */
export function verificationForPrompt(v: Verification): Record<string, unknown> {
  return {
    ok: v.ok,
    summary: v.summary,
    ...(v.newSheets.length ? { new_sheets: v.newSheets.map((s) => s.name) } : {}),
    ...(v.removedSheets.length ? { removed_sheets: v.removedSheets } : {}),
    ...(v.changed.length ? { changed_ranges: v.changed } : {}),
    ...(v.newErrorCount ? { new_error_cells: v.newErrors.map((e) => [e.cell, e.value, e.formula]), new_error_count: v.newErrorCount } : {}),
    ...(v.failingTests.length ? { failing_tests: v.failingTests } : {}),
    ...(v.failingChecks.length ? { failing_check_cells: v.failingChecks.map((c) => [c.cell, c.label ?? '', c.formula]) } : {}),
    ...(v.charts ? { charts_created: v.charts } : {}),
    ...(v.pivots ? { pivots_created: v.pivots } : {}),
    ...(v.queries.length ? { queries_created: v.queries } : {}),
  }
}
