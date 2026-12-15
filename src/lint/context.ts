/**
 * The read-only view of a workbook the lint engine (./engine.ts) needs, built from
 * Univer: cells of the edited sheet (formula text, shared formulas resolved, and
 * value), cells of other sheets by name, the function names the engine knows
 * (built-in, JavaScript custom functions and plugin functions all register as
 * executors) and the workbook's defined names. Cells are read on demand, so building
 * one costs nothing until a rule looks.
 *
 * Also the session's "Ignore" list: a rule ignored for a cell stays quiet there until
 * the page is reloaded (desktop editor and phone editor share it).
 *
 * Part of the lazy lint chunk (./runtime.ts) and the phone editor.
 */
import type { ICellData, Injector, Nullable, Workbook, Worksheet } from '@univerjs/presets'
import { IUniverInstanceService, UniverInstanceType } from '@univerjs/presets'
import { FormulaDataModel, IDefinedNamesService, IFunctionService } from '@univerjs/engine-formula'
import { getUiSettings } from '../app/ui-settings'
import { type LintCell, type LintContext, lintFormula, type LintProblem, type LintRuleSwitches } from './engine'
import { LINT_RULES } from './rules'
import { periodsOf, timelinesOf } from '../finance/timeline/functions'
import { headerForecastColumns } from '../finance/integrity/light'
import { columnOfPeriod, periodAtColumn, TIMELINE_HEADER_HEIGHT, timelineForCell } from '../finance/timeline/model'

/** Univer's operator names: registered as functions, never typed by users. */
const INTERNAL = new Set(['COMPARE', 'DIVIDED', 'MINUS', 'MULTIPLY', 'PLUS', 'UNION', 'CUBE'])
const CELL_BOOLEAN = 3

let functionCache: { size: number; names: ReadonlySet<string> } | null = null

/** Upper-case names of every function the engine calculates (re-read when custom/plugin functions come and go). */
export function knownFunctions(injector: Injector): ReadonlySet<string> {
  try {
    const executors = injector.get(IFunctionService).getExecutors()
    if (functionCache && functionCache.size === executors.size) return functionCache.names
    const names = new Set<string>()
    for (const key of executors.keys()) {
      const name = String(key).toUpperCase()
      if (!INTERNAL.has(name)) names.add(name)
    }
    functionCache = { size: executors.size, names }
    return names
  } catch {
    return new Set()
  }
}

function definedNames(injector: Injector, unitId: string): Set<string> {
  try {
    const map = (injector.get(IDefinedNamesService).getDefinedNameMap(unitId) ?? {}) as Record<string, { name?: string }>
    return new Set(Object.values(map).map((item) => String(item.name ?? '').toUpperCase()).filter(Boolean))
  } catch {
    return new Set()
  }
}

function reader(injector: Injector, unitId: string, sheet: Worksheet): (row: number, column: number) => LintCell | null {
  const model = injector.get(FormulaDataModel)
  const sheetId = sheet.getSheetId()
  return (row, column) => {
    if (row < 0 || column < 0) return null
    const raw = sheet.getCellRaw(row, column) as Nullable<ICellData>
    if (!raw) return null
    let formula: string | null = typeof raw.f === 'string' && raw.f.startsWith('=') ? raw.f : null
    if (!formula && raw.si != null) {
      try {
        formula = model.getFormulaStringByCell(row, column, sheetId, unitId) ?? null
      } catch {
        formula = null
      }
    }
    let value = (raw.v ?? null) as LintCell['value']
    if (value === null && raw.p?.body?.dataStream) value = raw.p.body.dataStream.replace(/\r?\n$/, '')
    if (raw.t === CELL_BOOLEAN && value !== null) value = value === 1 || value === true || value === 'TRUE'
    if ((value === null || value === '') && !formula) return null
    return { formula, value }
  }
}

export interface CellAddress {
  unitId: string
  sheetId: string
  row: number
  column: number
}

/** The lint view for one cell, or null when the workbook or sheet is gone. */
export function lintContextFor(injector: Injector, at: CellAddress): LintContext | null {
  const workbook = injector.get(IUniverInstanceService).getUnit<Workbook>(at.unitId, UniverInstanceType.UNIVER_SHEET)
  const sheet = workbook?.getSheetBySheetId(at.sheetId)
  if (!workbook || !sheet) return null
  const own = reader(injector, at.unitId, sheet)
  const others = new Map<string, ((row: number, column: number) => LintCell | null) | null>()
  return {
    row: at.row,
    column: at.column,
    sheet: sheet.getName(),
    rowCount: sheet.getRowCount(),
    columnCount: sheet.getColumnCount(),
    cell: own,
    cellOn: (name, row, column) => {
      const key = name.toUpperCase()
      if (!others.has(key)) {
        const target = workbook.getSheets().find((s) => s.getName().toUpperCase() === key)
        others.set(key, target ? reader(injector, at.unitId, target) : null)
      }
      const read = others.get(key)
      return read ? read(row, column) : undefined
    },
    functions: knownFunctions(injector),
    names: definedNames(injector, at.unitId),
    forecast: forecastColumns(at) ?? headerForecast(own, at.row, sheet.getColumnCount()),
  }
}

/** The forecast columns of the timeline the cell's formulas use (below its header), for `forecast-break`. */
function forecastColumns(at: CellAddress): LintContext['forecast'] {
  const timeline = timelineForCell(timelinesOf(at.unitId), at.sheetId, at.row, at.column)
  if (!timeline || periodAtColumn(timeline, at.column) === null) return undefined
  if (timeline.sheetId === at.sheetId && at.row < timeline.anchor.row + TIMELINE_HEADER_HEIGHT) return undefined
  const columns = periodsOf(timeline).flatMap((p, i) => (p.actual ? [] : [columnOfPeriod(timeline, i)]))
  return columns.length ? { timeline: timeline.name, columns } : undefined
}

/** Without a timeline: the columns flagged forecast in the period header above ("2026E", "Forecast"). */
function headerForecast(read: (row: number, column: number) => LintCell | null, row: number, columnCount: number): LintContext['forecast'] {
  const found = headerForecastColumns(read, row, columnCount)
  return found && found.columns.length >= 2 ? { timeline: '', columns: found.columns, source: `the forecast columns headed in row ${found.row + 1}` } : undefined
}

/** The rule switches from the Customise settings. */
export function lintSwitches(): LintRuleSwitches {
  const off = new Set(getUiSettings().lintRulesOff)
  return Object.fromEntries(LINT_RULES.map((rule) => [rule, !off.has(rule)]))
}

// ------------------------------------------------------------------ ignoring

const ignored = new Set<string>()
const ignoreKey = (at: CellAddress, rule: string) => `${at.unitId}|${at.sheetId}|${at.row}|${at.column}|${rule}`

/** "Ignore": this rule stays quiet for this cell for the rest of the session. */
export function ignoreProblem(at: CellAddress, problem: LintProblem): void {
  ignored.add(ignoreKey(at, problem.rule))
}

/** Lints formula text for a cell with the user's settings and the session's ignore list. Empty when linting is off. */
export function lintCell(injector: Injector, at: CellAddress, text: string, caret?: number): LintProblem[] {
  if (!getUiSettings().formulaLint || !text.startsWith('=')) return []
  const context = lintContextFor(injector, at)
  if (!context) return []
  context.caret = caret
  return lintFormula(text, context, lintSwitches()).filter((problem) => !ignored.has(ignoreKey(at, problem.rule)))
}
