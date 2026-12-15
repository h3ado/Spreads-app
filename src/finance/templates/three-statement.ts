/**
 * Three-statement model builder (Finance › Build Model › Three-Statement Model…, and the
 * Templates entry): a fully linked income statement, balance sheet and cash flow (indirect) on a
 * timeline, written as ordinary formulas the user owns, into the open workbook as ONE undo step
 * ("Build three-statement model"): five sheets, a new timeline when asked for, defined names, red
 * conditional formatting on the check rows and two spreadsheet tests.
 *
 * The layout is pure (./three-statement-plan.ts); this file resolves the timeline and the free
 * sheet/defined names, then writes the plan with Univer mutations. The returned map is the API for
 * later builders (debt / waterfall, valuation): see ./README.md.
 *
 * No UI imports: runs headless (tests/finance/three-statement.test.ts).
 */
import type { FUniver, IDisposable, IMutationInfo, Injector, IWorksheetData, Workbook } from '@univerjs/presets'
import { ICommandService, IUndoRedoService, IUniverInstanceService, mergeWorksheetSnapshotWithDefault, UniverInstanceType } from '@univerjs/presets'
import { IDefinedNamesService, IFunctionService } from '@univerjs/engine-formula'
import { InsertSheetMutation, InsertSheetUndoMutationFactory, type ISetRangeValuesMutationParams, SetRangeValuesMutation, SetRangeValuesUndoMutationFactory, SetWorksheetActiveOperation } from '@univerjs/sheets'
import { columnLabel } from '../../audit/formula/parse'
import { validateName, WORKBOOK_SCOPE } from '../../audit/names/logic'
import { checksStore } from '../../checks/current'
import { type CheckRule, readChecks } from '../../checks/model'
import type { ChecksStore } from '../../checks/store'
import { nameUndoEntry } from '../../history/undo/recorder'
import { getTimeline, insertTimeline, listTimelines, resolveTimeline, type ResolvedTimeline, timelineService } from '../timeline/api'
import { HEADER_ROWS } from '../timeline/header'
import { byName, type TimelineInput } from '../timeline/model'
import { computePeriods, isoOf } from '../timeline/periods'
import {
  BASE_NAMES, type NameKey, optionsProblem, type Plan, planThreeStatement, type PlanContext, SHEET_KEYS, SHEET_TITLES, type SheetKey,
  type ThreeStatementOptions,
} from './three-statement-plan'

export * from './three-statement-plan'

export const BUILD_LABEL = 'Build three-statement model'

export { threeStatementInfo } from './three-statement-info'

/** What a built model is made of, for later builders and scripts. Rows and columns are 0-based. */
export interface ThreeStatementModel {
  unitId: string
  timeline: {
    name: string
    sheetId: string
    labelColumn: number
    /** Sheet column of every period (the same on all five sheets). */
    columns: number[]
    actualColumns: number[]
    forecastColumns: number[]
  }
  sheets: Record<SheetKey, { id: string; name: string }>
  /** Row of every line by sheet and key: `rows.is.ebitda`, `rows.schedules.debtClosing`… (README). */
  rows: Record<SheetKey, Record<string, number>>
  /** The defined names created, by key (`names.ebitda` → "EBITDA" or "EBITDA_2"). */
  names: Record<NameKey, string>
  /** The term-loan schedule on Schedules, or null when the model has no debt. */
  debt: { sheetId: string; rows: { opening: number; drawdowns: number; repayments: number; closing: number; interest: number } } | null
  /** Spreadsheet-test rule ids (src/checks), when the tests feature is running. */
  tests: string[]
  /** Defined names of the forecast driver cells offered as scenario inputs (empty unless asked for). */
  scenarioDrivers: string[]
  /** `Sheet!C12` for a line in a period (index into the timeline's periods). */
  a1(sheet: SheetKey, key: string, period: number): string
}

export interface BuildDependencies {
  /** The spreadsheet-test store; the running app's one by default (none: no tests are added). */
  checks?: ChecksStore | null
}

const SET_NAME_MUTATION = 'formula.mutation.set-defined-name'
const REMOVE_NAME_MUTATION = 'formula.mutation.remove-defined-name'
const ADD_CF_MUTATION = 'sheet.mutation.add-conditional-rule'
const DELETE_CF_MUTATION = 'sheet.mutation.delete-conditional-rule'
const NEW_TIMELINE_ROW = 3
/** Red text on a light red fill (Excel's "Light red fill with dark red text"): 5.9:1 contrast. */
const CHECK_STYLE = { bg: { rgb: '#FFC7CE' }, cl: { rgb: '#9C0006' } }

let builds = 0

const injectorOf = (api: FUniver): Injector => (api as unknown as { _injector: Injector })._injector

function workbookOf(injector: Injector, unitId?: string): Workbook {
  const instances = injector.get(IUniverInstanceService)
  const workbook = unitId
    ? instances.getUnit<Workbook>(unitId, UniverInstanceType.UNIVER_SHEET)
    : instances.getCurrentUnitOfType<Workbook>(UniverInstanceType.UNIVER_SHEET)
  if (!workbook) throw new Error('No workbook is open.')
  return workbook
}

/** The new timeline's definition (its sheet id filled in later). */
function newTimelineInput(o: ThreeStatementOptions, sheetId: string, taken: string[]): TimelineInput {
  if (o.timeline.kind !== 'new') throw new Error('not a new timeline')
  const t = o.timeline
  const count = t.actualPeriods + t.forecastPeriods
  const spec = { firstPeriodStart: t.firstPeriodStart, periodicity: t.periodicity, count, fiscalYearEndMonth: t.fiscalYearEndMonth }
  const periods = computePeriods(spec)
  let name = t.name?.trim() || 'Model'
  const base = name
  for (let i = 2; byName(taken.map((n) => ({ name: n })), name); i++) name = `${base}${i}`
  return { ...spec, name, sheetId, anchor: { row: NEW_TIMELINE_ROW, column: 0 }, actualsThrough: isoOf(periods[t.actualPeriods - 1].end) }
}

/** Free sheet names and defined names: the plain ones, else all with the same suffix (" 2" / "_2"). */
function freeNames(injector: Injector, workbook: Workbook, extraNames: string[]): { sheetNames: Record<SheetKey, string>; names: Record<NameKey, string>; suffix: string } {
  const unitId = workbook.getUnitId()
  const sheetTaken = new Set(workbook.getSheets().map((s) => s.getName().toLowerCase()))
  const defined = Object.values((injector.get(IDefinedNamesService).getDefinedNameMap(unitId) ?? {}) as Record<string, { id: string; name: string; localSheetId?: string }>)
  const existing = defined.map((d) => ({ id: d.id, name: d.name, scope: d.localSheetId ?? WORKBOOK_SCOPE }))
  const functions = injector.has(IFunctionService) ? injector.get(IFunctionService) : null
  const isFunction = (name: string) => !!functions?.hasExecutor(name.toUpperCase() as never)
  for (let n = 1; n < 100; n++) {
    const sheetSuffix = n === 1 ? '' : ` ${n}`
    const nameSuffix = n === 1 ? '' : `_${n}`
    const sheetNames = Object.fromEntries(SHEET_KEYS.map((k) => [k, `${SHEET_TITLES[k]}${sheetSuffix}`])) as Record<SheetKey, string>
    const names = Object.fromEntries(Object.entries(BASE_NAMES).map(([k, v]) => [k, `${v}${nameSuffix}`])) as Record<NameKey, string>
    if (Object.values(sheetNames).some((s) => sheetTaken.has(s.toLowerCase()))) continue
    if ([...Object.values(names), ...extraNames.map((x) => `${x}${nameSuffix}`)].some((name) => validateName(name, existing, WORKBOOK_SCOPE, { isFunction }) !== null)) continue
    return { sheetNames, names, suffix: nameSuffix }
  }
  throw new Error('Could not find free sheet names for the model.')
}

const headerRow = (anchorRow: number, key: typeof HEADER_ROWS[number]['key']) => anchorRow + HEADER_ROWS.findIndex((r) => r.key === key)

/**
 * Builds the model into the workbook as one undo step and returns where everything is.
 * Throws (and changes nothing) when the options or the timeline cannot be used.
 */
export async function buildThreeStatement(api: FUniver, options: ThreeStatementOptions, deps: BuildDependencies = {}): Promise<ThreeStatementModel> {
  const problem = optionsProblem(options)
  if (problem) throw new Error(problem)
  const injector = injectorOf(api)
  const workbook = workbookOf(injector, options.unitId)
  const unitId = workbook.getUnitId()
  const commands = injector.get(ICommandService)
  const undo = injector.get(IUndoRedoService)
  const run = ++builds
  const sheetIds = Object.fromEntries(SHEET_KEYS.map((k) => [k, `ts3-${run}-${k}-${Math.random().toString(36).slice(2, 8)}`])) as Record<SheetKey, string>

  // ---- the timeline: an existing one, or a new one on the Assumptions sheet
  let resolved: ResolvedTimeline
  let timelineInput: TimelineInput | null = null
  let timelineSheetName: string
  if (options.timeline.kind === 'existing') {
    const found = getTimeline(unitId, options.timeline.name)
    if (!found) throw new Error(`There is no timeline called ${options.timeline.name}.`)
    resolved = found
    const sheet = workbook.getSheetBySheetId(found.timeline.sheetId)
    if (!sheet) throw new Error('The timeline’s sheet no longer exists.')
    timelineSheetName = sheet.getName()
  } else {
    if (!timelineService()) throw new Error('Timelines are not available.')
    timelineInput = newTimelineInput(options, sheetIds.assumptions, listTimelines(unitId).map((t) => t.name))
    resolved = resolveTimeline({ ...timelineInput, id: 'pending', columnsPerPeriod: 1 })
  }
  const drivers = options.scenarioDrivers ? ['RevenueGrowth', 'VolumeGrowth', 'PriceGrowth', 'COGSPercent', 'SGAPercent', 'SGAGrowth'] : []
  const free = freeNames(injector, workbook, drivers.map((d) => `${d}_F1`))
  if (timelineInput) timelineSheetName = free.sheetNames.assumptions
  const anchorRow = resolved.timeline.anchor.row
  const ctx: PlanContext = {
    periods: resolved.periods,
    periodicity: resolved.timeline.periodicity,
    columns: resolved.columns,
    labelColumn: resolved.timeline.anchor.column,
    sheetNames: free.sheetNames,
    names: free.names,
    nameSuffix: free.suffix,
    header: { sheetName: timelineSheetName!, endRow: headerRow(anchorRow, 'End'), daysRow: headerRow(anchorRow, 'Days'), fyRow: headerRow(anchorRow, 'FY'), afRow: headerRow(anchorRow, 'AF') },
    newTimelineRow: timelineInput ? NEW_TIMELINE_ROW : null,
  }
  const plan = planThreeStatement(options, ctx)

  // ---- write it: one undo step
  let group: IDisposable | null = null
  try {
    group = undo.beginUndoRedoGroup(unitId, `three-statement-${run}`, 'append')
  } catch {
    group = null // inside an outer group (an AI proposal): join it
  }
  const push = (redos: IMutationInfo[], undos: IMutationInfo[]) => {
    for (const redo of redos) if (!commands.syncExecuteCommand(redo.id, redo.params)) throw new Error('The model could not be written (is the workbook protected?).')
    const item = { unitID: unitId, undoMutations: undos, redoMutations: redos }
    undo.pushUndoRedo(item)
    return item
  }
  let tests: string[] = []
  try {
    let first = true
    let index = workbook.getSheets().length
    for (const sheet of plan.sheets) {
      const snapshot = mergeWorksheetSnapshotWithDefault({
        id: sheetIds[sheet.key],
        name: sheet.name,
        rowCount: sheet.rowCount,
        columnCount: sheet.columnCount,
        columnData: Object.fromEntries(Object.entries(sheet.widths).map(([c, w]) => [c, { w }])),
        freeze: { xSplit: sheet.freeze.columns, ySplit: sheet.freeze.rows, startRow: sheet.freeze.rows, startColumn: sheet.freeze.columns },
        showGridlines: 1,
      } as Partial<IWorksheetData>)
      const params = { unitId, index: index++, sheet: snapshot }
      const item = push([{ id: InsertSheetMutation.id, params }], [{ id: 'sheet.mutation.remove-sheet', params: InsertSheetUndoMutationFactory(injector, params) }])
      if (first) nameUndoEntry(item, BUILD_LABEL)
      first = false
    }
    if (timelineInput) await insertTimeline(unitId, timelineInput)
    for (const sheet of plan.sheets) {
      const params: ISetRangeValuesMutationParams = { unitId, subUnitId: sheetIds[sheet.key], cellValue: sheet.cells as ISetRangeValuesMutationParams['cellValue'] }
      const undoParams = injector.invoke((accessor) => SetRangeValuesUndoMutationFactory(accessor, params))
      push([{ id: SetRangeValuesMutation.id, params }], [{ id: SetRangeValuesMutation.id, params: undoParams }])
    }
    const nameDefs = [...plan.names, ...plan.scenarioDrivers.map((d) => ({ key: d.name, name: d.name, ref: d.ref, comment: 'Forecast driver (three-statement model): a scenario input' }))]
    for (const def of nameDefs) {
      const params = { unitId, id: `ts3-name-${run}-${Math.random().toString(36).slice(2, 10)}`, name: def.name, formulaOrRefString: def.ref, localSheetId: WORKBOOK_SCOPE, comment: def.comment, hidden: false }
      push([{ id: SET_NAME_MUTATION, params }], [{ id: REMOVE_NAME_MUTATION, params }])
    }
    // Red when a check is not 0 (only where conditional formatting is installed: not headless).
    if (commands.hasCommand(ADD_CF_MUTATION)) {
      plan.checkRows.forEach((check, i) => {
        const cfId = `ts3-cf-${run}-${i}`
        const rule = {
          cfId,
          ranges: [{ startRow: check.row, endRow: check.row, startColumn: check.startColumn, endColumn: check.endColumn }],
          stopIfTrue: false,
          rule: { type: 'highlightCell', subType: 'number', operator: 'notEqual', value: 0, style: CHECK_STYLE },
        }
        push([{ id: ADD_CF_MUTATION, params: { unitId, subUnitId: sheetIds.bs, rule } }], [{ id: DELETE_CF_MUTATION, params: { unitId, subUnitId: sheetIds.bs, cfId } }])
      })
    }
    // Spreadsheet tests (Review › Spreadsheet Tests): both check rows equal 0.
    const store = deps.checks !== undefined ? deps.checks : checksStore()
    if (store) {
      const state = store.get(unitId)
      const rules: CheckRule[] = plan.tests.map((test, i) => ({
        id: `ts3-test-${run}-${i}-${Math.random().toString(36).slice(2, 6)}`,
        name: test.name,
        kind: 'equals',
        severity: 'error',
        message: test.message,
        sheetId: sheetIds.bs,
        range: test.range,
        expected: 0,
        tolerance: 0.000001,
      }))
      store.set(unitId, readChecks({ ...state, rules: [...state.rules, ...rules] }))
      tests = rules.map((r) => r.id)
    }
    commands.syncExecuteCommand(SetWorksheetActiveOperation.id, { unitId, subUnitId: sheetIds.assumptions })
  } finally {
    group?.dispose()
  }

  const timeline = timelineInput ? getTimeline(unitId, timelineInput.name) ?? resolved : resolved
  const rows = plan.rows
  return {
    unitId,
    timeline: {
      name: timeline.timeline.name,
      sheetId: timeline.timeline.sheetId,
      labelColumn: timeline.timeline.anchor.column,
      columns: timeline.columns,
      actualColumns: timeline.actualColumns,
      forecastColumns: timeline.forecastColumns,
    },
    sheets: Object.fromEntries(SHEET_KEYS.map((k) => [k, { id: sheetIds[k], name: free.sheetNames[k] }])) as ThreeStatementModel['sheets'],
    rows,
    names: free.names,
    debt: options.debt.include
      ? { sheetId: sheetIds.schedules, rows: { opening: rows.schedules.debtOpening, drawdowns: rows.schedules.drawdowns, repayments: rows.schedules.repayments, closing: rows.schedules.debtClosing, interest: rows.schedules.interest } }
      : null,
    tests,
    scenarioDrivers: plan.scenarioDrivers.map((d) => d.name),
    a1: (sheet, key, period) => {
      const row = rows[sheet][key]
      if (row === undefined) throw new Error(`The model has no line ${sheet}.${key}.`)
      const name = free.sheetNames[sheet]
      const quoted = /^[A-Za-z_][A-Za-z0-9_.]*$/.test(name) ? name : `'${name.replace(/'/g, "''")}'`
      return `${quoted}!${columnLabel(timeline.columns[period])}${row + 1}`
    },
  }
}

/** For the dialog: how many scenario inputs the key drivers would make, and the plan's problem if any. */
export function previewProblem(options: ThreeStatementOptions, unitId: string): string | null {
  const problem = optionsProblem(options)
  if (problem) return problem
  if (options.timeline.kind === 'existing') {
    const found = getTimeline(unitId, options.timeline.name)
    if (!found) return `There is no timeline called ${options.timeline.name}.`
    const actual = found.periods.map((p) => p.actual)
    if (!actual[0]) return 'That timeline has no actual periods: the model needs one before the forecast (its balance sheet opens the forecast). Set the timeline’s actuals cut-off with Finance › Edit Timeline.'
    if (actual.every(Boolean)) return 'That timeline has no forecast periods.'
  }
  return null
}

export type { Plan }
