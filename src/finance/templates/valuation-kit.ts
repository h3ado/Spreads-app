/**
 * Shared parts of the valuation builders (DCF, trading comps, LBO: ./dcf.ts, ./comps.ts,
 * ./lbo.ts): a small row planner (row keys are given out first, so a formula can point at any
 * line, as in ./three-statement-plan.ts), cell styles by the colour convention (inputs blue,
 * formulas black, links to other sheets green), and the writer that puts a plan into the open
 * workbook as ONE undo step — new sheet(s), a new timeline when asked for, defined names,
 * conditional formatting on check cells, optional extra cells computed after the model
 * calculates (the sensitivity grids) and an "Audit this model" button.
 *
 * No UI imports: runs headless (tests/finance/valuation.test.ts).
 */
import type { FUniver, ICellData, IDisposable, IMutationInfo, Injector, IStyleData, IWorksheetData, Workbook } from '@univerjs/presets'
import { ICommandService, IUndoRedoService, IUniverInstanceService, mergeWorksheetSnapshotWithDefault, UniverInstanceType } from '@univerjs/presets'
import { IDefinedNamesService, IFunctionService } from '@univerjs/engine-formula'
import { InsertSheetMutation, InsertSheetUndoMutationFactory, type ISetRangeValuesMutationParams, SetRangeValuesMutation, SetRangeValuesUndoMutationFactory, SetWorksheetActiveOperation } from '@univerjs/sheets'
import { columnLabel } from '../../audit/formula/parse'
import { validateName, WORKBOOK_SCOPE } from '../../audit/names/logic'
import { nameUndoEntry } from '../../history/undo/recorder'
import { quoteSheet } from '../../refs/mover'
import { insertTimeline, timelineService } from '../timeline/api'
import { HEADER_ROWS, type HeaderKey } from '../timeline/header'
import type { TimelineInput } from '../timeline/model'
import type { GridRequest, GridResult } from '../scenarios/service'
import { cellStyle, FMT, readsOtherSheet } from './builder'

// ------------------------------------------------------------------ cells

/** A cell: a formula (without "="), a typed input (blue), or plain text. */
export type Spec = { f: string } | { input: number | string | boolean | null } | { text: string; header?: boolean }

export const F = (f: string): Spec => ({ f })
export const I = (input: number | string | boolean | null): Spec => ({ input })
export const T = (text: string, header = false): Spec => ({ text, header })

export const PCT = '0.0%'
export const PCT2 = '0.00%'
export const MULT = '0.0"x"'
export const MONEY = FMT.money
export const PER_SHARE = '#,##0.00_);(#,##0.00)'
export const DATE = FMT.date
export const YEARS = '0.00'
export const FACTOR = '0.0000'

const TOTAL_BORDER: IStyleData['bd'] = { t: { s: 1, cl: { rgb: '#000000' } } }
/** Excel's "Light red fill with dark red text" (5.9:1 contrast), for checks that fail. */
export const CHECK_FAIL_STYLE = { bg: { rgb: '#FFC7CE' }, cl: { rgb: '#9C0006' } }

export function styled(kind: 'input' | 'formula' | 'link' | 'label' | 'title' | 'header' | 'note' | 'check', format?: string, bold = false, total = false): IStyleData {
  const style = cellStyle(kind, format, bold)
  if (total) style.bd = TOTAL_BORDER
  return style
}

/** The cell data for a spec. `format` applies to numbers; labels and notes have their own styles. */
export function cellOf(spec: Spec, format?: string, bold = false, total = false): ICellData {
  if ('f' in spec) {
    const kind = readsOtherSheet(spec.f) ? 'link' : 'formula'
    return { f: `=${spec.f}`, s: styled(kind, format, bold, total) }
  }
  if ('text' in spec) return { v: spec.text, t: 1, s: spec.header ? { ...styled('header', undefined, true), ht: 3 } : styled('label', undefined, bold, total) }
  const v = spec.input
  if (v === null) return { s: styled('input', format) }
  if (typeof v === 'boolean') return { v: v ? 1 : 0, t: 3, s: styled('input', format) }
  return typeof v === 'number' ? { v, t: 2, s: styled('input', format) } : { v, t: 1, s: styled('input', format) }
}

// ------------------------------------------------------------------ row planner

export interface RowDef {
  key?: string
  label?: string
  /** Section heading: bold, no values. */
  heading?: boolean
  /** Subtotal: bold with a line above. */
  total?: boolean
  bold?: boolean
  format?: string
  /** A single value in the plan's value column (scalars: rates, inputs, outputs); a function when it reads rows added later. */
  value?: Spec | (() => Spec)
  /** More single values to the right of the value column (index 1 = the next column). */
  values?: Array<Spec | (() => Spec) | null>
  /** The cell of period `p` (index into the timeline's periods), or null for none. */
  cell?: (p: number) => Spec | null
  /** A note right of the periods (grey italics). */
  note?: string
}

export type Cells = Record<number, Record<number, ICellData>>

/**
 * Rows of one sheet. `add` gives the next row out; `row(key)` answers once every row has been
 * added (formulas are closures, rendered after the plan is complete).
 */
export class RowPlan {
  readonly defs: Array<{ row: number; def: RowDef }> = []
  readonly rows: Record<string, number> = {}
  private next: number

  constructor(readonly sheetName: string, firstRow: number) {
    this.next = firstRow
  }

  add(def: RowDef = {}): number {
    const row = this.next++
    if (def.key) {
      if (this.rows[def.key] !== undefined) throw new Error(`valuation plan: ${def.key} twice`)
      this.rows[def.key] = row
    }
    this.defs.push({ row, def })
    return row
  }

  blank(count = 1): void {
    this.next += count
  }

  get nextRow(): number {
    return this.next
  }

  row(key: string): number {
    const row = this.rows[key]
    if (row === undefined) throw new Error(`valuation plan: no row ${key}`)
    return row
  }

  has(key: string): boolean {
    return this.rows[key] !== undefined
  }
}

export interface Layout {
  /** Row labels. */
  labelColumn: number
  /** Single values (scalars). */
  valueColumn: number
  /** Sheet column of each period (empty for sheets without periods). */
  columns: number[]
  /** Where notes go (right of everything). */
  noteColumn: number
}

/** Writes the plan's rows into `cells`; returns the number of formulas. */
export function renderRows(plan: RowPlan, layout: Layout, cells: Cells): number {
  let formulas = 0
  const put = (row: number, column: number, cell: ICellData) => {
    ;(cells[row] ??= {})[column] = cell
  }
  for (const { row, def } of plan.defs) {
    const strong = !!(def.heading || def.bold || def.total)
    if (def.label !== undefined) put(row, layout.labelColumn, { v: def.label, t: 1, s: styled('label', undefined, strong, !!def.total) })
    const single = [def.value ?? null, ...(def.values ?? [])]
    single.forEach((lazy, i) => {
      const spec = typeof lazy === 'function' ? lazy() : lazy
      if (!spec) return
      put(row, layout.valueColumn + i, cellOf(spec, def.format, !!def.total, !!def.total))
      if ('f' in spec) formulas++
    })
    if (def.cell) {
      layout.columns.forEach((column, p) => {
        const spec = def.cell!(p)
        if (!spec) {
          if (def.total) put(row, column, { s: styled('label', undefined, false, true) })
          return
        }
        put(row, column, cellOf(spec, def.format, !!def.total, !!def.total))
        if ('f' in spec) formulas++
      })
    }
    if (def.note) put(row, layout.noteColumn, { v: def.note, t: 1, s: styled('note') })
  }
  return formulas
}

/** `$B$12` (absolute) or `B12`, optionally with the sheet. */
export function a1(row: number, column: number, absolute = true, sheet?: string | null): string {
  const address = absolute ? `$${columnLabel(column)}$${row + 1}` : `${columnLabel(column)}${row + 1}`
  return sheet ? `${quoteSheet(sheet)}!${address}` : address
}

/** Where a timeline's header rows can be read from a model sheet. */
export interface HeaderRef {
  /** The sheet holding the timeline's header block; null when it is the model's own sheet. */
  sheetName: string | null
  /** Row (0-based) of each header line. */
  rows: Record<HeaderKey, number>
}

export function headerRows(anchorRow: number): Record<HeaderKey, number> {
  return Object.fromEntries(HEADER_ROWS.map((h, i) => [h.key, anchorRow + i])) as Record<HeaderKey, number>
}

/** `Assumptions!C$6`: a header line in the column of a period (row absolute, column relative). */
export function headerCell(header: HeaderRef, key: HeaderKey, column: number): string {
  const address = `${columnLabel(column)}$${header.rows[key] + 1}`
  return header.sheetName ? `${quoteSheet(header.sheetName)}!${address}` : address
}

// ------------------------------------------------------------------ the sheet plan

export interface PlannedSheet {
  key: string
  name: string
  cells: Cells
  widths: Record<number, number>
  freeze: { rows: number; columns: number }
  rowCount: number
  columnCount: number
}

export interface PlannedName { key: string; name: string; ref: string; comment: string }

/** A range made red when it fails: `nonzero` for difference checks, `false` for TRUE/FALSE checks. */
export interface Highlight { sheet: string; row: number; startColumn: number; endColumn: number; when: 'nonzero' | 'false' }

/** A two-way sensitivity grid computed (as values) after the model calculates. */
export interface PlannedGrid {
  key: string
  sheet: string
  /** Top-left cell (title row); the grid takes 3 + rows.length rows and 1 + columns.length columns. */
  row: number
  column: number
  title: string
  request: GridRequest
  /** Formats of the row values, column values and results. */
  formats: { rows: string; columns: string; values: string }
}

export interface ValuationPlan {
  sheets: PlannedSheet[]
  names: PlannedName[]
  highlights: Highlight[]
  grids: PlannedGrid[]
  /** Where the "Audit this model" button goes (and its caption cell). */
  audit: { sheet: string; row: number; column: number } | null
  /** Sheet to show when built. */
  activeSheet: string
}

// ------------------------------------------------------------------ writing

export type SensitivityRunner = (request: GridRequest, unitId: string) => Promise<GridResult>

export interface WriteDependencies {
  /**
   * Computes a two-way sensitivity grid (src/finance/scenarios `computeGrid`, the what-if scratch
   * evaluator). The running app's by default; null: the grids are left out (a note says how to
   * make one).
   */
  sensitivity?: SensitivityRunner | null
  /** Inserts the "Audit this model" button; the objects feature's by default; null: no button. */
  auditButton?: AuditButtonInserter | null
}

/** Puts a floating button on a sheet that runs `command`; returns whether it did. */
export type AuditButtonInserter = (target: { unitId: string; sheetId: string; row: number; column: number; caption: string; command: string }) => Promise<boolean>

/** The running app's grid runner (src/finance/scenarios), loaded when first used. */
const appSensitivity: SensitivityRunner = async (request, unitId) => (await import('../scenarios')).computeSensitivityGrid(request, unitId)

let defaultSensitivity: SensitivityRunner | null = appSensitivity
let defaultAuditButton: AuditButtonInserter | null = null

/** Set by the running app (src/finance/index.ts): the scenarios grid runner and the button inserter. */
export function setValuationServices(services: { sensitivity?: SensitivityRunner | null; auditButton?: AuditButtonInserter | null }): void {
  if ('sensitivity' in services) defaultSensitivity = services.sensitivity ?? null
  if ('auditButton' in services) defaultAuditButton = services.auditButton ?? null
}

/** The command of Formulas › AI Review › Audit Model (src/ai/index.ts AUDIT_MODEL_COMMAND). */
export const AUDIT_COMMAND = 'ai-assistant.audit-model'

const SET_NAME_MUTATION = 'formula.mutation.set-defined-name'
const REMOVE_NAME_MUTATION = 'formula.mutation.remove-defined-name'
const ADD_CF_MUTATION = 'sheet.mutation.add-conditional-rule'
const DELETE_CF_MUTATION = 'sheet.mutation.delete-conditional-rule'

export const injectorOf = (api: FUniver): Injector => (api as unknown as { _injector: Injector })._injector

export function workbookOf(injector: Injector, unitId?: string): Workbook {
  const instances = injector.get(IUniverInstanceService)
  const workbook = unitId
    ? instances.getUnit<Workbook>(unitId, UniverInstanceType.UNIVER_SHEET)
    : instances.getCurrentUnitOfType<Workbook>(UniverInstanceType.UNIVER_SHEET)
  if (!workbook) throw new Error('No workbook is open.')
  return workbook
}

/**
 * A free sheet name per key (`DCF`, else `DCF 2`…) and a suffix for defined names (`''`, else
 * `_2`…) so that every one of `names` is free.
 */
export function freeNames(injector: Injector, workbook: Workbook, sheetTitles: Record<string, string>, names: string[]): { sheetNames: Record<string, string>; suffix: string } {
  const unitId = workbook.getUnitId()
  const sheetTaken = new Set(workbook.getSheets().map((s) => s.getName().toLowerCase()))
  const defined = Object.values((injector.get(IDefinedNamesService).getDefinedNameMap(unitId) ?? {}) as Record<string, { id: string; name: string; localSheetId?: string }>)
  const existing = defined.map((d) => ({ id: d.id, name: d.name, scope: d.localSheetId ?? WORKBOOK_SCOPE }))
  const functions = injector.has(IFunctionService) ? injector.get(IFunctionService) : null
  const isFunction = (name: string) => !!functions?.hasExecutor(name.toUpperCase() as never)
  for (let n = 1; n < 100; n++) {
    const sheetSuffix = n === 1 ? '' : ` ${n}`
    const suffix = n === 1 ? '' : `_${n}`
    const sheetNames = Object.fromEntries(Object.entries(sheetTitles).map(([k, v]) => [k, `${v}${sheetSuffix}`]))
    if (Object.values(sheetNames).some((s) => sheetTaken.has(s.toLowerCase()))) continue
    if (names.some((name) => validateName(`${name}${suffix}`, existing, WORKBOOK_SCOPE, { isFunction }) !== null)) continue
    return { sheetNames, suffix }
  }
  throw new Error('Could not find free sheet names for the model.')
}

let runs = 0

export interface Written {
  unitId: string
  /** Sheet id per plan sheet key. */
  sheetIds: Record<string, string>
  /** Computed grids by key (absent when no runner, or when one failed: see `problems`). */
  grids: Record<string, GridResult>
  /** Whether the Audit button was placed. */
  auditButton: boolean
  /** Things left out, in words (e.g. a grid that could not be computed). */
  problems: string[]
}

/** Waits for the formula engine to finish what is pending (at most `ms`). */
export async function settleCalculation(api: FUniver, ms = 8_000): Promise<void> {
  const formula = api.getFormula()
  let timer: ReturnType<typeof setTimeout> | undefined
  const done = formula.onCalculationResultApplied()
  formula.executeCalculation()
  try {
    await Promise.race([done, new Promise<void>((resolve) => { timer = setTimeout(resolve, ms) })])
  } finally {
    clearTimeout(timer)
  }
}

/**
 * Writes a plan into the workbook as one undo step named `label`: sheets, the timeline, cells,
 * names, check highlights; then (still inside the step, after the model has calculated) the
 * sensitivity grids as values with a "computed at" status, and the Audit button.
 * Throws, changing nothing, when the sheets cannot be written.
 */
export async function writeValuationPlan(api: FUniver, unitId: string, label: string, plan: ValuationPlan, sheetIds: Record<string, string>, timeline: TimelineInput | null, deps: WriteDependencies = {}): Promise<Written> {
  const injector = injectorOf(api)
  const workbook = workbookOf(injector, unitId)
  const commands = injector.get(ICommandService)
  const undo = injector.get(IUndoRedoService)
  const run = ++runs
  const keyOf = (name: string) => {
    const sheet = plan.sheets.find((s) => s.name === name)
    if (!sheet) throw new Error(`valuation plan: no sheet ${name}`)
    return sheet.key
  }
  if (timeline && !timelineService()) throw new Error('Timelines are not available.')

  let group: IDisposable | null = null
  try {
    group = undo.beginUndoRedoGroup(unitId, `valuation-${run}`, 'append')
  } catch {
    group = null // inside an outer group (an AI proposal): join it
  }
  let first = true
  const push = (redos: IMutationInfo[], undos: IMutationInfo[]) => {
    for (const redo of redos) if (!commands.syncExecuteCommand(redo.id, redo.params)) throw new Error('The model could not be written (is the workbook protected?).')
    const item = { unitID: unitId, undoMutations: undos, redoMutations: redos }
    undo.pushUndoRedo(item)
    if (first) nameUndoEntry(item, label)
    first = false
    return item
  }
  const setCells = (sheetId: string, cells: Cells) => {
    const params: ISetRangeValuesMutationParams = { unitId, subUnitId: sheetId, cellValue: cells as ISetRangeValuesMutationParams['cellValue'] }
    const undoParams = injector.invoke((accessor) => SetRangeValuesUndoMutationFactory(accessor, params))
    push([{ id: SetRangeValuesMutation.id, params }], [{ id: SetRangeValuesMutation.id, params: undoParams }])
  }
  const result: Written = { unitId, sheetIds, grids: {}, auditButton: false, problems: [] }
  try {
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
      push([{ id: InsertSheetMutation.id, params }], [{ id: 'sheet.mutation.remove-sheet', params: InsertSheetUndoMutationFactory(injector, params) }])
    }
    if (timeline) await insertTimeline(unitId, timeline)
    for (const sheet of plan.sheets) setCells(sheetIds[sheet.key], sheet.cells)
    for (const def of plan.names) {
      const params = { unitId, id: `val-name-${run}-${Math.random().toString(36).slice(2, 10)}`, name: def.name, formulaOrRefString: def.ref, localSheetId: WORKBOOK_SCOPE, comment: def.comment, hidden: false }
      push([{ id: SET_NAME_MUTATION, params }], [{ id: REMOVE_NAME_MUTATION, params }])
    }
    // Red when a check fails (only where conditional formatting is installed: not headless).
    if (commands.hasCommand(ADD_CF_MUTATION)) {
      plan.highlights.forEach((h, i) => {
        const subUnitId = sheetIds[keyOf(h.sheet)]
        const cfId = `val-cf-${run}-${i}`
        const rule = {
          cfId,
          ranges: [{ startRow: h.row, endRow: h.row, startColumn: h.startColumn, endColumn: h.endColumn }],
          stopIfTrue: false,
          rule: h.when === 'nonzero'
            ? { type: 'highlightCell', subType: 'number', operator: 'notEqual', value: 0, style: CHECK_FAIL_STYLE }
            : { type: 'highlightCell', subType: 'formula', value: `=${columnLabel(h.startColumn)}${h.row + 1}=FALSE`, style: CHECK_FAIL_STYLE },
        }
        push([{ id: ADD_CF_MUTATION, params: { unitId, subUnitId, rule } }], [{ id: DELETE_CF_MUTATION, params: { unitId, subUnitId, cfId } }])
      })
    }

    // ---- sensitivity grids: computed by the scenarios' scratch evaluator once the model has calculated
    const sensitivity = deps.sensitivity !== undefined ? deps.sensitivity : defaultSensitivity
    if (plan.grids.length) {
      if (sensitivity) await settleCalculation(api)
      for (const grid of plan.grids) {
        const sheetId = sheetIds[keyOf(grid.sheet)]
        let computed: GridResult | null = null
        if (sensitivity) {
          try {
            computed = await sensitivity(grid.request, unitId)
            if (computed.cancelled) computed = null
          } catch (reason) {
            result.problems.push(`${grid.title}: ${reason instanceof Error ? reason.message : String(reason)}`)
          }
        }
        setCells(sheetId, gridCells(grid, computed))
        if (computed) result.grids[grid.key] = computed
      }
    }

    commands.syncExecuteCommand(SetWorksheetActiveOperation.id, { unitId, subUnitId: sheetIds[keyOf(plan.activeSheet)] })

    // ---- the Audit button (a form-control button running Formulas › AI Review › Audit Model)
    const auditButton = deps.auditButton !== undefined ? deps.auditButton : defaultAuditButton ?? (await import('./audit-button')).auditButtonInserter(api)
    if (plan.audit && auditButton) {
      try {
        result.auditButton = await auditButton({ unitId, sheetId: sheetIds[keyOf(plan.audit.sheet)], row: plan.audit.row, column: plan.audit.column, caption: 'Audit this model', command: AUDIT_COMMAND })
      } catch {
        result.auditButton = false
      }
    }
  } finally {
    group?.dispose()
  }
  return result
}

/**
 * The cells of a grid: title, status ("Up to date (computed …)" until an input changes), the
 * column values across, the row values down and the results — values, not formulas. Without a
 * result: the title and a note saying how to make one.
 */
export function gridCells(grid: PlannedGrid, result: GridResult | null): Cells {
  const cells: Cells = {}
  const put = (row: number, column: number, cell: ICellData) => {
    ;(cells[row] ??= {})[column] = cell
  }
  const { row, column } = grid
  put(row, column, { v: grid.title, t: 1, s: styled('label', undefined, true) })
  if (!result) {
    put(row + 1, column, { v: 'Not computed here: use Finance › Scenarios › Sensitivity Grid… with the named cells in the title.', t: 1, s: styled('note') })
    return cells
  }
  // The inputs' values when computed sit beside the status, which compares the inputs with them.
  const baseCells = [result.baseRow, result.baseColumn].map((value, i) => {
    const format = i === 0 ? grid.formats.rows : grid.formats.columns
    put(row + 1, column + 1 + i, typeof value === 'number' ? { v: value, t: 2, s: styled('note', format) } : { v: String(value ?? ''), t: 1, s: styled('note') })
    return a1(row + 1, column + 1 + i)
  })
  const refs = [{ ref: grid.request.rows.input, cell: baseCells[0] }, { ref: grid.request.columns.input, cell: baseCells[1] }]
  put(row + 1, column, { f: statusFormulaOf(refs, result.computedAt), s: styled('note') })
  put(row + 2, column, { v: `${result.rowInput.label} ↓  ${result.columnInput.label} →`, t: 1, s: { ...styled('header', undefined, true), ht: 2 } })
  result.columnValues.forEach((v, c) => put(row + 2, column + 1 + c, { v, t: 2, s: { ...styled('header', grid.formats.columns, true), ht: 3 } }))
  result.rowValues.forEach((v, r) => {
    put(row + 3 + r, column, { v, t: 2, s: { ...styled('header', grid.formats.rows, true), ht: 3 } })
    result.columnValues.forEach((_, c) => {
      const value = result.values[r]?.[c]
      put(row + 3 + r, column + 1 + c, typeof value === 'number' && Number.isFinite(value)
        ? { v: value, t: 2, s: styled('formula', grid.formats.values) }
        : { f: '=NA()', s: styled('formula', grid.formats.values) })
    })
  })
  return cells
}

/** The grid's values range (A1, absolute) once computed, for MIN/MAX summaries. */
export function gridValuesRange(grid: PlannedGrid, rows: number, columns: number, sheet?: string | null): string {
  const top = grid.row + 3
  const left = grid.column + 1
  const range = `${a1(top, left)}:${a1(top + rows - 1, left + columns - 1)}`
  return sheet ? `${quoteSheet(sheet)}!${range}` : range
}

/** "Up to date (computed …)" while the inputs still hold the values the grid was computed at (`cell`), else "Out of date…". */
function statusFormulaOf(refs: Array<{ ref: string; cell: string }>, when: number): string {
  const d = new Date(when)
  const pad = (n: number) => String(n).padStart(2, '0')
  const time = `${d.getFullYear()}-${pad(d.getMonth() + 1)}-${pad(d.getDate())} ${pad(d.getHours())}:${pad(d.getMinutes())}`
  const up = `"Up to date (computed ${time} at the values on the right)"`
  const out = `"Out of date: inputs changed since ${time}. Rebuild, or use Finance › Scenarios › Sensitivity Grid…"`
  const tests = refs.map(({ ref, cell }) => `${ref}=${cell}`)
  return `=IF(IFERROR(AND(${tests.join(',')}),FALSE),${up},${out})`
}

export const newSheetId = (prefix: string, key: string) => `${prefix}-${key}-${Date.now().toString(36)}${Math.random().toString(36).slice(2, 7)}`

const finite = (n: unknown): n is number => typeof n === 'number' && Number.isFinite(n)

/** `label must be from min to max` checks for the option validators. */
export function rangeProblem(value: unknown, label: string, min: number, max: number, percent = true): string | null {
  if (!finite(value) || value < min || value > max) {
    const show = (n: number) => (percent ? `${Math.round(n * 10_000) / 100}%` : n.toLocaleString('en-US'))
    return `${label} must be from ${show(min)} to ${show(max)}.`
  }
  return null
}

export { finite as isFiniteNumber }
