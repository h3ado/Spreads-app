/**
 * Shared plumbing of the guided model blocks (debt schedule, distribution waterfall): the
 * timeline a block sits on (an existing one, or a new one written with the block), where it goes
 * (a new sheet or a chosen cell), free sheet and defined names, a small row planner that turns
 * row definitions into cells (inputs blue, formulas black, links to other sheets green), and the
 * writer that puts everything into the workbook as ONE undo step.
 *
 * No UI imports: runs headless in tests.
 */
import type { FUniver, ICellData, IDisposable, IMutationInfo, Injector, IStyleData, IWorksheetData, Workbook } from '@univerjs/presets'
import { ICommandService, IUndoRedoService, IUniverInstanceService, mergeWorksheetSnapshotWithDefault, UniverInstanceType } from '@univerjs/presets'
import { IDefinedNamesService, IFunctionService } from '@univerjs/engine-formula'
import {
  InsertSheetMutation, InsertSheetUndoMutationFactory, type ISetRangeValuesMutationParams, SetRangeValuesMutation, SetRangeValuesUndoMutationFactory,
  SetWorksheetActiveOperation,
} from '@univerjs/sheets'
import { columnLabel } from '../../audit/formula/parse'
import { validateName, WORKBOOK_SCOPE } from '../../audit/names/logic'
import { checksStore } from '../../checks/current'
import { type CheckRule, readChecks } from '../../checks/model'
import type { ChecksStore } from '../../checks/store'
import { nameUndoEntry } from '../../history/undo/recorder'
import { quoteSheet } from '../../refs/mover'
import { cellStyle, readsOtherSheet } from '../templates/builder'
import { getTimeline, insertTimeline, listTimelines, resolveTimeline, type ResolvedTimeline, timelineService } from '../timeline/api'
import { HEADER_HEIGHT } from '../timeline/header'
import { byName, MAX_PERIODS, type Periodicity, type TimelineInput, TIMELINE_NAME } from '../timeline/model'
import { computePeriods } from '../timeline/periods'

export { quoteSheet }

// ------------------------------------------------------------------ options shared by the blocks

/** A timeline the workbook has (by name), or a new one written with the block (no actual periods). */
export type BlockTimeline =
  | { kind: 'existing'; name: string }
  | { kind: 'new'; name?: string; firstPeriodStart: string; periodicity: Periodicity; count: number; fiscalYearEndMonth: number }

/** A new sheet (named `name`, or the block's own name, made free with " 2"…), or a cell of an existing sheet. */
export type BlockPlacement =
  | { kind: 'new-sheet'; name?: string }
  | { kind: 'at'; sheetId: string; row: number; column?: number }

export interface BlockDependencies {
  /** The spreadsheet-test store; the running app's one by default (none: no tests are added). */
  checks?: ChecksStore | null
}

export const finite = (n: unknown): n is number => typeof n === 'number' && Number.isFinite(n)

export const injectorOf = (api: FUniver): Injector => (api as unknown as { _injector: Injector })._injector

export function workbookOf(injector: Injector, unitId?: string): Workbook {
  const instances = injector.get(IUniverInstanceService)
  const workbook = unitId
    ? instances.getUnit<Workbook>(unitId, UniverInstanceType.UNIVER_SHEET)
    : instances.getCurrentUnitOfType<Workbook>(UniverInstanceType.UNIVER_SHEET)
  if (!workbook) throw new Error('No workbook is open.')
  return workbook
}

/** Why a timeline choice cannot be used (pure part: a new timeline's fields). */
export function timelineProblem(t: BlockTimeline): string | null {
  if (t.kind === 'existing') return t.name ? null : 'Choose a timeline.'
  if (t.name !== undefined && t.name !== '' && !TIMELINE_NAME.test(t.name)) return 'A timeline name starts with a letter and has only letters, digits and _ (at most 31).'
  if (!/^\d{4}-\d{2}-\d{2}$/.test(t.firstPeriodStart)) return 'Enter the first period’s start date.'
  if (!Number.isInteger(t.count) || t.count < 2) return 'The timeline needs at least two periods.'
  if (t.count > Math.min(MAX_PERIODS, 240)) return 'At most 240 periods.'
  if (!Number.isInteger(t.fiscalYearEndMonth) || t.fiscalYearEndMonth < 1 || t.fiscalYearEndMonth > 12) return 'Choose the fiscal year end month.'
  try {
    computePeriods(t)
  } catch (reason) {
    return reason instanceof Error ? reason.message : String(reason)
  }
  return null
}

/** A sheet name free in the workbook: `base`, else `base 2`… */
export function freeSheetName(workbook: Workbook, base: string): string {
  const taken = new Set(workbook.getSheets().map((s) => s.getName().toLowerCase()))
  if (!taken.has(base.toLowerCase())) return base
  for (let i = 2; ; i++) if (!taken.has(`${base} ${i}`.toLowerCase())) return `${base} ${i}`
}

interface ExistingName { id: string; name: string; scope: string }

function existingNames(injector: Injector, unitId: string): ExistingName[] {
  const defined = Object.values((injector.get(IDefinedNamesService).getDefinedNameMap(unitId) ?? {}) as Record<string, { id: string; name: string; localSheetId?: string }>)
  return defined.map((d) => ({ id: d.id, name: d.name, scope: d.localSheetId ?? WORKBOOK_SCOPE }))
}

/** The workbook's defined name spelled like `name` (case-insensitive), or null. */
export function definedName(injector: Injector, unitId: string, name: string): string | null {
  return existingNames(injector, unitId).find((n) => n.name.toLowerCase() === name.toLowerCase())?.name ?? null
}

/**
 * A name prefix free in the workbook: `base`, else `base2`…, such that no defined name starts
 * with `<prefix>_` and every name in `make(prefix)` is valid.
 */
export function freePrefix(injector: Injector, unitId: string, base: string, make: (prefix: string) => string[]): string {
  const existing = existingNames(injector, unitId)
  const functions = injector.has(IFunctionService) ? injector.get(IFunctionService) : null
  const isFunction = (name: string) => !!functions?.hasExecutor(name.toUpperCase() as never)
  for (let i = 1; i < 100; i++) {
    const prefix = i === 1 ? base : `${base}${i}`
    const lower = `${prefix.toLowerCase()}_`
    if (existing.some((n) => n.name.toLowerCase().startsWith(lower))) continue
    const names = make(prefix)
    const bad = names.map((n) => [n, validateName(n, existing, WORKBOOK_SCOPE, { isFunction })] as const).find(([, problem]) => problem !== null)
    if (bad) {
      if (i === 1 && !/already/i.test(bad[1]!)) throw new Error(`The name ${bad[0]} cannot be used: ${bad[1]}`)
      continue
    }
    return prefix
  }
  throw new Error(`Could not find free names for the ${base} block.`)
}

/** A part of a defined name from free text: letters and digits, starting with a letter. */
export function slug(text: string, fallback: string): string {
  const words = text.normalize('NFKD').replace(/[^A-Za-z0-9 ]+/g, ' ').trim().split(/\s+/).filter(Boolean)
  let out = words.map((w) => w[0].toUpperCase() + w.slice(1)).join('').slice(0, 24)
  if (!out) out = fallback
  if (!/^[A-Za-z]/.test(out)) out = `${fallback}${out}`
  return out
}

/** Slugs for a list of names, made unique by a number. */
export function uniqueSlugs(names: string[], fallback: string): string[] {
  const seen = new Map<string, number>()
  return names.map((name, i) => {
    const base = slug(name, `${fallback}${i + 1}`)
    const n = (seen.get(base.toLowerCase()) ?? 0) + 1
    seen.set(base.toLowerCase(), n)
    return n === 1 ? base : `${base}${n}`
  })
}

// ------------------------------------------------------------------ where the block goes

export interface BlockSite {
  timeline: ResolvedTimeline
  /** A new timeline to insert with the block (anchored on the block's sheet), else null. */
  newTimeline: TimelineInput | null
  /** The sheet the block is written on: a new one (id and name chosen here) or an existing one. */
  sheet: { id: string; name: string; isNew: boolean }
  /** Row labels go here; the period columns are the timeline's. */
  labelColumn: number
  /** First row the block writes (its title). */
  startRow: number
}

/**
 * Resolves the timeline and the place of a block. `base` names a new sheet; a new timeline is
 * anchored at the block's sheet three rows under the title, and the block starts below it.
 */
export function resolveSite(injector: Injector, workbook: Workbook, opts: { timeline: BlockTimeline; placement: BlockPlacement; base: string; runId: string; /** Label column on a new sheet (default A); columns left of it are free for the block. */ labelColumn?: number }): BlockSite {
  const unitId = workbook.getUnitId()
  const problem = timelineProblem(opts.timeline)
  if (problem) throw new Error(problem)
  const placement = opts.placement
  let sheet: BlockSite['sheet']
  if (placement.kind === 'new-sheet') {
    const wanted = placement.name?.trim() || opts.base
    sheet = { id: `${opts.base.toLowerCase()}-${opts.runId}`, name: freeSheetName(workbook, wanted), isNew: true }
  } else {
    const found = workbook.getSheetBySheetId(placement.sheetId)
    if (!found) throw new Error('That sheet no longer exists.')
    if (!Number.isInteger(placement.row) || placement.row < 0) throw new Error('Choose the row the block starts at.')
    sheet = { id: found.getSheetId(), name: found.getName(), isNew: false }
  }
  const startRow = placement.kind === 'at' ? placement.row : 0
  if (opts.timeline.kind === 'existing') {
    const found = getTimeline(unitId, opts.timeline.name)
    if (!found) throw new Error(`There is no timeline called ${opts.timeline.name}.`)
    if (!workbook.getSheetBySheetId(found.timeline.sheetId)) throw new Error('The timeline’s sheet no longer exists.')
    return { timeline: found, newTimeline: null, sheet, labelColumn: found.timeline.anchor.column, startRow }
  }
  if (!timelineService()) throw new Error('Timelines are not available.')
  const t = opts.timeline
  const taken = listTimelines(unitId).map((x) => x.name)
  let name = t.name?.trim() || opts.base
  const stem = name
  for (let i = 2; byName(taken.map((n) => ({ name: n })), name); i++) name = `${stem}${i}`
  const labelColumn = placement.kind === 'at' ? placement.column ?? 0 : opts.labelColumn ?? 0
  const input: TimelineInput = {
    name, sheetId: sheet.id, anchor: { row: startRow + 3, column: labelColumn },
    firstPeriodStart: t.firstPeriodStart, periodicity: t.periodicity, count: t.count, fiscalYearEndMonth: t.fiscalYearEndMonth,
  }
  return { timeline: resolveTimeline({ ...input, id: 'pending', columnsPerPeriod: 1 }), newTimeline: input, sheet, labelColumn, startRow }
}

/** First row under a new timeline's header block (else the row after the title lines). */
export const bodyRow = (site: BlockSite): number => (site.newTimeline ? site.newTimeline.anchor.row + HEADER_HEIGHT + 1 : site.startRow + 3)

/** The periods a block calculates: the forecast periods when the timeline has actuals, else all. */
export function computedPeriods(timeline: ResolvedTimeline): number[] {
  const all = timeline.periods.map((_, i) => i)
  if (!timeline.periods.some((p) => p.actual)) return all
  return all.filter((i) => !timeline.periods[i].actual)
}

// ------------------------------------------------------------------ the row planner

export type Spec = { f: string } | { input: number | null } | { text: string } | { inputText: string }

export interface RowDef {
  key?: string
  label?: string
  /** Section heading: bold, no values. */
  heading?: boolean
  /** Subtotal: bold with a line above. */
  total?: boolean
  bold?: boolean
  format?: string
  /** The cell of period `p` (index into the timeline's periods), or null for none. */
  cell?: (p: number) => Spec | null
  /** A single value in the first period column (settings and results). */
  single?: Spec
  /** A note right of the block (grey italics). */
  note?: string
}

const TOTAL_BORDER: IStyleData['bd'] = { t: { s: 1, cl: { rgb: '#000000' } } }

export function styled(kind: 'input' | 'formula' | 'link' | 'label' | 'title' | 'header' | 'note', format?: string, bold = false, total = false): IStyleData {
  const style = cellStyle(kind, format, bold)
  if (total) style.bd = TOTAL_BORDER
  return style
}

/**
 * Rows of a block on one sheet. Rows are numbered first (`add`), so a formula can point at any
 * row by key (`at`), then `cells()` turns the definitions into cells.
 */
export class RowPlan {
  readonly rows: Record<string, number> = {}
  private readonly defs: Array<{ row: number; def: RowDef }> = []
  private next: number
  formulaCount = 0

  constructor(readonly startRow: number, readonly labelColumn: number, readonly columns: number[]) {
    this.next = startRow
  }

  /** Adds a row (or a blank one) and returns its 0-based row. */
  add(def: RowDef = {}): number {
    const row = this.next++
    if (def.key) {
      if (this.rows[def.key] !== undefined) throw new Error(`block plan: row ${def.key} twice`)
      this.rows[def.key] = row
    }
    this.defs.push({ row, def })
    return row
  }

  get endRow(): number {
    return this.next - 1
  }

  has(key: string): boolean {
    return this.rows[key] !== undefined
  }

  row(key: string): number {
    const row = this.rows[key]
    if (row === undefined) throw new Error(`block plan: no row ${key}`)
    return row
  }

  letter(p: number): string {
    return columnLabel(this.columns[p])
  }

  /** `C12`: line `key` in period `p` (same sheet). */
  at(key: string, p: number): string {
    return `${this.letter(p)}${this.row(key) + 1}`
  }

  /** `$C$12:$H$12`-style range of a line from period `from` to `to`; `anchorFrom` fixes only the start (`$C12:E12`). */
  range(key: string, from: number, to: number, anchorFrom = false): string {
    const r = this.row(key) + 1
    return anchorFrom ? `$${this.letter(from)}${r}:${this.letter(to)}${r}` : `$${this.letter(from)}$${r}:$${this.letter(to)}$${r}`
  }

  /** The single cell of a settings/result row: `$C$12`. */
  single(key: string): string {
    return `$${this.letter(0)}$${this.row(key) + 1}`
  }

  cells(noteColumn: number): Record<number, Record<number, ICellData>> {
    const out: Record<number, Record<number, ICellData>> = {}
    const put = (row: number, column: number, cell: ICellData) => {
      ;(out[row] ??= {})[column] = cell
    }
    const write = (row: number, column: number, spec: Spec, def: RowDef) => {
      if ('f' in spec) {
        put(row, column, { f: `=${spec.f}`, s: styled(readsOtherSheet(spec.f) ? 'link' : 'formula', def.format, !!(def.total || def.bold), !!def.total) })
        this.formulaCount++
      } else if ('text' in spec) {
        put(row, column, { v: spec.text, t: 1, s: styled('label') })
      } else if ('inputText' in spec) {
        put(row, column, { v: spec.inputText, t: 1, s: styled('input') })
      } else {
        put(row, column, spec.input === null ? { s: styled('input', def.format) } : { v: spec.input, t: 2, s: styled('input', def.format) })
      }
    }
    for (const { row, def } of this.defs) {
      if (def.label !== undefined) put(row, this.labelColumn, { v: def.label, t: 1, s: styled('label', undefined, !!(def.heading || def.bold || def.total), !!def.total) })
      if (def.single) write(row, this.columns[0], def.single, def)
      if (def.cell) {
        for (let p = 0; p < this.columns.length; p++) {
          const spec = def.cell(p)
          if (spec) write(row, this.columns[p], spec, def)
          else if (def.total) put(row, this.columns[p], { s: styled('label', undefined, false, true) })
        }
      }
      if (def.note) put(row, noteColumn, { v: def.note, t: 1, s: styled('note') })
    }
    return out
  }
}

/** Cells of `cells` that would write over something in the sheet (value, formula or style-less content). */
export function overwrites(workbook: Workbook, sheetId: string, cells: Record<number, Record<number, ICellData>>): number {
  const sheet = workbook.getSheetBySheetId(sheetId)
  if (!sheet) return 0
  let n = 0
  for (const [r, row] of Object.entries(cells)) {
    for (const c of Object.keys(row)) {
      const existing = sheet.getCellRaw(Number(r), Number(c))
      if (existing && ((existing.v !== undefined && existing.v !== null && existing.v !== '') || existing.f || existing.p)) n++
    }
  }
  return n
}

// ------------------------------------------------------------------ writing

export interface BlockWrite {
  unitId: string
  label: string
  group: string
  site: BlockSite
  /** The block's own cells (on `site.sheet`). */
  cells: Record<number, Record<number, ICellData>>
  /** New-sheet size, widths and frozen panes. */
  sheetShape?: { rowCount: number; columnCount: number; widths: Record<number, number>; freeze: { rows: number; columns: number } }
  /** Cells written on other sheets (linking into a model). */
  more?: Array<{ sheetId: string; cells: Record<number, Record<number, ICellData>> }>
  /** More new sheets, inserted after the block's own (a consolidation's summary sheet). */
  newSheets?: Array<{ id: string; name: string; cells: Record<number, Record<number, ICellData>>; shape: NonNullable<BlockWrite['sheetShape']> }>
  /** The sheet to show when done (default the block's). */
  activate?: string
  names: Array<{ name: string; ref: string; comment: string }>
  /** Spreadsheet tests: an `equals 0` rule per range. */
  tests?: Array<{ name: string; range: string; message: string }>
}

const SET_NAME_MUTATION = 'formula.mutation.set-defined-name'
const REMOVE_NAME_MUTATION = 'formula.mutation.remove-defined-name'

let writes = 0

/** Writes a block as ONE undo step (named `label` in Undo History). Returns the spreadsheet-test ids. */
export async function writeBlock(api: FUniver, w: BlockWrite, deps: BlockDependencies = {}): Promise<string[]> {
  const injector = injectorOf(api)
  const commands = injector.get(ICommandService)
  const undo = injector.get(IUndoRedoService)
  const run = ++writes
  const { unitId, site } = w
  const workbook = workbookOf(injector, unitId)
  let group: IDisposable | null = null
  try {
    group = undo.beginUndoRedoGroup(unitId, `${w.group}-${run}`, 'append')
  } catch {
    group = null // inside an outer group (an AI proposal): join it
  }
  let first = true
  const push = (redos: IMutationInfo[], undos: IMutationInfo[]) => {
    for (const redo of redos) if (!commands.syncExecuteCommand(redo.id, redo.params)) throw new Error('The block could not be written (is the workbook protected?).')
    const item = { unitID: unitId, undoMutations: undos, redoMutations: redos }
    undo.pushUndoRedo(item)
    if (first) nameUndoEntry(item, w.label)
    first = false
    return item
  }
  let tests: string[] = []
  try {
    const insertSheet = (id: string, name: string, shape: NonNullable<BlockWrite['sheetShape']>) => {
      const snapshot = mergeWorksheetSnapshotWithDefault({
        id,
        name,
        rowCount: shape.rowCount,
        columnCount: shape.columnCount,
        columnData: Object.fromEntries(Object.entries(shape.widths).map(([c, width]) => [c, { w: width }])),
        freeze: { xSplit: shape.freeze.columns, ySplit: shape.freeze.rows, startRow: shape.freeze.rows, startColumn: shape.freeze.columns },
        showGridlines: 1,
      } as Partial<IWorksheetData>)
      const params = { unitId, index: workbook.getSheets().length, sheet: snapshot }
      push([{ id: InsertSheetMutation.id, params }], [{ id: 'sheet.mutation.remove-sheet', params: InsertSheetUndoMutationFactory(injector, params) }])
    }
    if (site.sheet.isNew) insertSheet(site.sheet.id, site.sheet.name, w.sheetShape ?? { rowCount: 200, columnCount: 26, widths: {}, freeze: { rows: 0, columns: 0 } })
    const writeCells = (sheetId: string, cells: Record<number, Record<number, ICellData>>) => {
      const params: ISetRangeValuesMutationParams = { unitId, subUnitId: sheetId, cellValue: cells as ISetRangeValuesMutationParams['cellValue'] }
      const undoParams = injector.invoke((accessor) => SetRangeValuesUndoMutationFactory(accessor, params))
      push([{ id: SetRangeValuesMutation.id, params }], [{ id: SetRangeValuesMutation.id, params: undoParams }])
    }
    // The block's cells first (this names the step), then a new timeline's header block above them.
    writeCells(site.sheet.id, w.cells)
    if (site.newTimeline) await insertTimeline(unitId, site.newTimeline)
    for (const extra of w.newSheets ?? []) {
      insertSheet(extra.id, extra.name, extra.shape)
      writeCells(extra.id, extra.cells)
    }
    for (const extra of w.more ?? []) writeCells(extra.sheetId, extra.cells)
    for (const def of w.names) {
      const params = { unitId, id: `blk-name-${run}-${Math.random().toString(36).slice(2, 10)}`, name: def.name, formulaOrRefString: def.ref, localSheetId: WORKBOOK_SCOPE, comment: def.comment, hidden: false }
      push([{ id: SET_NAME_MUTATION, params }], [{ id: REMOVE_NAME_MUTATION, params }])
    }
    const store = deps.checks !== undefined ? deps.checks : checksStore()
    if (store && w.tests?.length) {
      const state = store.get(unitId)
      const rules: CheckRule[] = w.tests.map((test, i) => ({
        id: `${w.group}-test-${run}-${i}-${Math.random().toString(36).slice(2, 6)}`,
        name: test.name,
        kind: 'equals',
        severity: 'error',
        message: test.message,
        sheetId: site.sheet.id,
        range: test.range,
        expected: 0,
        tolerance: 0.000001,
      }))
      store.set(unitId, readChecks({ ...state, rules: [...state.rules, ...rules] }))
      tests = rules.map((r) => r.id)
    }
    commands.syncExecuteCommand(SetWorksheetActiveOperation.id, { unitId, subUnitId: w.activate ?? site.sheet.id })
  } finally {
    group?.dispose()
  }
  return tests
}

/** `'Sheet name'!$C$12` for a single cell. */
export const absCell = (sheetName: string, row: number, column: number): string => `${quoteSheet(sheetName)}!$${columnLabel(column)}$${row + 1}`

/** `'Sheet name'!$C$12:$H$12`. */
export const absRow = (sheetName: string, row: number, from: number, to: number): string => `${quoteSheet(sheetName)}!$${columnLabel(from)}$${row + 1}:$${columnLabel(to)}$${row + 1}`

/** The timeline's name for formulas: `PERIOD.DAYS("Main")`. */
export const tlArg = (timeline: ResolvedTimeline): string => `"${timeline.timeline.name}"`
