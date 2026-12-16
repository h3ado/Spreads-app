/**
 * The input change log: watches cell writes (`sheet.mutation.set-range-values`, however they
 * came: typing, paste, fill, clear, find & replace, a feature's write) while sign-off tracking
 * is on for the workbook, and logs the ones that change input cells (inputs.ts).
 *
 * - Before the mutation runs, the cells it will write are read (old value, formula, blue font)
 *   and classified against the input index; after it, their new values are read.
 * - A normal edit adds one log entry (`edit:<id>`): sheet, cells old → new, who (the
 *   collaboration identity, else "You"), when. Formula edits and structure changes are only
 *   counted per sheet (`counts:<who>`).
 * - Inside Undo, cells going back from an entry's new value to its old one mark that entry
 *   `undone` (never deleted); inside Redo, the reverse clears the mark.
 * - Changes that arrive from collaborators are not logged here: the author's own tracker logged
 *   them, and the entry arrives as a keyed mutation with the author's name.
 *
 * The input index is rebuilt lazily (on the first tracked write after formulas, names or
 * structure changed).
 */
import type { ICellData, IDisposable, IExecutionOptions, Injector, IStyleData, Nullable, Workbook } from '@univerjs/presets'
import { ICommandService, IUniverInstanceService, UniverInstanceType } from '@univerjs/presets'
import { FormulaDataModel } from '@univerjs/engine-formula'
import { columnLabel } from '../audit/formula/parse'
import { type CellState, classifyEdit, INPUT_BLUE, type InputIndex, type InputKind } from './inputs'
import { type CellChange, compaction, type Counts, type InputEdit, isTracking, MAX_CELLS_PER_EDIT, newId, type Who } from './model'
import type { AuditTrailStore } from './store'

export const SET_RANGE_VALUES = 'sheet.mutation.set-range-values'
/** Sheet ids of the Change Report sheets (apply-report.ts). */
export const REPORT_SHEET_PREFIX = 'audit-report-'
const UNDO = 'univer.command.undo'
const REDO = 'univer.command.redo'
const STRUCTURE = new Set([
  'sheet.mutation.insert-row', 'sheet.mutation.insert-col', 'sheet.mutation.remove-rows', 'sheet.mutation.remove-col',
  'sheet.mutation.move-rows', 'sheet.mutation.move-columns', 'sheet.mutation.move-range', 'sheet.mutation.insert-sheet', 'sheet.mutation.remove-sheet',
])
/** Mutations after which the input index must be rebuilt. */
const INDEX_DIRTY = new Set([...STRUCTURE, 'formula.mutation.set-defined-name', 'formula.mutation.remove-defined-name', 'sheet.mutation.set-worksheet-name', 'finance.scenarios.mutation.set'])
/** Cells looked at in one write; a bigger write is logged up to here. */
const MAX_SCAN = 5_000

export interface TrackerOptions {
  /** Who is editing now. */
  who(): Who
  /** The input index of the workbook as it is now. */
  buildIndex(unitId: string): InputIndex | null
  /** A new input edit was logged (for the reason prompt). */
  onEdit?(unitId: string, edit: InputEdit): void
  now?(): number
}

interface Pending {
  params: object
  unitId: string
  sheetId: string
  cells: Array<{ row: number; col: number; before: CellState | null; kinds: InputKind[] | null; beforeFormula: boolean }>
  truncated: number
}

const isObject = (value: unknown): value is Record<string, unknown> => typeof value === 'object' && value !== null

export const whoKey = (who: Who): string => (who.id ? `u-${who.id}`.replace(/[^A-Za-z0-9_.-]/g, '_').slice(0, 80) : 'local')

export class InputTracker {
  private readonly disposables: IDisposable[] = []
  private readonly instances: IUniverInstanceService
  private readonly formulas: FormulaDataModel | null
  private readonly indexes = new Map<string, InputIndex | null>()
  private readonly pending: Pending[] = []
  private mode: Array<'undo' | 'redo'> = []
  private suspended = 0
  /**
   * Cells as they were before Univer's formula pre-write: a typed formula is first written by an
   * `onlyLocal` + `fromFormula` set-range-values, then again by the command's own mutation.
   */
  private readonly pre = new Map<string, { cell: CellState | null; coloured: boolean }>()

  constructor(injector: Injector, private readonly store: AuditTrailStore, private readonly options: TrackerOptions) {
    this.instances = injector.get(IUniverInstanceService)
    let formulas: FormulaDataModel | null = null
    try {
      formulas = injector.get(FormulaDataModel)
    } catch {
      formulas = null
    }
    this.formulas = formulas
    const commands = injector.get(ICommandService)
    this.disposables.push(
      commands.beforeCommandExecuted((info, execution) => this.before(info as { id: string; params?: unknown }, execution)),
      commands.onCommandExecuted((info, execution) => this.after(info as { id: string; params?: unknown }, execution)),
      { dispose: store.subscribe((event) => {
        if (event.type !== 'changed' || event.key === 'settings') this.indexes.delete(event.unitId)
      }) },
    )
  }

  /** Runs `fn` without logging (writes this feature makes itself). */
  suspend<T>(fn: () => T): T {
    this.suspended++
    try {
      return fn()
    } finally {
      this.suspended--
    }
  }

  /** Forget the input index (inputs marked, a workbook loaded). */
  invalidate(unitId?: string): void {
    if (unitId) this.indexes.delete(unitId)
    else this.indexes.clear()
  }

  private index(unitId: string): InputIndex | null {
    if (!this.indexes.has(unitId)) {
      let index: InputIndex | null = null
      try {
        index = this.options.buildIndex(unitId)
      } catch {
        index = null
      }
      this.indexes.set(unitId, index)
    }
    return this.indexes.get(unitId) ?? null
  }

  private workbook(unitId: string): Workbook | null {
    return this.instances.getUnit<Workbook>(unitId, UniverInstanceType.UNIVER_SHEET) ?? null
  }

  private state(workbook: Workbook, sheetId: string, row: number, col: number): { cell: CellState | null; coloured: boolean } {
    const sheet = workbook.getSheetBySheetId(sheetId)
    const raw: Nullable<ICellData> = sheet?.getCellRaw(row, col)
    if (!raw) return { cell: null, coloured: false }
    let f: string | null = typeof raw.f === 'string' && raw.f.startsWith('=') ? raw.f : null
    if (!f && raw.si) {
      try {
        f = this.formulas?.getFormulaStringByCell(row, col, sheetId, workbook.getUnitId()) ?? '=…'
      } catch {
        f = '=…'
      }
    }
    let v: CellState['v'] = (raw.v ?? null) as CellState['v']
    if (v === null && raw.p?.body?.dataStream) v = raw.p.body.dataStream.replace(/\r?\n$/, '')
    if (v === '') v = null
    if (raw.t === 3 && v !== null) v = v === 1 || v === true || v === 'TRUE'
    if (typeof v === 'object') v = null
    const style = (typeof raw.s === 'string' ? workbook.getStyles().get(raw.s) : raw.s) as Nullable<IStyleData>
    const colour = style?.cl?.rgb
    return { cell: v === null && !f ? null : { v, f }, coloured: typeof colour === 'string' && colour.toLowerCase() === INPUT_BLUE }
  }

  private before(info: { id: string; params?: unknown }, execution?: IExecutionOptions): void {
    if (info.id === UNDO) this.mode.push('undo')
    else if (info.id === REDO) this.mode.push('redo')
    if (info.id !== SET_RANGE_VALUES || execution?.fromCollab || this.suspended) return
    const params = info.params as { unitId?: string; subUnitId?: string; cellValue?: Record<string, Record<string, unknown>> } | undefined
    if (!params?.unitId || !params.subUnitId || !isObject(params.cellValue)) return
    if (!isTracking(this.store.get(params.unitId))) return
    const workbook = this.workbook(params.unitId)
    if (!workbook) return
    const flags = execution as (IExecutionOptions & { fromFormula?: boolean; applyFormulaCalculationResult?: boolean }) | undefined
    if (execution?.onlyLocal) {
      // The formula pre-write: remember the cells as they were (calculation results are not edits).
      if (!flags?.fromFormula || flags.applyFormulaCalculationResult) return
      for (const [r, row] of Object.entries(params.cellValue)) {
        if (!isObject(row)) continue
        for (const c of Object.keys(row).slice(0, MAX_SCAN)) {
          const key = `${params.unitId}|${params.subUnitId}|${r}|${c}`
          if (!this.pre.has(key)) this.pre.set(key, this.state(workbook, params.subUnitId, Number(r), Number(c)))
        }
      }
      return
    }
    const index = this.mode.length ? null : this.index(params.unitId)
    const pending: Pending = { params: info.params as object, unitId: params.unitId, sheetId: params.subUnitId, cells: [], truncated: 0 }
    let seen = 0
    for (const [r, row] of Object.entries(params.cellValue)) {
      if (!isObject(row)) continue
      for (const c of Object.keys(row)) {
        if (seen++ >= MAX_SCAN) {
          pending.truncated++
          continue
        }
        const rr = Number(r)
        const cc = Number(c)
        const key = `${params.unitId}|${params.subUnitId}|${r}|${c}`
        const { cell, coloured } = this.pre.get(key) ?? this.state(workbook, params.subUnitId, rr, cc)
        this.pre.delete(key)
        pending.cells.push({ row: rr, col: cc, before: cell, kinds: index ? (classifyEdit(index, params.subUnitId, rr, cc, cell, { v: 1, f: null }, coloured) as InputKind[] | null) : null, beforeFormula: !!cell?.f })
      }
    }
    this.pending.push(pending)
    if (this.pre.size > 50_000) this.pre.clear()
  }

  private after(info: { id: string; params?: unknown }, execution?: IExecutionOptions): void {
    if (info.id === UNDO || info.id === REDO) {
      this.mode.pop()
      return
    }
    const unitId = isObject(info.params) && typeof info.params.unitId === 'string' ? info.params.unitId : ''
    if (INDEX_DIRTY.has(info.id)) {
      this.indexes.delete(unitId)
      if (STRUCTURE.has(info.id) && !execution?.fromCollab && !this.mode.length && unitId && isTracking(this.store.get(unitId))) {
        const sheetId = isObject(info.params) && typeof info.params.subUnitId === 'string' ? info.params.subUnitId : isObject(info.params) && isObject(info.params.sheet) && typeof info.params.sheet.id === 'string' ? info.params.sheet.id : ''
        // The Change Report sheets are this feature's own output (left out of content hashes too):
        // writing, or deleting, one is not a structure change of the model.
        if (sheetId && !this.suspended && !this.isReportSheet(unitId, sheetId)) this.count(unitId, sheetId, 'structure')
      }
    }
    if (info.id !== SET_RANGE_VALUES) return
    const at = this.pending.findIndex((p) => p.params === info.params)
    const pending = at >= 0 ? this.pending.splice(at, 1)[0] : null
    const cellValue = isObject(info.params) && isObject(info.params.cellValue) ? info.params.cellValue : null
    // Any formula written (or removed) changes what formulas read.
    if (cellValue && Object.values(cellValue).some((row) => isObject(row) && Object.values(row).some((cell) => isObject(cell) && (cell.f || cell.si)))) this.indexes.delete(unitId)
    if (!pending) return
    if (pending.cells.some((c) => c.beforeFormula)) this.indexes.delete(unitId)
    try {
      this.record(pending)
    } catch (error) {
      console.error('Audit trail', error)
    }
  }

  private record(pending: Pending): void {
    const workbook = this.workbook(pending.unitId)
    if (!workbook) return
    const sheetName = workbook.getSheetBySheetId(pending.sheetId)?.getName() ?? pending.sheetId
    const changes: Array<{ row: number; col: number; before: CellState | null; after: CellState | null; kinds: InputKind[] | null }> = []
    let formulaEdit = false
    for (const cell of pending.cells) {
      const after = this.state(workbook, pending.sheetId, cell.row, cell.col).cell
      if (same(cell.before, after)) continue
      if (cell.before?.f || after?.f) formulaEdit = true
      changes.push({ ...cell, after })
    }
    if (!changes.length) return
    const mode = this.mode.at(-1)
    if (mode) {
      this.reverse(pending.unitId, pending.sheetId, changes, mode)
      return
    }
    if (formulaEdit) this.count(pending.unitId, pending.sheetId, 'formulas', sheetName)
    const inputs = changes.filter((c) => c.kinds && !c.before?.f && (c.before !== null || (c.after !== null && !c.after.f)))
    if (!inputs.length) return
    const kinds = [...new Set(inputs.flatMap((c) => c.kinds ?? []))]
    const listed: CellChange[] = inputs.slice(0, MAX_CELLS_PER_EDIT).map((c) => ({
      row: c.row, col: c.col, a1: `${columnLabel(c.col)}${c.row + 1}`, old: c.before?.v ?? null,
      new: c.after?.f ? c.after.f : c.after?.v ?? null, ...(c.after?.f ? { newFormula: c.after.f } : {}),
    }))
    const now = this.options.now?.() ?? Date.now()
    const edit: InputEdit = {
      id: newId(now), at: now, sheetId: pending.sheetId, sheetName, who: this.options.who(), cells: listed,
      ...(inputs.length - listed.length + pending.truncated > 0 ? { more: inputs.length - listed.length + pending.truncated } : {}),
      kinds,
    }
    this.store.set(pending.unitId, `edit:${edit.id}`, edit)
    const compact = compaction(this.store.get(pending.unitId))
    if (compact) {
      for (const id of compact.remove) this.store.set(pending.unitId, `edit:${id}`, null)
      this.store.set(pending.unitId, 'archive', compact.archive)
    }
    this.options.onEdit?.(pending.unitId, edit)
  }

  /** Undo marks the matching entry undone; redo clears the mark. */
  private reverse(unitId: string, sheetId: string, changes: Array<{ row: number; col: number; before: CellState | null; after: CellState | null }>, mode: 'undo' | 'redo'): void {
    const byCell = new Map(changes.map((c) => [`${c.row}|${c.col}`, c]))
    const edits = Object.values(this.store.get(unitId).edits)
      .filter((e) => e.sheetId === sheetId && !!e.undone === (mode === 'redo'))
      .sort((a, b) => b.at - a.at)
    for (const edit of edits) {
      const touched = edit.cells.filter((cell) => byCell.has(`${cell.row}|${cell.col}`))
      if (!touched.length) continue
      const matches = touched.every((cell) => {
        const change = byCell.get(`${cell.row}|${cell.col}`)!
        const logged = { old: cell.old, new: cell.newFormula ?? cell.new }
        const before = valueOf(change.before)
        const after = valueOf(change.after)
        return mode === 'undo' ? before === logged.new && after === logged.old : before === logged.old && after === logged.new
      })
      if (!matches) continue
      const next = { ...edit }
      if (mode === 'undo') next.undone = true
      else delete next.undone
      this.store.set(unitId, `edit:${edit.id}`, next)
      return
    }
  }

  private isReportSheet(unitId: string, sheetId: string): boolean {
    return sheetId.startsWith(REPORT_SHEET_PREFIX) || this.store.get(unitId).settings.reportSheets.includes(sheetId)
  }

  private count(unitId: string, sheetId: string, field: 'formulas' | 'structure', sheetName?: string): void {
    const who = this.options.who()
    const key = whoKey(who)
    const current: Counts = this.store.get(unitId).counts[key] ?? { who, since: this.options.now?.() ?? Date.now(), sheets: {} }
    const name = sheetName ?? this.workbook(unitId)?.getSheetBySheetId(sheetId)?.getName() ?? current.sheets[sheetId]?.name ?? sheetId
    const sheet = current.sheets[sheetId] ?? { name, formulas: 0, structure: 0 }
    this.store.set(unitId, `counts:${key}`, { ...current, who, sheets: { ...current.sheets, [sheetId]: { ...sheet, name, [field]: sheet[field] + 1 } } })
  }

  dispose(): void {
    this.disposables.forEach((d) => d.dispose())
    this.disposables.length = 0
  }
}

const valueOf = (cell: CellState | null) => (cell?.f ? cell.f : cell?.v ?? null)
const same = (a: CellState | null, b: CellState | null) => valueOf(a) === valueOf(b)
