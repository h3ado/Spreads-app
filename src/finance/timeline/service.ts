/**
 * The Univer side of timelines: the `SHEET_TIMELINE_PLUGIN` store, inserting a timeline
 * (header block + defined names + definition), editing it (the block regenerated in place),
 * removing it, and keeping each anchor in place as rows/columns are inserted or deleted.
 *
 * Every change is ONE undo step: Univer's undo service merges what is pushed while a group is
 * open (`beginUndoRedoGroup`, append mode: each step's undo mutations replay in reverse), which
 * covers our own mutations (definition, cells, names) and whole Univer commands (inserting or
 * removing columns, with everything their interceptors add: formulas to the right are moved by
 * Univer, our own stored references by src/refs/follow.ts). The definition is pushed first, so
 * the entry it starts carries the step's name in Undo History.
 *
 * No UI imports: runs headless in tests (tests/finance/timeline.test.ts).
 */
import type { IDisposable, IMutationInfo, Injector, Workbook, Worksheet } from '@univerjs/presets'
import { ICommandService, IUndoRedoService, IUniverInstanceService, UniverInstanceType } from '@univerjs/presets'
import { IDefinedNamesService } from '@univerjs/engine-formula'
import { type ISetRangeValuesMutationParams, SetRangeValuesMutation, SetRangeValuesUndoMutationFactory, SetWorksheetColumnCountMutation, SetWorksheetColWidthMutation } from '@univerjs/sheets'
import { followReferences } from '../../refs/follow'
import { moveCell } from '../../refs/mover'
import { KeyedResourceStore, type SetItemParams } from '../../util/keyed-resource'
import { HEADER_HEIGHT, headerCells, headerNames } from './header'
import {
  byName, firstColumn, headerHeightOf, lastColumn, MAX_COLUMN, MAX_PERIODS, newTimelineId, readTimeline, SET_TIMELINE_MUTATION, type Timeline,
  timelineDefinition, type TimelineInput, TIMELINE_NAME, TIMELINE_RESOURCE,
} from './model'
import { periodProblem } from './periods'

const SET_NAME_MUTATION = 'formula.mutation.set-defined-name'
const REMOVE_NAME_MUTATION = 'formula.mutation.remove-defined-name'
const INSERT_COL = 'sheet.command.insert-col'
const REMOVE_COL = 'sheet.command.remove-col'
const WORKBOOK_SCOPE = 'AllDefaultWorkbook'
/** Direction.RIGHT: new columns copy the width of the column before them (the last period's). */
const RIGHT = 1

export interface UpdateOptions {
  /**
   * When the number of periods changes: insert (or delete) whole columns at the right end of the
   * block, so cells to its right move with it (the user confirmed). Otherwise the header block
   * simply writes over (or clears) the header cells beside it.
   */
  shiftColumns?: boolean
}

interface StoredName { id: string; name: string; formulaOrRefString: string; localSheetId?: string; comment?: string; hidden?: boolean }

let stepCount = 0

/** Pixels the header labels need ("Fiscal quarter" at 11pt). */
const LABEL_COLUMN_WIDTH = 100

export class TimelineService {
  readonly store: KeyedResourceStore<Timeline>
  private readonly disposables: IDisposable[] = []

  constructor(private readonly injector: Injector) {
    this.store = new KeyedResourceStore<Timeline>(injector, {
      resource: TIMELINE_RESOURCE,
      mutation: SET_TIMELINE_MUTATION,
      read: (raw, id) => readTimeline(raw, id),
      definition: timelineDefinition,
      max: 100,
    })
    // Anchors follow inserted/deleted/moved rows and columns in the same undo step; a timeline
    // whose anchor cell or sheet is deleted goes with it (undo brings both back).
    this.disposables.push(followReferences(injector, (event) => {
      const redos: Array<IMutationInfo<SetItemParams<Timeline>>> = []
      const undos: Array<IMutationInfo<SetItemParams<Timeline>>> = []
      for (const [id, timeline] of this.store.list(event.unitId)) {
        let cell: { row: number; column: number } | null = { ...timeline.anchor }
        for (const change of event.changes) {
          if (change.kind === 'remove-sheet' && change.sheetId === timeline.sheetId) cell = null
          if (!cell) break
          const next = moveCell(cell, timeline.sheetId, change)
          if (next !== undefined) cell = next
        }
        if (cell && cell.row === timeline.anchor.row && cell.column === timeline.anchor.column) continue
        redos.push({ id: SET_TIMELINE_MUTATION, params: { unitId: event.unitId, id, value: cell ? { ...timeline, anchor: cell } : null } })
        undos.push({ id: SET_TIMELINE_MUTATION, params: { unitId: event.unitId, id, value: timeline } })
      }
      return redos.length ? { redos, undos } : null
    }))
  }

  dispose(): void {
    this.disposables.splice(0).forEach((d) => d.dispose())
    this.store.dispose()
  }

  // ------------------------------------------------------------------ reading

  list(unitId: string): Timeline[] {
    return this.store.list(unitId).map(([, t]) => t)
  }

  /** By id or name (case-insensitive); the only timeline when `key` is left out. */
  find(unitId: string, key?: string): Timeline | undefined {
    const all = this.list(unitId)
    if (key === undefined) return all.length === 1 ? all[0] : undefined
    return all.find((t) => t.id === key) ?? byName(all, key)
  }

  /** Every open workbook's timelines (what the formula worker's copy holds). */
  all(): Record<string, Timeline[]> {
    const units = this.injector.get(IUniverInstanceService).getAllUnitsForType<Workbook>(UniverInstanceType.UNIVER_SHEET)
    const out: Record<string, Timeline[]> = {}
    for (const unit of units) {
      const list = this.list(unit.getUnitId())
      if (list.length) out[unit.getUnitId()] = list
    }
    return out
  }

  private workbook(unitId: string): Workbook {
    const workbook = this.injector.get(IUniverInstanceService).getUnit<Workbook>(unitId, UniverInstanceType.UNIVER_SHEET)
    if (!workbook) throw new Error('The workbook is not open.')
    return workbook
  }

  /** Why `input` cannot be saved (as timeline `id` when editing), or null. */
  problem(unitId: string, input: TimelineInput, id?: string): string | null {
    if (!TIMELINE_NAME.test(input.name)) return 'Name the timeline with letters, digits and _ (start with a letter, at most 31 characters).'
    const clash = this.list(unitId).find((t) => t.id !== id && t.name.toUpperCase() === input.name.toUpperCase())
    if (clash) return `There is already a timeline called ${clash.name}.`
    const sheet = this.workbook(unitId).getSheetBySheetId(input.sheetId)
    if (!sheet) return 'The timeline’s sheet no longer exists.'
    if (!Number.isInteger(input.count) || input.count < 1 || input.count > MAX_PERIODS) return `The number of periods must be 1 to ${MAX_PERIODS}.`
    const problem = periodProblem(input)
    if (problem) return problem
    if (input.anchor.column + input.count > MAX_COLUMN) return 'The timeline runs past the last column of the sheet.'
    const block = { top: input.anchor.row, bottom: input.anchor.row + headerHeightOf(input) - 1, left: input.anchor.column, right: input.anchor.column + input.count }
    const overlap = this.list(unitId).find((t) => t.id !== id && t.sheetId === input.sheetId
      && t.anchor.row <= block.bottom && t.anchor.row + headerHeightOf(t) - 1 >= block.top && t.anchor.column <= block.right && lastColumn(t) >= block.left)
    if (overlap) return `This would overlap the header of the timeline ${overlap.name}.`
    return null
  }

  // ------------------------------------------------------------------ changing

  /** Writes a new timeline's header block and names: one undo step ("Insert timeline Main"). */
  async insert(unitId: string, input: TimelineInput): Promise<Timeline> {
    const problem = this.problem(unitId, input)
    if (problem) throw new Error(problem)
    const timeline: Timeline = { ...clean(input), id: newTimelineId(), columnsPerPeriod: 1 }
    await this.step(unitId, () => {
      this.store.set(unitId, timeline.id, timeline, { label: timeline.adopted ? `Recognise timeline ${timeline.name}` : `Insert timeline ${timeline.name}` })
      // An adopted timeline keeps the workbook's own header: nothing is written over it.
      if (timeline.adopted) return
      this.writeBlock(unitId, timeline)
      this.writeNames(unitId, timeline, null)
    })
    return this.store.get(unitId, timeline.id) ?? timeline
  }

  /**
   * Changes dates, periodicity, count, fiscal year end, stubs or actuals (the anchor and sheet
   * stay) and regenerates the header block in place: one undo step ("Edit timeline Main").
   */
  async update(unitId: string, id: string, input: Partial<TimelineInput>, options: UpdateOptions = {}): Promise<Timeline> {
    const old = this.store.get(unitId, id)
    if (!old) throw new Error('That timeline no longer exists.')
    const merged = { ...old, ...input, sheetId: old.sheetId, anchor: old.anchor, ...(old.adopted ? { adopted: true as const } : {}) }
    for (const key of ['stubStart', 'stubEnd', 'actualsThrough'] as const) if (key in input && !input[key]) delete merged[key]
    const next: Timeline = { ...clean(merged), id, columnsPerPeriod: 1 }
    const problem = this.problem(unitId, next, id)
    if (problem) throw new Error(problem)
    const delta = next.count - old.count
    await this.step(unitId, async () => {
      this.store.set(unitId, id, next, { label: `Edit timeline ${next.name}` })
      const subUnitId = old.sheetId
      // The workbook's own header stays as it is; only the definition changes.
      if (old.adopted) return
      if (delta !== 0 && options.shiftColumns) {
        const commands = this.injector.get(ICommandService)
        const rowCount = this.sheet(unitId, subUnitId).getRowCount()
        if (delta > 0) {
          const start = lastColumn(old) + 1
          this.ensureColumns(unitId, subUnitId, start - 1)
          const ok = await commands.executeCommand(INSERT_COL, { unitId, subUnitId, direction: RIGHT, range: { startRow: 0, endRow: rowCount - 1, startColumn: start, endColumn: start + delta - 1, rangeType: 2 } })
          if (!ok) throw new Error('The columns could not be inserted (is the sheet protected?).')
        } else {
          const ok = await commands.executeCommand(REMOVE_COL, { unitId, subUnitId, range: { startRow: 0, endRow: rowCount - 1, startColumn: lastColumn(next) + 1, endColumn: lastColumn(old), rangeType: 2 } })
          if (!ok) throw new Error('The columns could not be deleted (is the sheet protected?).')
        }
      } else if (delta < 0) {
        this.clearCells(unitId, subUnitId, old.anchor.row, lastColumn(next) + 1, lastColumn(old))
      }
      this.writeBlock(unitId, next)
      this.writeNames(unitId, next, old)
    })
    return this.store.get(unitId, id) ?? next
  }

  /** Forgets a timeline and its names; `clearHeader` also empties its header block. One undo step. */
  async remove(unitId: string, id: string, options: { clearHeader?: boolean } = {}): Promise<boolean> {
    const old = this.store.get(unitId, id)
    if (!old) return false
    await this.step(unitId, () => {
      this.store.set(unitId, id, null, { label: `Delete timeline ${old.name}` })
      if (old.adopted) return
      if (options.clearHeader && this.workbook(unitId).getSheetBySheetId(old.sheetId)) this.clearCells(unitId, old.sheetId, old.anchor.row, old.anchor.column, lastColumn(old))
      this.writeNames(unitId, null, old)
    })
    return true
  }

  /** Runs `work` as one undo step (joins an outer group when one is open, e.g. an AI proposal). */
  private async step(unitId: string, work: () => void | Promise<void>): Promise<void> {
    const undo = this.injector.get(IUndoRedoService)
    let group: IDisposable | null = null
    try {
      group = undo.beginUndoRedoGroup(unitId, `timeline-${++stepCount}`, 'append')
    } catch {
      group = null
    }
    try {
      await work()
    } finally {
      group?.dispose()
    }
  }

  private sheet(unitId: string, sheetId: string): Worksheet {
    const sheet = this.workbook(unitId).getSheetBySheetId(sheetId)
    if (!sheet) throw new Error('The timeline’s sheet no longer exists.')
    return sheet
  }

  private mutate(unitId: string, redo: IMutationInfo, undo: IMutationInfo): void {
    const ok = this.injector.get(ICommandService).syncExecuteCommand(redo.id, redo.params)
    if (!ok) throw new Error('The timeline could not be written.')
    this.injector.get(IUndoRedoService).pushUndoRedo({ unitID: unitId, undoMutations: [undo], redoMutations: [redo] })
  }

  /** Grows the sheet so column `last` exists. */
  private ensureColumns(unitId: string, sheetId: string, last: number): void {
    const count = this.sheet(unitId, sheetId).getColumnCount()
    if (last < count) return
    this.mutate(unitId,
      { id: SetWorksheetColumnCountMutation.id, params: { unitId, subUnitId: sheetId, columnCount: last + 6 } },
      { id: SetWorksheetColumnCountMutation.id, params: { unitId, subUnitId: sheetId, columnCount: count } })
  }

  private setCells(unitId: string, sheetId: string, cellValue: ISetRangeValuesMutationParams['cellValue']): void {
    const params: ISetRangeValuesMutationParams = { unitId, subUnitId: sheetId, cellValue }
    const undo = this.injector.invoke((accessor) => SetRangeValuesUndoMutationFactory(accessor, params))
    this.mutate(unitId, { id: SetRangeValuesMutation.id, params }, { id: SetRangeValuesMutation.id, params: undo })
  }

  private writeBlock(unitId: string, timeline: Timeline): void {
    this.ensureColumns(unitId, timeline.sheetId, lastColumn(timeline))
    this.setCells(unitId, timeline.sheetId, headerCells(timeline))
    this.fitLabelColumn(unitId, timeline)
  }

  /** Widens the label column so "Fiscal quarter" shows in full; never narrows it. */
  private fitLabelColumn(unitId: string, timeline: Timeline): void {
    const column = timeline.anchor.column
    const width = this.sheet(unitId, timeline.sheetId).getColumnWidth(column)
    if (width >= LABEL_COLUMN_WIDTH) return
    const ranges = [{ startRow: 0, endRow: 0, startColumn: column, endColumn: column }]
    const params = (colWidth: number) => ({ unitId, subUnitId: timeline.sheetId, ranges, colWidth })
    this.mutate(unitId, { id: SetWorksheetColWidthMutation.id, params: params(LABEL_COLUMN_WIDTH) }, { id: SetWorksheetColWidthMutation.id, params: params(width) })
  }

  private clearCells(unitId: string, sheetId: string, top: number, from: number, to: number): void {
    if (to < from) return
    const cells: Record<number, Record<number, null>> = {}
    for (let r = top; r < top + HEADER_HEIGHT; r++) {
      cells[r] = {}
      for (let c = from; c <= to; c++) cells[r][c] = null
    }
    this.setCells(unitId, sheetId, cells as unknown as ISetRangeValuesMutationParams['cellValue'])
  }

  /** Sets the header names of `next` (none when null) and removes those of `old` it no longer has. */
  private writeNames(unitId: string, next: Timeline | null, old: Timeline | null): void {
    const names = this.injector.get(IDefinedNamesService)
    const stored = () => Object.values((names.getDefinedNameMap(unitId) ?? {}) as Record<string, StoredName>)
    const wanted = next ? headerNames(next, this.sheet(unitId, next.sheetId).getName()) : []
    for (const { name, ref } of wanted) {
      const existing = stored().find((item) => item.name.toUpperCase() === name.toUpperCase())
      const params = { unitId, id: existing?.id ?? `tl-name-${Date.now().toString(36)}-${Math.random().toString(36).slice(2, 8)}`, name, formulaOrRefString: ref, localSheetId: WORKBOOK_SCOPE, comment: 'Timeline header row (Finance › Timeline)', hidden: false }
      if (existing && existing.formulaOrRefString === ref && existing.localSheetId === WORKBOOK_SCOPE) continue
      this.mutate(unitId, { id: SET_NAME_MUTATION, params }, existing ? { id: SET_NAME_MUTATION, params: { ...existing, unitId } } : { id: REMOVE_NAME_MUTATION, params })
    }
    if (!old) return
    const keep = new Set(wanted.map((w) => w.name.toUpperCase()))
    for (const { name } of headerNames(old, 'x')) {
      if (keep.has(name.toUpperCase())) continue
      const existing = stored().find((item) => item.name.toUpperCase() === name.toUpperCase())
      if (!existing) continue
      this.mutate(unitId, { id: REMOVE_NAME_MUTATION, params: { ...existing, unitId } }, { id: SET_NAME_MUTATION, params: { ...existing, unitId } })
    }
  }
}

/** Only the fields a timeline has (an input object may carry others). */
function clean(input: TimelineInput): Omit<Timeline, 'id' | 'columnsPerPeriod'> {
  const out: Omit<Timeline, 'id' | 'columnsPerPeriod'> = {
    name: input.name.trim(),
    sheetId: input.sheetId,
    anchor: { row: input.anchor.row, column: input.anchor.column },
    firstPeriodStart: input.firstPeriodStart,
    periodicity: input.periodicity,
    count: input.count,
    fiscalYearEndMonth: input.fiscalYearEndMonth,
  }
  if (input.stubStart) out.stubStart = input.stubStart
  if (input.stubEnd) out.stubEnd = input.stubEnd
  if (input.actualsThrough) out.actualsThrough = input.actualsThrough
  if (input.adopted) out.adopted = true
  return out
}

export { firstColumn, lastColumn }
