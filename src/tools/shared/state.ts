/**
 * What the data tools remember about a workbook: outlines, the rows hidden by
 * an advanced filter, subtotal flags and user-defined sort lists.
 *
 * The state is a plugin resource, so it is saved in the workbook snapshot and
 * loaded with it. It changes only through one mutation that carries the
 * workbook's `unitId`, which is what makes a change undoable and marks the
 * document as unsaved. Row and column inserts, deletes and moves are followed
 * by listening to Univer's own mutations; those already carry the `unitId`.
 */
import type { ICommandInfo, IDisposable, IMutationInfo } from '@univerjs/presets'
import { CommandType, ICommandService, IResourceManagerService, UniverInstanceType } from '@univerjs/presets'
import {
  type AxisOutline, cleanOutline, insertIndices, insertInto, isEmptyOutline, moveIndices, normalize, pasteRuns, removeFrom, removeIndices,
  type Run, type SheetOutline, sliceRuns,
} from '../outline/logic'
import { type Engine, injectorOf, mutate, type Target } from './sheet'

export interface SheetState {
  outline?: SheetOutline
  /** Rows hidden by "Filter the list in place", as level-1 runs, so Clear shows exactly those again. */
  filterHidden?: Run[]
  /** "Page break between groups" of the last Subtotal; stored for a future print feature, nothing reads it yet. */
  pageBreaks?: boolean
}

export interface WorkbookState {
  sheets: Record<string, SheetState>
  /** User-defined lists for sorting, each in its intended order. */
  customLists: string[][]
}

export type StateKey = keyof SheetState | 'customLists'

interface SetStateParams {
  unitId: string
  /** `null` for workbook-level keys. */
  subUnitId: string | null
  key: StateKey
  value: unknown
}

export const SET_STATE_MUTATION = 'sheet-tools.mutation.set-state'
const RESOURCE_NAME = 'SHEET_DATA_TOOLS_PLUGIN'

function emptyState(): WorkbookState {
  return { sheets: {}, customLists: [] }
}

function cleanRuns(value: unknown): Run[] {
  return Array.isArray(value)
    ? normalize(value.filter((run): run is Run => Array.isArray(run) && run.length === 3 && run.every((n) => Number.isInteger(n) && n >= 0)))
    : []
}

function parseState(json: string): WorkbookState {
  const state = emptyState()
  let data: Partial<WorkbookState> | null = null
  try {
    data = JSON.parse(json) as Partial<WorkbookState>
  } catch {
    // A damaged resource must not stop the workbook from opening.
    return state
  }
  for (const [sheetId, saved] of Object.entries(data?.sheets ?? {})) {
    const sheet: SheetState = {}
    if (saved?.outline) {
      const outline = cleanOutline(saved.outline)
      if (!isEmptyOutline(outline)) sheet.outline = outline
    }
    const hidden = cleanRuns(saved?.filterHidden)
    if (hidden.length) sheet.filterHidden = hidden
    if (saved?.pageBreaks === true) sheet.pageBreaks = true
    if (Object.keys(sheet).length) state.sheets[sheetId] = sheet
  }
  if (Array.isArray(data?.customLists)) {
    state.customLists = data.customLists
      .filter((list): list is string[] => Array.isArray(list))
      .map((list) => list.filter((item): item is string => typeof item === 'string' && item !== ''))
      .filter((list) => list.length > 0)
  }
  return state
}

interface Removed {
  unitId: string
  subUnitId: string
  axis: 'rows' | 'columns'
  at: number
  count: number
  levels: Run[]
  hidden: Run[]
  collapsed: Array<[number, number]>
  filterHidden: Run[]
}

export class ToolState {
  private readonly disposables: IDisposable[] = []
  private readonly workbooks = new Map<string, WorkbookState>()
  private readonly listeners = new Set<(unitId: string) => void>()
  /** Levels of recently deleted rows and columns, so undoing the delete brings their outline back. */
  private removed: Removed[] = []

  constructor(private readonly engine: Engine) {
    const injector = injectorOf(engine)
    const commands = injector.get(ICommandService)
    this.disposables.push(commands.registerCommand({
      id: SET_STATE_MUTATION,
      type: CommandType.MUTATION,
      handler: (_accessor, params: SetStateParams) => {
        this.apply(params)
        return true
      },
    }))
    this.disposables.push(injector.get(IResourceManagerService).registerPluginResource<WorkbookState>({
      pluginName: RESOURCE_NAME,
      businesses: [UniverInstanceType.UNIVER_SHEET],
      toJson: (unitId) => JSON.stringify(this.workbooks.get(unitId) ?? emptyState()),
      parseJson: parseState,
      onLoad: (unitId, state) => {
        this.workbooks.set(unitId, state)
        this.emit(unitId)
      },
      onUnLoad: (unitId) => {
        this.workbooks.delete(unitId)
        this.removed = this.removed.filter((entry) => entry.unitId !== unitId)
        this.emit(unitId)
      },
    }))
    this.disposables.push(commands.onCommandExecuted((command) => this.follow(command)))
  }

  dispose(): void {
    this.disposables.forEach((d) => d.dispose())
    this.disposables.length = 0
    this.workbooks.clear()
    this.listeners.clear()
    this.removed = []
  }

  subscribe(listener: (unitId: string) => void): () => void {
    this.listeners.add(listener)
    return () => this.listeners.delete(listener)
  }

  private emit(unitId: string): void {
    this.listeners.forEach((listener) => listener(unitId))
  }

  sheet(unitId: string, subUnitId: string): SheetState {
    return this.workbooks.get(unitId)?.sheets[subUnitId] ?? {}
  }

  outline(unitId: string, subUnitId: string): SheetOutline | null {
    return this.sheet(unitId, subUnitId).outline ?? null
  }

  customLists(unitId: string): string[][] {
    return this.workbooks.get(unitId)?.customLists ?? []
  }

  /** Whether any sheet of any open workbook has an outline (the gutter is only loaded when one does). */
  hasOutline(): boolean {
    for (const workbook of this.workbooks.values()) {
      for (const sheet of Object.values(workbook.sheets)) if (!isEmptyOutline(sheet.outline)) return true
    }
    return false
  }

  private read(params: Pick<SetStateParams, 'unitId' | 'subUnitId' | 'key'>): unknown {
    const workbook = this.workbooks.get(params.unitId)
    if (params.key === 'customLists') return workbook?.customLists ?? []
    return params.subUnitId === null ? undefined : workbook?.sheets[params.subUnitId]?.[params.key]
  }

  private apply(params: SetStateParams): void {
    let workbook = this.workbooks.get(params.unitId)
    if (!workbook) this.workbooks.set(params.unitId, workbook = emptyState())
    if (params.key === 'customLists') workbook.customLists = (params.value as string[][] | undefined) ?? []
    else if (params.subUnitId !== null) {
      const sheet: SheetState = { ...workbook.sheets[params.subUnitId] }
      const empty = params.value === undefined || params.value === null || params.value === false
        || (params.key === 'outline' && isEmptyOutline(params.value as SheetOutline))
        || (params.key === 'filterHidden' && !(params.value as Run[]).length)
      if (empty) delete sheet[params.key]
      else (sheet as Record<string, unknown>)[params.key] = params.value
      if (Object.keys(sheet).length) workbook.sheets[params.subUnitId] = sheet
      else delete workbook.sheets[params.subUnitId]
    }
    this.emit(params.unitId)
  }

  /** Changes one piece of state as an undoable step. Call inside a `transaction`. */
  set(target: Pick<Target, 'unitId' | 'subUnitId'>, key: StateKey, value: unknown): void {
    const subUnitId = key === 'customLists' ? null : target.subUnitId
    const before = this.read({ unitId: target.unitId, subUnitId, key })
    const redo: IMutationInfo<SetStateParams> = { id: SET_STATE_MUTATION, params: { unitId: target.unitId, subUnitId, key, value } }
    const undo: IMutationInfo<SetStateParams> = { id: SET_STATE_MUTATION, params: { unitId: target.unitId, subUnitId, key, value: before ?? null } }
    mutate(this.engine, target.unitId, redo, undo)
  }

  // ------------------------------------------------ following the worksheet

  private follow(command: ICommandInfo): void {
    if (command.type !== CommandType.MUTATION) return
    const params = command.params as { unitId?: string; subUnitId?: string; range?: Span; sourceRange?: Span; targetRange?: Span } | undefined
    if (!params?.unitId || !params.subUnitId) return
    const sheet = this.workbooks.get(params.unitId)?.sheets[params.subUnitId]
    const { unitId, subUnitId } = params
    const rows = (span: Span): [number, number] => [span.startRow, span.endRow - span.startRow + 1]
    const columns = (span: Span): [number, number] => [span.startColumn, span.endColumn - span.startColumn + 1]
    switch (command.id) {
      case 'sheet.mutation.insert-row':
        if (params.range) this.inserted(unitId, subUnitId, 'rows', ...rows(params.range))
        break
      case 'sheet.mutation.insert-col':
        if (params.range) this.inserted(unitId, subUnitId, 'columns', ...columns(params.range))
        break
      case 'sheet.mutation.remove-rows':
        if (params.range && sheet) this.deleted(unitId, subUnitId, 'rows', ...rows(params.range))
        break
      case 'sheet.mutation.remove-col':
        if (params.range && sheet) this.deleted(unitId, subUnitId, 'columns', ...columns(params.range))
        break
      case 'sheet.mutation.move-rows':
        if (params.sourceRange && params.targetRange && sheet) this.moved(unitId, subUnitId, 'rows', ...rows(params.sourceRange), params.targetRange.startRow)
        break
      case 'sheet.mutation.move-columns':
        if (params.sourceRange && params.targetRange && sheet) this.moved(unitId, subUnitId, 'columns', ...columns(params.sourceRange), params.targetRange.startColumn)
        break
      default:
    }
  }

  private update(unitId: string, subUnitId: string, axis: 'rows' | 'columns', change: (axis: AxisOutline) => AxisOutline, filter: (runs: Run[]) => Run[]): void {
    const workbook = this.workbooks.get(unitId)
    const sheet = workbook?.sheets[subUnitId]
    if (!workbook || !sheet) return
    const next: SheetState = { ...sheet }
    if (sheet.outline) {
      const outline = { ...sheet.outline, [axis]: change(sheet.outline[axis]) }
      if (isEmptyOutline(outline)) delete next.outline
      else next.outline = outline
    }
    if (axis === 'rows' && sheet.filterHidden) {
      const hidden = filter(sheet.filterHidden)
      if (hidden.length) next.filterHidden = hidden
      else delete next.filterHidden
    }
    if (Object.keys(next).length) workbook.sheets[subUnitId] = next
    else delete workbook.sheets[subUnitId]
    this.emit(unitId)
  }

  private inserted(unitId: string, subUnitId: string, axis: 'rows' | 'columns', at: number, count: number): void {
    // Re-inserting exactly what was just deleted is an undo: restore the levels those rows had.
    const index = this.removed.findIndex((entry) => entry.unitId === unitId && entry.subUnitId === subUnitId && entry.axis === axis && entry.at === at && entry.count === count)
    const memory = index >= 0 ? this.removed.splice(index, 1)[0] : null
    if (memory) {
      const workbook = this.workbooks.get(unitId) ?? emptyState()
      this.workbooks.set(unitId, workbook)
      // The sheet's state may have been dropped entirely when its last group was deleted.
      workbook.sheets[subUnitId] ??= {}
      const sheet = workbook.sheets[subUnitId]
      if (memory.levels.length || memory.hidden.length) sheet.outline ??= cleanOutline(null)
      if (memory.filterHidden.length) sheet.filterHidden ??= []
    }
    if (!this.workbooks.get(unitId)?.sheets[subUnitId]) return
    this.update(unitId, subUnitId, axis, (outline) => {
      if (!memory) return insertIndices(outline, at, count)
      return {
        ...outline,
        levels: pasteRuns(insertInto(outline.levels, at, count, false), at, memory.levels),
        hidden: pasteRuns(insertInto(outline.hidden, at, count, false), at, memory.hidden),
        collapsed: [...outline.collapsed.map(([level, start]): [number, number] => [level, start >= at ? start + count : start]), ...memory.collapsed],
      }
    }, (runs) => (memory ? pasteRuns(insertInto(runs, at, count, false), at, memory.filterHidden) : insertInto(runs, at, count, false)))
  }

  private deleted(unitId: string, subUnitId: string, axis: 'rows' | 'columns', at: number, count: number): void {
    const sheet = this.sheet(unitId, subUnitId)
    const outline = sheet.outline?.[axis]
    const last = at + count - 1
    this.removed.push({
      unitId,
      subUnitId,
      axis,
      at,
      count,
      levels: outline ? sliceRuns(outline.levels, at, last) : [],
      hidden: outline ? sliceRuns(outline.hidden, at, last) : [],
      collapsed: outline ? outline.collapsed.filter(([, start]) => start >= at && start <= last) : [],
      filterHidden: axis === 'rows' && sheet.filterHidden ? sliceRuns(sheet.filterHidden, at, last) : [],
    })
    if (this.removed.length > 50) this.removed.shift()
    this.update(unitId, subUnitId, axis, (o) => removeIndices(o, at, count), (runs) => removeFrom(runs, at, count))
  }

  private moved(unitId: string, subUnitId: string, axis: 'rows' | 'columns', from: number, count: number, to: number): void {
    const carry = (runs: Run[]) => {
      if (to >= from && to <= from + count) return runs
      const destination = to > from ? to - count : to
      return pasteRuns(insertInto(removeFrom(runs, from, count), destination, count, false), destination, sliceRuns(runs, from, from + count - 1))
    }
    this.update(unitId, subUnitId, axis, (o) => moveIndices(o, from, count, to), carry)
  }
}

interface Span {
  startRow: number
  endRow: number
  startColumn: number
  endColumn: number
}
