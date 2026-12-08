/**
 * What formula auditing saves with a workbook: the watch list, the cells whose
 * error indicator the user dismissed, which error-checking rules are on, and
 * the calculation mode.
 *
 * It is a Univer plugin resource, so `workbook.save()` includes it and
 * `createWorkbook` hands it back. It changes only through the mutations
 * registered here, which carry the workbook's `unitId`: that is what makes a
 * change count as an unsaved edit. View state (arrows, Show Formulas, whether
 * the watch panel is open) is deliberately not here.
 *
 * Loaded at startup (a workbook opened from a file must find the resource hook
 * in place), so no UI and no calculation in this file.
 */
import type { IDisposable, Injector } from '@univerjs/presets'
import { CommandType, ICommandService, IResourceManagerService, UniverInstanceType } from '@univerjs/presets'

/** Name of the resource inside a saved workbook. Stored in files: never rename. */
export const AUDIT_RESOURCE = 'SHEET_AUDIT_PLUGIN'
export const SET_WATCHES_MUTATION = 'audit.mutation.set-watches'
export const SET_IGNORED_MUTATION = 'audit.mutation.set-ignored-errors'
export const SET_OPTIONS_MUTATION = 'audit.mutation.set-options'

export interface CellAddress {
  sheetId: string
  row: number
  column: number
}

/** Ids are stored in files: never rename. */
export const RULE_IDS = [
  'errorValue', 'inconsistentFormula', 'omittedCells', 'numberAsText', 'unlockedFormula',
  'emptyReference', 'twoDigitYear', 'inconsistentColumn', 'hardCoded',
] as const
export type RuleId = typeof RULE_IDS[number]

export const DEFAULT_RULES: Record<RuleId, boolean> = {
  errorValue: true,
  inconsistentFormula: true,
  omittedCells: true,
  numberAsText: true,
  unlockedFormula: true,
  // Off in Excel by default too: most models refer to cells that are legitimately still empty.
  emptyReference: false,
  twoDigitYear: true,
  inconsistentColumn: true,
  // Not an Excel rule; a model check the user turns on.
  hardCoded: false,
}

export type CalculationMode = 'auto' | 'manual'

export interface AuditState {
  watches: CellAddress[]
  /** Cells whose error indicator is dismissed, per sheet, as `row,column`. */
  ignored: Record<string, string[]>
  /** Background checking as a whole, then rule by rule. */
  checking: boolean
  rules: Record<RuleId, boolean>
  calculation: CalculationMode
}

export const emptyState = (): AuditState => ({ watches: [], ignored: {}, checking: true, rules: { ...DEFAULT_RULES }, calculation: 'auto' })

export function isDefaultState(state: AuditState): boolean {
  return !state.watches.length && !Object.keys(state.ignored).length && state.checking && state.calculation === 'auto'
    && RULE_IDS.every((id) => state.rules[id] === DEFAULT_RULES[id])
}

const isIndex = (value: unknown): value is number => typeof value === 'number' && Number.isInteger(value) && value >= 0

/** Reads saved state defensively: a file is input, and may come from another version. */
export function readState(raw: unknown): AuditState {
  const state = emptyState()
  if (!raw || typeof raw !== 'object') return state
  const source = raw as Partial<Record<keyof AuditState, unknown>>
  if (Array.isArray(source.watches)) {
    const seen = new Set<string>()
    for (const item of source.watches as Array<Partial<CellAddress> | null>) {
      if (!item || typeof item.sheetId !== 'string' || !isIndex(item.row) || !isIndex(item.column)) continue
      const key = `${item.sheetId}!${item.row},${item.column}`
      if (seen.has(key)) continue
      seen.add(key)
      state.watches.push({ sheetId: item.sheetId, row: item.row, column: item.column })
    }
  }
  if (source.ignored && typeof source.ignored === 'object') {
    for (const [sheetId, cells] of Object.entries(source.ignored as Record<string, unknown>)) {
      if (!Array.isArray(cells)) continue
      const keys = [...new Set(cells.filter((cell): cell is string => typeof cell === 'string' && /^\d+,\d+$/.test(cell)))]
      if (keys.length) state.ignored[sheetId] = keys
    }
  }
  if (typeof source.checking === 'boolean') state.checking = source.checking
  if (source.rules && typeof source.rules === 'object') {
    for (const id of RULE_IDS) {
      const value = (source.rules as Record<string, unknown>)[id]
      if (typeof value === 'boolean') state.rules[id] = value
    }
  }
  if (source.calculation === 'manual') state.calculation = 'manual'
  return state
}

export interface SetWatchesParams {
  unitId: string
  watches: CellAddress[]
}

export interface SetIgnoredParams {
  unitId: string
  subUnitId: string
  /** `row,column` keys; empty clears the sheet's marks. */
  cells: string[]
}

export interface SetOptionsParams {
  unitId: string
  checking?: boolean
  rules?: Partial<Record<RuleId, boolean>>
  calculation?: CalculationMode
}

export type StoreEvent =
  | { type: 'watches' | 'options' | 'loaded' | 'unloaded'; unitId: string }
  | { type: 'ignored'; unitId: string; sheetId: string }

export type Axis = 'row' | 'column'

/**
 * Where an index ends up after rows (columns) are inserted before `start` or the
 * span `start..start+count-1` is deleted. Null when the index itself was deleted.
 */
export function shiftIndex(index: number, kind: 'insert' | 'remove', start: number, count: number): number | null {
  if (kind === 'insert') return index >= start ? index + count : index
  if (index < start) return index
  return index >= start + count ? index - count : null
}

/** Where an index ends up after the span `from..from+count-1` is moved so that it starts before old position `to`. */
export function moveIndex(index: number, from: number, count: number, to: number): number {
  if (index >= from && index < from + count) return index - from + (to > from ? to - count : to)
  if (to > from) return index >= from + count && index < to ? index - count : index
  return index >= to && index < from ? index + count : index
}

interface Span {
  startRow: number
  endRow: number
  startColumn: number
  endColumn: number
}

/**
 * For a mutation that changes the shape of a sheet: where a cell of that sheet ends up
 * (null if it is deleted). Null for mutations that move nothing.
 */
export function addressMapper(id: string, params: Record<string, unknown> | undefined): ((row: number, column: number) => [number, number] | null) | null {
  const range = params?.range as Span | undefined
  const along = (axis: Axis, kind: 'insert' | 'remove') => {
    if (!range) return null
    const start = axis === 'row' ? range.startRow : range.startColumn
    const count = (axis === 'row' ? range.endRow : range.endColumn) - start + 1
    return (row: number, column: number): [number, number] | null => {
      const moved = shiftIndex(axis === 'row' ? row : column, kind, start, count)
      return moved === null ? null : axis === 'row' ? [moved, column] : [row, moved]
    }
  }
  switch (id) {
    case 'sheet.mutation.insert-row': return along('row', 'insert')
    case 'sheet.mutation.remove-rows': return along('row', 'remove')
    case 'sheet.mutation.insert-col': return along('column', 'insert')
    case 'sheet.mutation.remove-col': return along('column', 'remove')
    case 'sheet.mutation.move-rows':
    case 'sheet.mutation.move-columns': {
      const source = params?.sourceRange as Span | undefined
      const target = params?.targetRange as Span | undefined
      if (!source || !target) return null
      const rows = id === 'sheet.mutation.move-rows'
      const from = rows ? source.startRow : source.startColumn
      const count = (rows ? source.endRow : source.endColumn) - from + 1
      const to = rows ? target.startRow : target.startColumn
      return (row, column) => (rows ? [moveIndex(row, from, count, to), column] : [row, moveIndex(column, from, count, to)])
    }
    case 'sheet.mutation.remove-sheet': return () => null
    default: return null
  }
}

export class AuditStore {
  private readonly states = new Map<string, AuditState>()
  private readonly listeners = new Set<(event: StoreEvent) => void>()
  private readonly disposables: IDisposable[] = []

  constructor(injector: Injector) {
    const commands = injector.get(ICommandService)
    this.disposables.push(
      commands.registerCommand({
        id: SET_WATCHES_MUTATION,
        type: CommandType.MUTATION,
        handler: (_accessor, params?: SetWatchesParams) => {
          if (!params) return false
          this.states.set(params.unitId, { ...this.get(params.unitId), watches: readState({ watches: params.watches }).watches })
          this.emit({ type: 'watches', unitId: params.unitId })
          return true
        },
      }),
      commands.registerCommand({
        id: SET_IGNORED_MUTATION,
        type: CommandType.MUTATION,
        handler: (_accessor, params?: SetIgnoredParams) => {
          if (!params) return false
          const state = this.get(params.unitId)
          const ignored = { ...state.ignored }
          if (params.cells.length) ignored[params.subUnitId] = [...new Set(params.cells)]
          else delete ignored[params.subUnitId]
          this.states.set(params.unitId, { ...state, ignored })
          this.emit({ type: 'ignored', unitId: params.unitId, sheetId: params.subUnitId })
          return true
        },
      }),
      commands.registerCommand({
        id: SET_OPTIONS_MUTATION,
        type: CommandType.MUTATION,
        handler: (_accessor, params?: SetOptionsParams) => {
          if (!params) return false
          const state = this.get(params.unitId)
          this.states.set(params.unitId, {
            ...state,
            checking: params.checking ?? state.checking,
            rules: { ...state.rules, ...params.rules },
            calculation: params.calculation ?? state.calculation,
          })
          this.emit({ type: 'options', unitId: params.unitId })
          return true
        },
      }),
      injector.get(IResourceManagerService).registerPluginResource<AuditState>({
        pluginName: AUDIT_RESOURCE,
        businesses: [UniverInstanceType.UNIVER_SHEET],
        toJson: (unitId) => {
          const state = this.states.get(unitId)
          return state && !isDefaultState(state) ? JSON.stringify(state) : ''
        },
        parseJson: (json) => {
          try {
            return readState(json ? JSON.parse(json) : null)
          } catch {
            // A damaged resource costs the audit settings, not the workbook.
            return emptyState()
          }
        },
        onLoad: (unitId, state) => {
          this.states.set(unitId, readState(state))
          this.emit({ type: 'loaded', unitId })
        },
        onUnLoad: (unitId) => {
          this.states.delete(unitId)
          this.emit({ type: 'unloaded', unitId })
        },
      }),
      // Watches and ignore marks are cell addresses, so they move with the rows and columns around them.
      commands.onCommandExecuted((command) => {
        if (command.type !== CommandType.MUTATION || !command.id.startsWith('sheet.mutation.')) return
        this.follow(command.id, command.params as Record<string, unknown> | undefined)
      }),
    )
  }

  /** The state of a workbook; a default one if it has none. Treat as read-only. */
  get(unitId: string): AuditState {
    return this.states.get(unitId) ?? emptyState()
  }

  has(unitId: string): boolean {
    const state = this.states.get(unitId)
    return !!state && !isDefaultState(state)
  }

  ignoredSet(unitId: string, sheetId: string): Set<string> {
    return new Set(this.states.get(unitId)?.ignored[sheetId] ?? [])
  }

  subscribe(listener: (event: StoreEvent) => void): () => void {
    this.listeners.add(listener)
    return () => this.listeners.delete(listener)
  }

  private emit(event: StoreEvent): void {
    for (const listener of [...this.listeners]) listener(event)
  }

  /**
   * Keeps addresses pointing at the same cells when the sheet around them changes shape.
   * This runs for the original mutation, its undo and its redo alike, and is bookkeeping that
   * follows from that mutation, so it edits the state directly instead of issuing another one.
   */
  private follow(id: string, params: Record<string, unknown> | undefined): void {
    const unitId = params?.unitId as string | undefined
    const sheetId = params?.subUnitId as string | undefined
    const state = unitId ? this.states.get(unitId) : undefined
    if (!unitId || !sheetId || !state) return
    const move = addressMapper(id, params)
    if (!move) return

    const watches: CellAddress[] = []
    let changed = false
    for (const watch of state.watches) {
      if (watch.sheetId !== sheetId) {
        watches.push(watch)
        continue
      }
      const moved = move(watch.row, watch.column)
      if (!moved || moved[0] !== watch.row || moved[1] !== watch.column) changed = true
      if (moved) watches.push({ sheetId, row: moved[0], column: moved[1] })
    }
    const marks = state.ignored[sheetId]
    let ignored = state.ignored
    if (marks?.length) {
      const next = marks.flatMap((key) => {
        const [row, column] = key.split(',').map(Number)
        const moved = move(row, column)
        return moved ? [`${moved[0]},${moved[1]}`] : []
      })
      ignored = { ...state.ignored }
      if (next.length) ignored[sheetId] = next
      else delete ignored[sheetId]
    }
    this.states.set(unitId, { ...state, watches: readState({ watches }).watches, ignored })
    if (changed) this.emit({ type: 'watches', unitId })
    if (marks?.length) this.emit({ type: 'ignored', unitId, sheetId })
  }

  dispose(): void {
    this.disposables.forEach((d) => d.dispose())
    this.disposables.length = 0
    this.listeners.clear()
    this.states.clear()
  }
}
