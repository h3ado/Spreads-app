/**
 * What the finance tools save with a workbook: the last market data each
 * STOCKHISTORY/STOCKQUOTE request received (so a reopened workbook shows its
 * values offline), the model-check findings the user chose to ignore, and the
 * model check's allow-list of plain numbers.
 *
 * A Univer plugin resource, like the audit and what-if stores. Ignore marks and
 * the allow-list change through mutations that carry the workbook's `unitId`
 * (undoable, and they count as unsaved edits). Market data arriving from the
 * server is not an edit: it is written here directly and saved with the next Save.
 *
 * Loaded at startup (the resource hook must be in place before a workbook loads),
 * so no UI and no calculation here.
 */
import type { IDisposable, Injector } from '@univerjs/presets'
import { CommandType, ICommandService, IResourceManagerService, UniverInstanceType } from '@univerjs/presets'
import { addressMapper } from '../audit/store'
import { isEntryData, type MarketEntry, requestOfKey } from './market/protocol'

/** Name of the resource inside a saved workbook. Stored in files: never rename. */
export const FINANCE_RESOURCE = 'SHEET_FINANCE_PLUGIN'
export const SET_IGNORED_FINDINGS_MUTATION = 'finance.mutation.set-ignored-findings'
export const SET_ALLOW_LIST_MUTATION = 'finance.mutation.set-allow-list'

/** Numbers the hard-coded check lets through unless the workbook says otherwise. */
export const DEFAULT_ALLOW_LIST: readonly number[] = [0, 1, -1, 2, 7, 12, 52, 100, 360, 365, 1000]
/** Saved market answers per workbook, at most; the oldest go first. */
const MAX_MARKET_ENTRIES = 400

export interface SavedMarketEntry {
  data: Extract<MarketEntry, { state: 'done' }>['data']
  fetchedAt: number
}

export interface FinanceState {
  version: 1
  market: Record<string, SavedMarketEntry>
  /** Finding ids (`rule|sheetId|row,column`) the user ignored. */
  ignored: string[]
  /** The model check's allow-list, or null for the default. */
  allow: number[] | null
}

export const emptyFinanceState = (): FinanceState => ({ version: 1, market: {}, ignored: [], allow: null })

const isEmpty = (state: FinanceState) => !Object.keys(state.market).length && !state.ignored.length && state.allow === null

export const findingId = (rule: string, sheetId: string, row: number, column: number): string => `${rule}|${sheetId}|${row},${column}`

/** Reads saved state defensively: a file is input. */
export function readFinanceState(raw: unknown): FinanceState {
  const state = emptyFinanceState()
  if (!raw || typeof raw !== 'object') return state
  const source = raw as Partial<Record<keyof FinanceState, unknown>>
  if (source.market && typeof source.market === 'object') {
    for (const [key, value] of Object.entries(source.market as Record<string, unknown>)) {
      const request = requestOfKey(key)
      const entry = value as Partial<SavedMarketEntry> | null
      if (!request || !entry || !isEntryData(request, entry.data)) continue
      state.market[key] = { data: entry.data, fetchedAt: typeof entry.fetchedAt === 'number' ? entry.fetchedAt : 0 }
    }
  }
  if (Array.isArray(source.ignored)) state.ignored = [...new Set(source.ignored.filter((id): id is string => typeof id === 'string' && /^\w+\|[^|]+\|\d+,\d+$/.test(id)))]
  if (Array.isArray(source.allow)) state.allow = source.allow.filter((n): n is number => typeof n === 'number' && Number.isFinite(n))
  return state
}

export interface SetIgnoredFindingsParams {
  unitId: string
  ignored: string[]
}

export interface SetAllowListParams {
  unitId: string
  allow: number[] | null
}

export type FinanceStoreEvent = { type: 'ignored' | 'allow' | 'market' | 'loaded' | 'unloaded'; unitId: string }

export class FinanceStore {
  private readonly states = new Map<string, FinanceState>()
  private readonly listeners = new Set<(event: FinanceStoreEvent) => void>()
  private readonly disposables: IDisposable[] = []

  constructor(injector: Injector) {
    const commands = injector.get(ICommandService)
    this.disposables.push(
      commands.registerCommand({
        id: SET_IGNORED_FINDINGS_MUTATION,
        type: CommandType.MUTATION,
        handler: (_accessor, params?: SetIgnoredFindingsParams) => {
          if (!params) return false
          this.states.set(params.unitId, { ...this.get(params.unitId), ignored: [...new Set(params.ignored)] })
          this.emit({ type: 'ignored', unitId: params.unitId })
          return true
        },
      }),
      commands.registerCommand({
        id: SET_ALLOW_LIST_MUTATION,
        type: CommandType.MUTATION,
        handler: (_accessor, params?: SetAllowListParams) => {
          if (!params) return false
          this.states.set(params.unitId, { ...this.get(params.unitId), allow: params.allow ? [...params.allow] : null })
          this.emit({ type: 'allow', unitId: params.unitId })
          return true
        },
      }),
      injector.get(IResourceManagerService).registerPluginResource<FinanceState>({
        pluginName: FINANCE_RESOURCE,
        businesses: [UniverInstanceType.UNIVER_SHEET],
        toJson: (unitId) => {
          const state = this.states.get(unitId)
          return state && !isEmpty(state) ? JSON.stringify(state) : ''
        },
        parseJson: (json) => {
          try {
            return readFinanceState(json ? JSON.parse(json) : null)
          } catch {
            // A damaged resource costs the saved market data and ignore marks, not the workbook.
            return emptyFinanceState()
          }
        },
        onLoad: (unitId, state) => {
          this.states.set(unitId, readFinanceState(state))
          this.emit({ type: 'loaded', unitId })
        },
        onUnLoad: (unitId) => {
          this.states.delete(unitId)
          this.emit({ type: 'unloaded', unitId })
        },
      }),
      // Ignore marks are cell addresses: they follow inserted, deleted and moved rows and columns.
      commands.onCommandExecuted((command) => {
        if (command.type !== CommandType.MUTATION || !command.id.startsWith('sheet.mutation.')) return
        this.follow(command.id, command.params as Record<string, unknown> | undefined)
      }),
    )
  }

  get(unitId: string): FinanceState {
    return this.states.get(unitId) ?? emptyFinanceState()
  }

  allowList(unitId: string): number[] {
    return this.states.get(unitId)?.allow ?? [...DEFAULT_ALLOW_LIST]
  }

  /** Saved answer for a request, if this workbook has one. */
  market(unitId: string, key: string): SavedMarketEntry | undefined {
    return this.states.get(unitId)?.market[key]
  }

  /** Keeps an answer with the workbook. Not a mutation: arriving data is not a user edit. */
  putMarket(unitId: string, key: string, entry: SavedMarketEntry): void {
    const state = this.get(unitId)
    const market = { ...state.market }
    delete market[key]
    market[key] = entry
    const keys = Object.keys(market)
    for (const old of keys.slice(0, Math.max(0, keys.length - MAX_MARKET_ENTRIES))) delete market[old]
    this.states.set(unitId, { ...state, market })
    this.emit({ type: 'market', unitId })
  }

  subscribe(listener: (event: FinanceStoreEvent) => void): () => void {
    this.listeners.add(listener)
    return () => this.listeners.delete(listener)
  }

  private emit(event: FinanceStoreEvent): void {
    for (const listener of [...this.listeners]) listener(event)
  }

  /** Bookkeeping that follows from a sheet mutation (and its undo and redo), so it edits the state directly. */
  private follow(id: string, params: Record<string, unknown> | undefined): void {
    const unitId = params?.unitId as string | undefined
    const sheetId = params?.subUnitId as string | undefined
    const state = unitId ? this.states.get(unitId) : undefined
    if (!unitId || !sheetId || !state?.ignored.length) return
    const move = addressMapper(id, params)
    if (!move) return
    let changed = false
    const ignored = state.ignored.flatMap((entry) => {
      const [rule, sheet, cell] = entry.split('|')
      if (sheet !== sheetId) return [entry]
      const [row, column] = cell.split(',').map(Number)
      const moved = move(row, column)
      if (!moved || moved[0] !== row || moved[1] !== column) changed = true
      return moved ? [findingId(rule, sheet, moved[0], moved[1])] : []
    })
    if (!changed) return
    this.states.set(unitId, { ...state, ignored })
    this.emit({ type: 'ignored', unitId })
  }

  dispose(): void {
    this.disposables.forEach((d) => d.dispose())
    this.disposables.length = 0
    this.listeners.clear()
    this.states.clear()
  }
}
