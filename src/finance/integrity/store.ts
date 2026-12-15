/**
 * The integrity checks' settings saved with a workbook (`SHEET_INTEGRITY_PLUGIN`): each
 * rule on/off and its severity, and the finding ids the user ignored. Changed only by
 * `finance.mutation.set-integrity-settings` (carries the `unitId`, counts as an unsaved
 * edit, keyed with the other `finance.` mutations in collaboration). Ignored cells follow
 * inserted, deleted and moved rows and columns.
 *
 * Eager (the resource hook must be in place before a workbook loads); no UI here.
 */
import type { IDisposable, Injector } from '@univerjs/presets'
import { CommandType, ICommandService, IResourceManagerService, UniverInstanceType } from '@univerjs/presets'
import { addressMapper } from '../../audit/store'
import {
  emptyIntegritySettings, INTEGRITY_RULES, INTEGRITY_SEVERITIES, integrityFindingId, type IntegrityRuleId, type IntegrityRuleSetting, type IntegritySettings,
} from './types'

/** Name of the resource inside a saved workbook. Stored in files: never rename. */
export const INTEGRITY_RESOURCE = 'SHEET_INTEGRITY_PLUGIN'
export const SET_INTEGRITY_SETTINGS_MUTATION = 'finance.mutation.set-integrity-settings'

const MAX_IGNORED = 5_000
const ID = /^[a-z-]+\|[^|]+\|\d+,\d+$/

/** Reads saved settings defensively: a file is input. */
export function readIntegritySettings(raw: unknown): IntegritySettings {
  const settings = emptyIntegritySettings()
  if (!raw || typeof raw !== 'object') return settings
  const source = raw as { rules?: unknown; ignored?: unknown }
  if (source.rules && typeof source.rules === 'object') {
    for (const rule of INTEGRITY_RULES) {
      const value = (source.rules as Record<string, unknown>)[rule] as Partial<IntegrityRuleSetting> | undefined
      if (!value || typeof value !== 'object') continue
      const severity = INTEGRITY_SEVERITIES.includes(value.severity as never) ? value.severity! : null
      if (typeof value.enabled !== 'boolean' || !severity) continue
      settings.rules[rule] = { enabled: value.enabled, severity }
    }
  }
  if (Array.isArray(source.ignored)) settings.ignored = [...new Set(source.ignored.filter((id): id is string => typeof id === 'string' && ID.test(id) && INTEGRITY_RULES.includes(id.split('|')[0] as IntegrityRuleId)))].slice(0, MAX_IGNORED)
  return settings
}

const isEmpty = (settings: IntegritySettings) => !Object.keys(settings.rules).length && !settings.ignored.length

export interface SetIntegritySettingsParams {
  unitId: string
  settings: IntegritySettings
}

export type IntegrityStoreEvent = { type: 'changed' | 'loaded' | 'unloaded'; unitId: string }

export class IntegrityStore {
  private readonly states = new Map<string, IntegritySettings>()
  private readonly listeners = new Set<(event: IntegrityStoreEvent) => void>()
  private readonly disposables: IDisposable[] = []
  private readonly commands: ICommandService

  constructor(injector: Injector) {
    this.commands = injector.get(ICommandService)
    this.disposables.push(
      this.commands.registerCommand({
        id: SET_INTEGRITY_SETTINGS_MUTATION,
        type: CommandType.MUTATION,
        handler: (_accessor, params?: SetIntegritySettingsParams) => {
          if (!params?.unitId) return false
          this.states.set(params.unitId, readIntegritySettings(params.settings))
          this.emit({ type: 'changed', unitId: params.unitId })
          return true
        },
      }),
      injector.get(IResourceManagerService).registerPluginResource<IntegritySettings>({
        pluginName: INTEGRITY_RESOURCE,
        businesses: [UniverInstanceType.UNIVER_SHEET],
        toJson: (unitId) => {
          const state = this.states.get(unitId)
          return state && !isEmpty(state) ? JSON.stringify(state) : ''
        },
        parseJson: (json) => {
          try {
            return readIntegritySettings(json ? JSON.parse(json) : null)
          } catch {
            return emptyIntegritySettings()
          }
        },
        onLoad: (unitId, state) => {
          this.states.set(unitId, readIntegritySettings(state))
          this.emit({ type: 'loaded', unitId })
        },
        onUnLoad: (unitId) => {
          this.states.delete(unitId)
          this.emit({ type: 'unloaded', unitId })
        },
      }),
      this.commands.onCommandExecuted((command) => {
        if (command.type !== CommandType.MUTATION || !command.id.startsWith('sheet.mutation.')) return
        this.follow(command.id, command.params as Record<string, unknown> | undefined)
      }),
    )
  }

  get(unitId: string): IntegritySettings {
    return this.states.get(unitId) ?? emptyIntegritySettings()
  }

  /** Saves new settings with the workbook (an edit: marks it unsaved, reaches collaborators). */
  set(unitId: string, settings: IntegritySettings): void {
    this.commands.syncExecuteCommand(SET_INTEGRITY_SETTINGS_MUTATION, { unitId, settings } satisfies SetIntegritySettingsParams)
  }

  setRule(unitId: string, rule: IntegrityRuleId, change: Partial<IntegrityRuleSetting>, defaults: IntegrityRuleSetting): void {
    const current = this.get(unitId)
    this.set(unitId, { ...current, rules: { ...current.rules, [rule]: { ...defaults, ...current.rules[rule], ...change } } })
  }

  setIgnored(unitId: string, ids: string[], ignore: boolean): void {
    const current = this.get(unitId)
    const next = new Set(current.ignored)
    for (const id of ids) {
      if (ignore) next.add(id)
      else next.delete(id)
    }
    this.set(unitId, { ...current, ignored: [...next] })
  }

  subscribe(listener: (event: IntegrityStoreEvent) => void): () => void {
    this.listeners.add(listener)
    return () => this.listeners.delete(listener)
  }

  private emit(event: IntegrityStoreEvent): void {
    for (const listener of [...this.listeners]) listener(event)
  }

  /** Ignore marks are cell addresses: they follow structure changes (and their undo and redo). */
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
      return moved ? [integrityFindingId(rule, sheet, moved[0], moved[1])] : []
    })
    if (!changed) return
    this.states.set(unitId, { ...state, ignored })
    this.emit({ type: 'changed', unitId })
  }

  dispose(): void {
    this.disposables.forEach((d) => d.dispose())
    this.disposables.length = 0
    this.listeners.clear()
    this.states.clear()
  }
}
