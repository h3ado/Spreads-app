/**
 * The `SHEET_AUDIT_TRAIL_PLUGIN` resource while a workbook is open, changed only by
 * `audit-trail.mutation.set` (`{ unitId, key, value }`, one keyed thing per call; see model.ts).
 * The mutation carries the workbook's `unitId`, so a change marks the document unsaved and
 * collaboration sends it (keyed by `key`, src/collab/ot/keyed.ts). Audit records are not undo
 * steps: undoing an input edit marks its log entry undone instead (tracker.ts).
 */
import type { IDisposable, IExecutionOptions, Injector } from '@univerjs/presets'
import { CommandType, ICommandService, IResourceManagerService, UniverInstanceType } from '@univerjs/presets'
import { applyKeyed, AUDIT_MUTATION, AUDIT_TRAIL_RESOURCE, type AuditState, emptyAuditState, isEmptyAuditState, readAuditState } from './model'

export interface SetAuditParams {
  unitId: string
  key: string
  value: unknown
}

export type AuditStoreEvent = { type: 'changed'; unitId: string; key: string; remote: boolean } | { type: 'loaded' | 'unloaded'; unitId: string }

export class AuditTrailStore {
  private readonly states = new Map<string, AuditState>()
  private readonly listeners = new Set<(event: AuditStoreEvent) => void>()
  private readonly disposables: IDisposable[] = []
  private readonly commands: ICommandService

  constructor(injector: Injector) {
    this.commands = injector.get(ICommandService)
    this.disposables.push(
      this.commands.registerCommand({
        id: AUDIT_MUTATION,
        type: CommandType.MUTATION,
        handler: (_accessor, params?: SetAuditParams, options?: IExecutionOptions) => {
          if (!params?.unitId || typeof params.key !== 'string') return false
          this.states.set(params.unitId, applyKeyed(this.get(params.unitId), params.key, params.value))
          this.emit({ type: 'changed', unitId: params.unitId, key: params.key, remote: !!options?.fromCollab })
          return true
        },
      }),
      injector.get(IResourceManagerService).registerPluginResource<AuditState>({
        pluginName: AUDIT_TRAIL_RESOURCE,
        businesses: [UniverInstanceType.UNIVER_SHEET],
        toJson: (unitId) => {
          const state = this.states.get(unitId)
          return state && !isEmptyAuditState(state) ? JSON.stringify(state) : ''
        },
        parseJson: (json) => {
          try {
            return readAuditState(json ? JSON.parse(json) : null)
          } catch {
            // A damaged entry loses only the audit trail, never the workbook.
            return emptyAuditState()
          }
        },
        onLoad: (unitId, value) => {
          this.states.set(unitId, readAuditState(value))
          this.emit({ type: 'loaded', unitId })
        },
        onUnLoad: (unitId) => {
          this.states.delete(unitId)
          this.emit({ type: 'unloaded', unitId })
        },
      }),
    )
  }

  get(unitId: string): AuditState {
    return this.states.get(unitId) ?? emptyAuditState()
  }

  /** Writes one keyed value (not an undo step). */
  set(unitId: string, key: string, value: unknown): boolean {
    return this.commands.syncExecuteCommand(AUDIT_MUTATION, { unitId, key, value } satisfies SetAuditParams)
  }

  subscribe(listener: (event: AuditStoreEvent) => void): () => void {
    this.listeners.add(listener)
    return () => this.listeners.delete(listener)
  }

  private emit(event: AuditStoreEvent): void {
    for (const listener of [...this.listeners]) listener(event)
  }

  dispose(): void {
    this.disposables.forEach((d) => d.dispose())
    this.disposables.length = 0
    this.listeners.clear()
    this.states.clear()
  }
}
