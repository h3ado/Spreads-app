/**
 * Binds a Univer workbook to the sync client (src/collab/client.ts).
 *
 * Capture: Univer's command service calls `onMutationExecutedForCollab` for every
 * executed mutation, which is the hook its own (commercial) collaboration uses;
 * mutations on this workbook that are not `onlyLocal` (formula results and other
 * view state), not `fromCollab` (applied from the server) and not
 * `fromChangeset` (snapshot loads) are local changes. Mutations executed in the
 * same tick form one change. Before a mutation runs, `beforeCommandExecuted`
 * records facts the transforms need (normalize.ts).
 *
 * Apply: remote mutations run with `{ fromCollab: true }`. That keeps them off
 * the undo stack (only commands push undo entries), keeps them from being sent
 * back, and still lets the formula engine recalculate (it ignores `onlyLocal`
 * mutations, so that flag would leave formulas stale).
 */
import { sanitizeColorsDeep } from '../security/css-color'
import { sanitizeDrawingsDeep } from '../security/urls'
import type { IWorkbookData } from '@univerjs/presets'
import { CommandType, ICommandService, IResourceLoaderService, IUndoRedoService, IUniverInstanceService, UniverInstanceType, type Injector, type Workbook } from '@univerjs/presets'
import type { LogEntry, Replica } from './client'
import { beforeMutation, normalizeMutation, resolveStyles } from './normalize'
import { transform } from './ot/transform'
import { clone, MUT, type Mut, Untransformable } from './ot/types'
import { workbookHash } from './hash'

export interface ReplicaHost {
  /** Replaces the open workbook with `data`, giving it the unit id `unitId`. */
  load(data: IWorkbookData, unitId: string): void
  /** After a load has replayed the log: e.g. recalculate every formula once. */
  afterLoad?(): void
  /** Milliseconds before a load that replayed log entries is reloaded as one snapshot (0: never; tests). */
  refreshDelay?: number
}

export interface ReplicaOptions {
  onLocal(muts: Mut[]): void
  /** Mutations nobody else may make (view-only): return false to refuse before it runs. */
  notice?(text: string): void
}

interface UndoItem {
  unitID: string
  undoMutations: Mut[]
  redoMutations: Mut[]
}

export class UniverReplica implements Replica {
  private readonly commands: ICommandService
  private readonly instances: IUniverInstanceService
  private readonly disposables: Array<{ dispose(): void }> = []
  private applying = 0
  private batch: Mut[] = []
  private batchScheduled = false
  private readonly metas = new WeakMap<object, Mut['meta']>()
  /** Mutation ids seen that have no transform rule (for the docs and the console). */
  readonly untransformed = new Set<string>()
  paused = false
  private refreshTimer: ReturnType<typeof setTimeout> | undefined
  /** A reload as one snapshot is still to come after a load that replayed the log (tests wait on it). */
  refreshPending = false

  constructor(
    private readonly injector: Injector,
    readonly unitId: string,
    private readonly host: ReplicaHost,
    private readonly options: ReplicaOptions,
  ) {
    this.commands = injector.get(ICommandService)
    this.instances = injector.get(IUniverInstanceService)
    this.disposables.push(this.commands.beforeCommandExecuted((info, options) => {
      if (info.type !== CommandType.MUTATION || this.applying || options?.fromCollab || options?.fromChangeset) return
      const params = info.params as { unitId?: string } | undefined
      if (!params || params.unitId !== this.unitId) return
      const workbook = this.workbook()
      if (!workbook) return
      const meta = beforeMutation(workbook, { id: info.id, params })
      if (meta) this.metas.set(params, meta)
    }))
    this.disposables.push(this.commands.onMutationExecutedForCollab((info, options) => {
      if (this.applying || this.paused) return
      if (options?.fromCollab || options?.fromChangeset) return
      if (options?.onlyLocal && !options?.syncOnly) return
      const params = info.params as { unitId?: string } | undefined
      if (!params || params.unitId !== this.unitId) return
      const workbook = this.workbook()
      if (!workbook) return
      const mut = normalizeMutation(workbook, { id: info.id, params: params as Mut['params'] }, this.metas.get(params))
      this.batch.push(mut)
      if (!this.batchScheduled) {
        this.batchScheduled = true
        queueMicrotask(() => this.flushBatch())
      }
    }))
  }

  /** Sends the mutations captured so far as one change (normally on the next microtask). */
  flushBatch(): void {
    this.batchScheduled = false
    if (!this.batch.length) return
    const muts = this.batch
    this.batch = []
    this.options.onLocal(muts)
  }

  workbook(): Workbook | null {
    return this.instances.getUnit<Workbook>(this.unitId, UniverInstanceType.UNIVER_SHEET) ?? null
  }

  private run(muts: Mut[], options: { fromCollab?: boolean }, strict: boolean): Mut[] {
    const applied: Mut[] = []
    this.applying++
    try {
      for (const mut of muts) {
        // Univer's command refuses to remove the last sheet, its mutation does not; every replica skips it alike.
        if (mut.id === MUT.removeSheet && (this.workbook()?.getSheets().length ?? 0) <= 1) {
          if (strict) throw new Error('the last sheet cannot be removed')
          continue
        }
        try {
          // `fromChangeset` keeps the formula engine from rewriting cells it already handled (ot/cells.ts).
          // A collaborator's colours reach the page's HTML and CSS (print preview, linked pictures): plain colours only.
          // Pictures that point at other sites are not loaded either (src/security/urls.ts).
          const params = options.fromCollab ? sanitizeDrawingsDeep(sanitizeColorsDeep(clone(mut.params))) : clone(mut.params)
          const ok = this.commands.syncExecuteCommand(mut.id, params, mut.meta?.quiet ? { ...options, fromChangeset: true } : options)
          if (ok === false) console.warn(`[collab] ${mut.id} did not apply`)
          else applied.push(mut)
        } catch (error) {
          if (strict) throw error
          console.warn(`[collab] ${mut.id} failed:`, error)
        }
      }
    } finally {
      this.applying--
    }
    return applied
  }

  apply(muts: Mut[]): void {
    this.run(muts, { fromCollab: true }, true)
  }

  load(workbook: Record<string, unknown>, entries: LogEntry[]): void {
    this.applying++
    try {
      this.batch = []
      this.host.load({ ...(clone(workbook) as unknown as IWorkbookData), id: this.unitId }, this.unitId)
      for (const entry of entries) this.run(entry.muts, { fromCollab: true }, false)
    } finally {
      this.applying--
    }
    this.host.afterLoad?.()
    // Mutations run straight after a workbook is created can reach the formula worker before it
    // has its copy of the workbook and be applied there twice (formulas then calculate on the
    // wrong cells). Once things settle, the result is loaded again as one snapshot, which the
    // worker copies whole. Saving first keeps anything applied in between.
    if (entries.length && this.host.refreshDelay !== 0) {
      clearTimeout(this.refreshTimer)
      this.refreshPending = true
      this.refreshTimer = setTimeout(() => {
        this.refreshPending = false
        const workbook = this.workbook()
        if (!workbook || this.applying) return
        this.flushBatch()
        this.applying++
        try {
          this.host.load({ ...(clone(this.saved(workbook)) as IWorkbookData), id: this.unitId }, this.unitId)
        } finally {
          this.applying--
        }
        this.host.afterLoad?.()
      }, this.host.refreshDelay ?? 300)
    }
  }

  replay(muts: Mut[]): Mut[] {
    return this.run(muts, {}, false)
  }

  snapshot(): Record<string, unknown> {
    const workbook = this.workbook()
    if (!workbook) throw new Error('No workbook.')
    return clone(this.saved(workbook)) as unknown as Record<string, unknown>
  }

  /**
   * The workbook as it is now, feature resources included. The model's own `save()` returns the
   * snapshot it was created from for `resources` (defined names, timelines, scenarios, the audit
   * trail… as they were when the workbook was loaded), so a reload or a server compaction built
   * from it silently dropped every resource change since. The resource loader asks each
   * resource for its current state, as the facade's `save()` and saving a file do.
   */
  private saved(workbook: Workbook): IWorkbookData {
    try {
      const saved = this.injector.get(IResourceLoaderService).saveUnit<IWorkbookData>(this.unitId)
      if (saved) return saved as IWorkbookData
    } catch {
      // No loader (a bare test engine): the model's snapshot.
    }
    return workbook.save()
  }

  hash(): string {
    const workbook = this.workbook()
    return workbook ? workbookHash(workbook) : ''
  }

  /**
   * Carries the undo history past remote mutations just applied, so undo only
   * reverts this user's own changes: each undo step is transformed with the remote
   * change winning conflicts (an undo never overwrites what someone else wrote
   * since). A step that cannot be transformed is removed with everything older
   * than it. The redo history is cleared.
   */
  transformHistory(remote: Mut[]): void {
    const service = this.injector.get(IUndoRedoService) as unknown as { _undoStacks?: Map<string, UndoItem[]>; _redoStacks?: Map<string, UndoItem[]>; _updateStatus?: () => void }
    const undo = service._undoStacks?.get(this.unitId)
    const redo = service._redoStacks?.get(this.unitId)
    if (redo?.length) redo.length = 0
    if (!undo?.length) return
    const workbook = this.workbook()
    let carried = remote
    for (let i = undo.length - 1; i >= 0; i--) {
      const item = undo[i]
      try {
        const steps = workbook ? item.undoMutations.map((m) => resolveStyles(workbook, m)) : item.undoMutations
        const [remoteAfter, undoAfter] = transform(carried, steps)
        const [, redoAfter] = transform(carried, workbook ? item.redoMutations.map((m) => resolveStyles(workbook, m)) : item.redoMutations)
        item.undoMutations = undoAfter
        item.redoMutations = redoAfter
        carried = remoteAfter
      } catch (error) {
        if (!(error instanceof Untransformable)) console.warn('[collab] undo history:', error)
        undo.splice(0, i + 1)
        this.options.notice?.(`Some of your undo history was cleared: a change by someone else could not be reconciled with it.`)
        break
      }
    }
    service._updateStatus?.()
  }

  dispose(): void {
    clearTimeout(this.refreshTimer)
    this.disposables.forEach((d) => d.dispose())
    this.disposables.length = 0
  }
}
