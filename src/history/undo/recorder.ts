/**
 * Undo history recorder (eager, small). Univer's undo entries hold only mutations, so this
 * notes, for every new entry, WHEN it was added and WHICH commands were running at the time
 * (outermost first) and the undo group it belongs to. The labels themselves are worked out
 * later, in the lazy panel chunk (model.ts).
 *
 * Univer 1.6.3 internals used (re-check before upgrading Univer):
 * - `LocalUndoRedoService._undoStacks` / `_redoStacks` (protected `Map<unitId, IUndoRedoItem[]>`,
 *   last element = top) — the only way to list the stacks; the public API gives counts and the
 *   top entry only. src/collab/replica.ts already edits these same arrays.
 * - `LocalUndoRedoService._itemGroups` (private `WeakMap<item, groupId>`) and `_activeGroups`
 *   (private `Map<unitId, {id}>`) — the group id passed to `beginUndoRedoGroup`
 *   (`plugin:<name>#n`, `ai-proposal-n`, `script-run-n`, …).
 * - `CommandService._commandExecutionStack` (private array of `{id, type, params}`) — the
 *   commands executing when an entry is pushed.
 * The public `undoRedoStatus$` is emitted synchronously at the end of every push/pop/clear,
 * which is when new entries are picked up (still inside the command that made them).
 */
import type { IDisposable, Injector, IUndoRedoItem } from '@univerjs/presets'
import { ICommandService, IUndoRedoService } from '@univerjs/presets'

export interface EntryMeta {
  /** ms since epoch when the entry was first seen. */
  time: number
  /** COMMAND ids executing when it was pushed, outermost first. */
  commands: string[]
  /** Undo group id (`beginUndoRedoGroup`), when it was pushed inside one. */
  group?: string
  /** A label given by the feature that made it (e.g. an AI task step). */
  name?: string
}

interface UndoInternals {
  _undoStacks?: Map<string, IUndoRedoItem[]>
  _redoStacks?: Map<string, IUndoRedoItem[]>
  _itemGroups?: WeakMap<object, string>
  _activeGroups?: Map<string, { id: string }>
}

interface CommandInternals {
  _commandExecutionStack?: Array<{ id: string; type: number }>
}

const metas = new WeakMap<object, EntryMeta>()
const names = new WeakMap<object, string>()

/** Gives an undo entry a readable name (called by features right after they push it). */
export function nameUndoEntry(item: object | null | undefined | void, name: string): void {
  if (!item) return
  names.set(item, name)
  const meta = metas.get(item)
  if (meta) meta.name = name
}

export function metaOf(item: object): EntryMeta | undefined {
  const meta = metas.get(item)
  const name = names.get(item)
  return meta && name && meta.name !== name ? { ...meta, name } : meta
}

const SKIP = new Set(['univer.command.undo', 'univer.command.redo'])

export class UndoRecorder implements IDisposable {
  private readonly service: IUndoRedoService & UndoInternals
  private readonly commands: ICommandService & CommandInternals
  private readonly listeners = new Set<() => void>()
  private readonly subscription: { unsubscribe(): void }
  /** Bumped on every change of any stack (for useSyncExternalStore). */
  version = 0

  constructor(injector: Injector, private readonly now: () => number = Date.now) {
    this.service = injector.get(IUndoRedoService) as IUndoRedoService & UndoInternals
    this.commands = injector.get(ICommandService) as ICommandService & CommandInternals
    this.subscription = this.service.undoRedoStatus$.subscribe(() => {
      this.scan()
      this.version++
      for (const listener of [...this.listeners]) listener()
    })
  }

  /** True when the stacks can be listed (the internals above exist). */
  get readable(): boolean {
    return this.service._undoStacks instanceof Map && this.service._redoStacks instanceof Map
  }

  /** Copies of a unit's stacks, oldest first (the top is the last element). */
  stacks(unitId: string): { undo: IUndoRedoItem[]; redo: IUndoRedoItem[] } {
    return {
      undo: [...(this.service._undoStacks?.get(unitId) ?? [])],
      redo: [...(this.service._redoStacks?.get(unitId) ?? [])],
    }
  }

  /** The entry the Undo command would undo now (it follows the focused unit or cell editor). */
  topUndo(): IUndoRedoItem | null {
    return this.service.pitchTopUndoElement() ?? null
  }

  topRedo(): IUndoRedoItem | null {
    return this.service.pitchTopRedoElement() ?? null
  }

  subscribe = (listener: () => void): (() => void) => {
    this.listeners.add(listener)
    return () => this.listeners.delete(listener)
  }

  getVersion = (): number => this.version

  /** Records new entries at the top of each undo stack (stops at the first one already seen). */
  private scan(): void {
    const stacks = this.service._undoStacks
    if (!(stacks instanceof Map)) return
    for (const [unitId, stack] of stacks) {
      for (let i = stack.length - 1; i >= 0; i--) {
        const item = stack[i]
        if (metas.has(item)) break
        const group = this.service._itemGroups?.get(item) ?? this.service._activeGroups?.get(unitId)?.id
        const running = (this.commands._commandExecutionStack ?? []).filter((c) => c.type === 0 && !SKIP.has(c.id)).map((c) => c.id)
        const meta: EntryMeta = { time: this.now(), commands: [...new Set(running)] }
        if (group) meta.group = group
        const name = names.get(item)
        if (name) meta.name = name
        metas.set(item, meta)
      }
    }
  }

  dispose(): void {
    this.subscription.unsubscribe()
    this.listeners.clear()
  }
}
