/**
 * Where branch metadata lives while a workbook is open: the `SHEET_BRANCHES_PLUGIN`
 * resource, changed only through the mutations registered here. Each carries the workbook's
 * `unitId` (so a change marks the document unsaved, undo replays it and collaboration sends
 * it) and writes one keyed thing as a whole: one branch (`key` = branch id) or the line
 * state (`key` = 'line': which line is current and main's head version). Keyed `branches.`
 * in src/collab/ot/keyed.ts. Same pattern as src/notebook/store.ts.
 *
 * Also registers `branches.mutation.load-resource`, which replaces one plugin resource of
 * the workbook by unloading it and loading the given JSON through the resource's own hook:
 * how a merge writes merged resources (validation, charts, names…) as part of one undo step.
 */
import type { IDisposable, Injector } from '@univerjs/presets'
import { CommandType, ICommandService, IResourceManagerService, IUndoRedoService, UniverInstanceType } from '@univerjs/presets'
import { type Branch, BRANCHES_RESOURCE, type BranchesState, emptyBranches, isEmptyBranches, LIMITS, MAIN, readBranch, readBranches } from './model'

export const SET_BRANCH_MUTATION = 'branches.mutation.set-branch'
export const SET_LINE_MUTATION = 'branches.mutation.set-line'
export const LOAD_RESOURCE_MUTATION = 'branches.mutation.load-resource'

export interface SetBranchParams {
  unitId: string
  /** The branch id. */
  key: string
  /** The branch as a whole; null deletes it. */
  branch: Branch | null
}

export interface SetLineParams {
  unitId: string
  key: 'line'
  current: string
  mainHeadVersionId?: string | null
}

export interface LoadResourceParams {
  unitId: string
  /** Resource name (`SHEET_…_PLUGIN`). */
  key: string
  /** The resource's JSON; '' unloads it. */
  data: string
}

export interface Mutation {
  id: string
  params: object
}

export class BranchStore {
  private readonly states = new Map<string, BranchesState>()
  private readonly listeners = new Set<(unitId: string) => void>()
  private readonly disposables: IDisposable[] = []
  private readonly commands: ICommandService
  private readonly undoRedo: IUndoRedoService
  private readonly resources: IResourceManagerService

  constructor(injector: Injector) {
    this.commands = injector.get(ICommandService)
    this.undoRedo = injector.get(IUndoRedoService)
    this.resources = injector.get(IResourceManagerService)
    this.disposables.push(
      this.commands.registerCommand({
        id: SET_BRANCH_MUTATION,
        type: CommandType.MUTATION,
        handler: (_accessor, params?: SetBranchParams) => {
          if (!params?.unitId || typeof params.key !== 'string') return false
          const state = this.get(params.unitId)
          const branches = state.branches.filter((b) => b.id !== params.key)
          const at = state.branches.findIndex((b) => b.id === params.key)
          const next = params.branch ? readBranch({ ...params.branch, id: params.key }) : null
          if (next && branches.length < LIMITS.branches) branches.splice(at >= 0 ? at : branches.length, 0, next)
          const current = branches.some((b) => b.id === state.current) ? state.current : MAIN
          this.states.set(params.unitId, { ...state, current, branches })
          this.emit(params.unitId)
          return true
        },
      }),
      this.commands.registerCommand({
        id: SET_LINE_MUTATION,
        type: CommandType.MUTATION,
        handler: (_accessor, params?: SetLineParams) => {
          if (!params?.unitId || typeof params.current !== 'string') return false
          const state = this.get(params.unitId)
          const next: BranchesState = { ...state, current: params.current === MAIN || state.branches.some((b) => b.id === params.current) ? params.current : MAIN }
          if (params.mainHeadVersionId) next.mainHeadVersionId = params.mainHeadVersionId
          else delete next.mainHeadVersionId
          this.states.set(params.unitId, next)
          this.emit(params.unitId)
          return true
        },
      }),
      this.commands.registerCommand({
        id: LOAD_RESOURCE_MUTATION,
        type: CommandType.MUTATION,
        handler: (_accessor, params?: LoadResourceParams) => {
          if (!params?.unitId || typeof params.key !== 'string' || typeof params.data !== 'string') return false
          return this.loadResource(params.unitId, params.key, params.data)
        },
      }),
      this.resources.registerPluginResource<BranchesState>({
        pluginName: BRANCHES_RESOURCE,
        businesses: [UniverInstanceType.UNIVER_SHEET],
        toJson: (unitId) => {
          const state = this.states.get(unitId)
          return state && !isEmptyBranches(state) ? JSON.stringify(state) : ''
        },
        parseJson: (json) => {
          try {
            return readBranches(json ? JSON.parse(json) : null)
          } catch {
            return emptyBranches()
          }
        },
        onLoad: (unitId, value) => {
          this.states.set(unitId, readBranches(value))
          this.emit(unitId)
        },
        onUnLoad: (unitId) => {
          this.states.delete(unitId)
          this.emit(unitId)
        },
      }),
    )
  }

  get(unitId: string): BranchesState {
    return this.states.get(unitId) ?? emptyBranches()
  }

  /** The current JSON of one plugin resource of a workbook ('' when it has none). */
  resourceJson(unitId: string, name: string): string {
    const hook = this.resources.getAllResourceHooks().find((h) => h.pluginName === name)
    if (!hook) return ''
    try {
      return hook.toJson(unitId) ?? ''
    } catch {
      return ''
    }
  }

  /** Replaces one resource through its own hook (unload, then load). False when no plugin owns it. */
  private loadResource(unitId: string, name: string, data: string): boolean {
    const hook = this.resources.getAllResourceHooks().find((h) => h.pluginName === name)
    if (!hook || name === BRANCHES_RESOURCE) return false
    hook.onUnLoad(unitId)
    if (data) hook.onLoad(unitId, hook.parseJson(data))
    return true
  }

  /** Redo and undo mutations that write one branch (null deletes it). */
  branchMutations(unitId: string, branchId: string, branch: Branch | null): { redo: Mutation; undo: Mutation } {
    const before = this.get(unitId).branches.find((b) => b.id === branchId) ?? null
    return {
      redo: { id: SET_BRANCH_MUTATION, params: { unitId, key: branchId, branch } satisfies SetBranchParams },
      undo: { id: SET_BRANCH_MUTATION, params: { unitId, key: branchId, branch: before } satisfies SetBranchParams },
    }
  }

  lineMutations(unitId: string, current: string, mainHeadVersionId: string | null | undefined): { redo: Mutation; undo: Mutation } {
    const state = this.get(unitId)
    return {
      redo: { id: SET_LINE_MUTATION, params: { unitId, key: 'line', current, mainHeadVersionId: mainHeadVersionId ?? null } satisfies SetLineParams },
      undo: { id: SET_LINE_MUTATION, params: { unitId, key: 'line', current: state.current, mainHeadVersionId: state.mainHeadVersionId ?? null } satisfies SetLineParams },
    }
  }

  /** Runs mutations as one undo step (`undoable: false`: no undo entry). Returns the undo item, if any. */
  run(unitId: string, steps: Array<{ redo: Mutation; undo: Mutation }>, undoable = true): object | null {
    if (!steps.length) return null
    for (const step of steps) this.commands.syncExecuteCommand(step.redo.id, step.redo.params)
    if (!undoable) return null
    const item = { unitID: unitId, undoMutations: steps.map((s) => s.undo).reverse(), redoMutations: steps.map((s) => s.redo) }
    this.undoRedo.pushUndoRedo(item)
    return item
  }

  /** Writes one branch as one undo step. */
  setBranch(unitId: string, branchId: string, branch: Branch | null, undoable = true): object | null {
    return this.run(unitId, [this.branchMutations(unitId, branchId, branch)], undoable)
  }

  subscribe(listener: (unitId: string) => void): () => void {
    this.listeners.add(listener)
    return () => this.listeners.delete(listener)
  }

  private emit(unitId: string): void {
    for (const listener of [...this.listeners]) listener(unitId)
  }

  dispose(): void {
    this.disposables.forEach((d) => d.dispose())
    this.disposables.length = 0
    this.listeners.clear()
    this.states.clear()
  }
}
