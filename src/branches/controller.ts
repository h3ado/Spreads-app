/**
 * Branch operations on the open workbook, and the state of the Branches dialogs. Part of the
 * lazy chunk (runtime.tsx); src/branches/index.ts creates it on first use.
 *
 * - New branch: the current state is saved as a pinned version (the branch's base; also the
 *   latest state of the line left behind) and the branch becomes current. The grid does not
 *   change.
 * - Switch: the current line's state is saved as a pinned version (its new head), the other
 *   line's head is loaded through the shell's `replaceContents` (same document, same
 *   provenance: a workbook from a file stays untrusted; colours and pictures are cleaned
 *   again), with the up-to-date metadata written into it. Nothing is lost, so there is no
 *   "discard changes?" question; the document is marked unsaved (its current line changed).
 * - Merge another line into the current one (merge.ts), resolve conflicts, preview with
 *   Compare Workbooks, apply as one undo step (apply.ts) named "Merge <source> into <target>",
 *   then a version "Merged <source>"; the branch is marked merged (its base moves to the
 *   merged head) or deleted.
 * - Shared (collaboration) workbooks: all of this is refused with an explanation, since
 *   switching or merging would replace everyone's grid at once.
 */
import type { FUniver, Injector, IWorkbookData } from '@univerjs/presets'
import { appActions } from '../app/documents'
import { compareSources } from '../compare'
import type { CompareSource } from '../compare/sources'
import { lastBranchEmbed } from '../io/branch-embed'
import { sanitizeWorkbookStyles } from '../security/css-color'
import { sanitizeDrawingSources } from '../security/urls'
import type { Snapshot } from '../workbook/diff'
import { docKeyOf } from '../workbook/versions/feature'
import { nameUndoEntry } from '../history/undo/recorder'
import { applyMergedWorkbook } from './apply'
import { type MergeResult, type MergeWorkbook, mergeWorkbooks, type Resolution, resolveAll } from './merge'
import { type Branch, branchById, branchNameProblem, type BranchesState, cleanBranchName, headOf, lineName, MAIN, newBranchId, referencedVersions, withBranches } from './model'
import type { BranchStore, Mutation } from './store'
import type { BranchVersions } from './versions'

export type DialogState =
  | null
  | { kind: 'manage' }
  | { kind: 'new' }
  | { kind: 'rename'; id: string }
  | { kind: 'delete'; id: string }
  | { kind: 'merge' }

export interface MergeSession {
  source: string
  target: string
  sourceName: string
  targetName: string
  base: MergeWorkbook
  ours: MergeWorkbook
  theirs: MergeWorkbook
  resolutions: Record<string, Resolution>
  result: MergeResult
  /** Keep the branch after merging (marked merged) or delete it. */
  keep: boolean
  /** The source head version (the branch's new base after the merge). */
  theirsVersionId: string
}

export interface UiState {
  dialog: DialogState
  busy: boolean
  message: { kind: 'info' | 'error'; text: string } | null
  merge: MergeSession | null
}

export const SHARED_MESSAGE = 'Branches are turned off in a shared workbook: switching or merging would replace the grid for everyone at once. Open a copy of the workbook (Version History › Open as copy) to work with branches.'

export class BranchesController {
  state: UiState = { dialog: null, busy: false, message: null, merge: null }
  private version = 0
  private readonly listeners = new Set<() => void>()

  constructor(private readonly api: FUniver, private readonly injector: Injector, readonly store: BranchStore, private readonly versions: BranchVersions) {}

  subscribe = (listener: () => void) => {
    this.listeners.add(listener)
    return () => this.listeners.delete(listener)
  }

  getVersion = () => this.version

  set(patch: Partial<UiState>): void {
    this.state = { ...this.state, ...patch }
    this.version++
    for (const listener of [...this.listeners]) listener()
  }

  /** Re-render (the metadata changed). */
  refresh(): void {
    this.version++
    for (const listener of [...this.listeners]) listener()
  }

  unitId(): string {
    return this.api.getActiveWorkbook()?.getId() ?? ''
  }

  branches(): BranchesState {
    return this.store.get(this.unitId())
  }

  private docName(): string {
    return appActions()?.info().name ?? this.api.getActiveWorkbook()?.getWorkbook().name ?? 'Untitled'
  }

  private docKey(): string {
    return docKeyOf(this.docName())
  }

  shared(): boolean {
    return !!appActions()?.info().shared
  }

  /** "Branch history kept on this computer" when the last save could not embed it. */
  keptLocally(): boolean {
    const last = lastBranchEmbed()
    return !!last && !last.embedded
  }

  open(dialog: DialogState, message: UiState['message'] = null): void {
    this.set({ dialog, message })
  }

  close(): void {
    this.set({ dialog: null, message: null, merge: this.state.dialog?.kind === 'merge' ? null : this.state.merge })
  }

  private fail(text: string, dialog: DialogState = this.state.dialog ?? { kind: 'manage' }): false {
    this.set({ busy: false, dialog, message: { kind: 'error', text } })
    return false
  }

  private snapshotJson(): string | null {
    const workbook = this.api.getActiveWorkbook()
    return workbook ? JSON.stringify(workbook.save()) : null
  }

  private async withBusy<T>(work: () => Promise<T>): Promise<T> {
    this.set({ busy: true, message: null })
    try {
      return await work()
    } finally {
      if (this.state.busy) this.set({ busy: false })
    }
  }

  private async repin(): Promise<void> {
    await this.versions.repin(this.docKey(), referencedVersions(this.branches())).catch(() => 0)
  }

  /** Creates a branch from the current state and makes it current. Returns its id. */
  async create(name: string): Promise<string | null> {
    if (this.shared()) return this.fail(SHARED_MESSAGE) || null
    const unitId = this.unitId()
    const state = this.branches()
    const problem = branchNameProblem(name, state)
    if (problem) return this.fail(problem, { kind: 'new' }) || null
    return this.withBusy(async () => {
      const data = this.snapshotJson()
      if (!data) return this.fail('No workbook is open.') || null
      let saved
      try {
        saved = await this.versions.save({ docKey: this.docKey(), name: this.docName(), line: state.current, lineName: lineName(state, state.current), data, label: `Before branch "${cleanBranchName(name)}"` })
      } catch (error) {
        return this.fail(`The branch could not be created: ${error instanceof Error ? error.message : String(error)}`, { kind: 'new' }) || null
      }
      const id = newBranchId()
      const branch: Branch = { id, name: cleanBranchName(name), baseVersionId: saved.record.id, baseSha256: saved.sha256, parent: state.current, createdAt: Date.now() }
      const steps: Array<{ redo: Mutation; undo: Mutation }> = [this.store.branchMutations(unitId, id, branch)]
      // The line left behind: its latest state is the base.
      const left = state.current === MAIN ? null : branchById(state, state.current)
      if (left) steps.push(this.store.branchMutations(unitId, left.id, { ...left, headVersionId: saved.record.id }))
      steps.push(this.store.lineMutations(unitId, id, state.current === MAIN ? saved.record.id : state.mainHeadVersionId))
      // A save point, like a version: not an undo step.
      this.store.run(unitId, steps, false)
      this.set({ dialog: { kind: 'manage' }, message: { kind: 'info', text: `Created branch "${branch.name}" from ${lineName(state, state.current)}. You are now on it.` } })
      return id
    })
  }

  /** Switches the grid to another line (`main` or a branch id). */
  async switchTo(line: string): Promise<boolean> {
    if (this.shared()) return this.fail(SHARED_MESSAGE)
    const state = this.branches()
    if (line === state.current) return true
    if (line !== MAIN && !branchById(state, line)) return this.fail('That branch no longer exists.')
    return this.withBusy(async () => {
      const unitId = this.unitId()
      const headId = headOf(state, line)
      const target = line === MAIN ? null : branchById(state, line)
      const headIsBase = !!target && headId === target.baseVersionId
      const data = headId ? await this.versions.load(headId, this.docKey(), headIsBase ? 'any' : line, headIsBase ? target!.baseSha256 : '') : null
      if (!data) return this.fail(`The latest version of ${lineName(state, line)} is not on this computer (branch history is kept in this browser's Version History, or in the .sheet file when it is under 20 MB).`)
      const current = this.snapshotJson()
      if (!current) return this.fail('No workbook is open.')
      let saved
      try {
        saved = await this.versions.save({ docKey: this.docKey(), name: this.docName(), line: state.current, lineName: lineName(state, state.current), data: current, label: `Before switching to ${lineName(state, line)}` })
      } catch (error) {
        return this.fail(`Could not keep the current state: ${error instanceof Error ? error.message : String(error)}`)
      }
      // The metadata as it will be: the line left behind points at the saved state.
      const next: BranchesState = structuredClone(state)
      next.current = line
      if (state.current === MAIN) next.mainHeadVersionId = saved.record.id
      else {
        const left = next.branches.find((b) => b.id === state.current)
        if (left) left.headVersionId = saved.record.id
      }
      if (line === MAIN) delete next.mainHeadVersionId
      let snapshot: Partial<IWorkbookData>
      try {
        snapshot = JSON.parse(data) as Partial<IWorkbookData>
      } catch {
        return this.fail('The stored version could not be read.')
      }
      // Stored data, maybe from a file: plain colours and safe picture sources only.
      sanitizeWorkbookStyles(snapshot)
      sanitizeDrawingSources(snapshot)
      const actions = appActions()
      if (!actions?.replaceContents(withBranches(snapshot as { resources?: Array<{ id?: string; name: string; data: string }> }, next) as Partial<IWorkbookData>)) return this.fail('The workbook could not be switched.')
      void unitId
      await this.repin()
      this.set({ dialog: this.state.dialog ?? { kind: 'manage' }, message: { kind: 'info', text: `Switched to ${lineName(next, line)}. Your work on ${lineName(state, state.current)} is kept as its latest version.` } })
      return true
    })
  }

  rename(id: string, name: string): boolean {
    const unitId = this.unitId()
    const state = this.branches()
    const branch = branchById(state, id)
    if (!branch) return this.fail('That branch no longer exists.')
    const problem = branchNameProblem(name, state, id)
    if (problem) return this.fail(problem, { kind: 'rename', id })
    const item = this.store.setBranch(unitId, id, { ...branch, name: cleanBranchName(name) })
    nameUndoEntry(item, `Rename branch ${branch.name}`)
    this.set({ dialog: { kind: 'manage' }, message: { kind: 'info', text: `Renamed "${branch.name}" to "${cleanBranchName(name)}".` } })
    return true
  }

  async remove(id: string): Promise<boolean> {
    if (this.shared()) return this.fail(SHARED_MESSAGE)
    const state = this.branches()
    const branch = branchById(state, id)
    if (!branch) return this.fail('That branch no longer exists.')
    if (state.current === id) return this.fail('Switch to another branch before deleting this one.', { kind: 'manage' })
    this.store.setBranch(this.unitId(), id, null, false)
    await this.repin()
    this.set({ dialog: { kind: 'manage' }, message: { kind: 'info', text: `Deleted branch "${branch.name}". Its versions stay in Version History until they are thinned out.` } })
    return true
  }

  private async lineSnapshot(line: string): Promise<{ data: MergeWorkbook; versionId: string } | null> {
    const state = this.branches()
    const headId = headOf(state, line)
    if (!headId) return null
    const branch = line === MAIN ? null : branchById(state, line)
    const isBase = !!branch && headId === branch.baseVersionId
    const json = await this.versions.load(headId, this.docKey(), isBase ? 'any' : line, isBase ? branch!.baseSha256 : '')
    if (!json) return null
    const data = JSON.parse(json) as MergeWorkbook
    sanitizeWorkbookStyles(data as Partial<IWorkbookData>)
    sanitizeDrawingSources(data as Partial<IWorkbookData>)
    return { data, versionId: headId }
  }

  /** Compare Workbooks with another line's latest state (before) and the open workbook (after). */
  async compareWith(line: string): Promise<boolean> {
    const state = this.branches()
    if (line === state.current) return this.fail('That is the line you are on: choose another one to compare with.')
    const other = await this.lineSnapshot(line)
    if (!other) return this.fail(`The latest version of ${lineName(state, line)} is not on this computer.`)
    const workbook = this.api.getActiveWorkbook()
    if (!workbook) return false
    const before: CompareSource = { label: `${lineName(state, line)} (latest version)`, kind: 'snapshot', snapshot: other.data as Snapshot }
    const after: CompareSource = { label: `${lineName(state, state.current)} (open)`, kind: 'open', snapshot: workbook.save() as unknown as Snapshot }
    this.set({ dialog: null, message: null })
    return compareSources(before, after)
  }

  /** Starts merging `source` into the current line (opens the merge dialog). */
  async startMerge(source: string): Promise<boolean> {
    if (this.shared()) return this.fail(SHARED_MESSAGE)
    const state = this.branches()
    const target = state.current
    if (source === target) return this.fail('Choose a branch other than the one you are on.')
    return this.withBusy(async () => {
      const theirs = await this.lineSnapshot(source)
      if (!theirs) return this.fail(`The latest version of ${lineName(state, source)} is not on this computer.`)
      // The common version: the source branch's base, or (merging main into a branch) the target's.
      const holder = source !== MAIN ? branchById(state, source) : branchById(state, target)
      if (!holder) return this.fail('The branch to merge no longer exists.')
      const baseJson = await this.versions.load(holder.baseVersionId, this.docKey(), 'any', holder.baseSha256)
      if (!baseJson) return this.fail(`The version "${holder.name}" was created from is not on this computer, so the merge cannot tell what changed on each side.`)
      const base = JSON.parse(baseJson) as MergeWorkbook
      sanitizeWorkbookStyles(base as Partial<IWorkbookData>)
      sanitizeDrawingSources(base as Partial<IWorkbookData>)
      const ours = this.api.getActiveWorkbook()?.save() as unknown as MergeWorkbook | undefined
      if (!ours) return this.fail('No workbook is open.')
      const sourceName = lineName(state, source)
      const result = mergeWorkbooks(base, ours, theirs.data, { theirsLabel: sourceName })
      this.set({
        dialog: { kind: 'merge' },
        merge: { source, target, sourceName, targetName: lineName(state, target), base, ours, theirs: theirs.data, resolutions: {}, result, keep: true, theirsVersionId: theirs.versionId },
      })
      return true
    })
  }

  /** "Merge into main…" from a branch: switch to main first, then merge the branch. */
  async mergeIntoMain(): Promise<boolean> {
    const state = this.branches()
    if (state.current === MAIN) return this.fail('You are on main: choose a branch to merge into it.', { kind: 'manage' })
    const source = state.current
    if (!(await this.switchTo(MAIN))) return false
    return this.startMerge(source)
  }

  resolve(id: string, resolution: Resolution | null): void {
    const merge = this.state.merge
    if (!merge) return
    const resolutions = { ...merge.resolutions }
    if (resolution) resolutions[id] = resolution
    else delete resolutions[id]
    this.recompute({ ...merge, resolutions })
  }

  resolveAll(pick: 'ours' | 'theirs'): void {
    const merge = this.state.merge
    if (!merge) return
    this.recompute({ ...merge, resolutions: resolveAll(merge.result.conflicts, pick) })
  }

  setKeep(keep: boolean): void {
    if (this.state.merge) this.set({ merge: { ...this.state.merge, keep } })
  }

  private recompute(merge: MergeSession): void {
    const result = mergeWorkbooks(merge.base, merge.ours, merge.theirs, { resolutions: merge.resolutions, theirsLabel: merge.sourceName })
    this.set({ merge: { ...merge, result } })
  }

  /** Compare Workbooks on the open workbook (before) and the merge result (after). */
  async preview(): Promise<boolean> {
    const merge = this.state.merge
    if (!merge) return false
    const before: CompareSource = { label: `${merge.targetName} (open)`, kind: 'open', snapshot: merge.ours as Snapshot }
    const after: CompareSource = { label: `${merge.targetName} after merging ${merge.sourceName}`, kind: 'snapshot', snapshot: merge.result.merged as Snapshot }
    return compareSources(before, after)
  }

  /** Writes the merge into the open workbook (one undo step), records a version, marks the branch. */
  async apply(): Promise<boolean> {
    const merge = this.state.merge
    if (!merge) return false
    if (this.shared()) return this.fail(SHARED_MESSAGE, { kind: 'merge' })
    if (merge.result.unresolved) return this.fail(`Resolve the ${merge.result.unresolved} remaining conflict${merge.result.unresolved === 1 ? '' : 's'} first.`, { kind: 'merge' })
    const unitId = this.unitId()
    const state = this.branches()
    if (state.current !== merge.target) return this.fail('The current branch changed since the merge started; start it again.', { kind: 'merge' })
    return this.withBusy(async () => {
      const extra: Array<{ redo: Mutation; undo: Mutation }> = []
      const branch = merge.source !== MAIN ? branchById(state, merge.source) : null
      if (branch) {
        extra.push(this.store.branchMutations(unitId, branch.id, merge.keep ? { ...branch, mergedAt: Date.now(), mergedInto: merge.target, baseVersionId: merge.theirsVersionId, baseSha256: '', headVersionId: merge.theirsVersionId } : null))
      } else {
        // Main merged into a branch: the branch now contains main up to its latest version.
        const target = branchById(state, merge.target)
        if (target) extra.push(this.store.branchMutations(unitId, target.id, { ...target, baseVersionId: merge.theirsVersionId, baseSha256: '' }))
      }
      const label = `Merge ${merge.sourceName} into ${merge.targetName}`
      const applied = applyMergedWorkbook(this.injector, unitId, merge.result.merged, label, extra)
      if (!applied.ok) return this.fail(`The merge could not be applied: ${applied.error ?? 'unknown error'}. Nothing was changed.`, { kind: 'merge' })
      const data = this.snapshotJson()
      const after = this.branches()
      if (data) await this.versions.save({ docKey: this.docKey(), name: this.docName(), line: after.current, lineName: lineName(after, after.current), data, label: `Merged ${merge.sourceName}`, pinned: false }).catch(() => undefined)
      await this.repin()
      const skipped = applied.skipped.length ? ` Not applied: ${applied.skipped.join('; ')}.` : ''
      this.set({ dialog: { kind: 'manage' }, merge: null, message: { kind: 'info', text: `Merged ${merge.sourceName} into ${merge.targetName}: ${merge.result.changes.length} change${merge.result.changes.length === 1 ? '' : 's'}${merge.result.conflicts.length ? `, ${merge.result.conflicts.length} conflict${merge.result.conflicts.length === 1 ? '' : 's'} resolved` : ''}. Undo reverts the whole merge.${skipped}` } })
      return true
    })
  }

  dispose(): void {
    this.listeners.clear()
  }
}
