/**
 * Workbook branches and three-way merge (Review › Branches; command palette; the branch chip in
 * the file bar). Called once on the UI thread after the grid starts.
 *
 * Eager (small): the `SHEET_BRANCHES_PLUGIN` resource and its mutations (store.ts; the resource
 * must exist when a workbook loads), tagging Version History autosaves with the current branch,
 * the .sheet embedding of branch snapshots (src/io/branch-embed.ts), storing snapshots that
 * came inside an opened file, the file-bar chip, commands and ribbon buttons. The dialogs, the
 * merge and its apply are a lazy chunk (runtime.tsx).
 *
 * `window.__branches` (dev builds): `state()`, `create(name)`, `switchTo(nameOrId)`,
 * `merge(nameOrId)`, `result()`, `resolve(conflictId, pick, text?)`, `apply()`,
 * `compare(nameOrId)`, `controller()`.
 *
 * @returns a function that removes everything this installed.
 */
import { IconManager, IMenuManagerService, MenuItemType } from '@univerjs/preset-sheets-core'
import type { FUniver, IDisposable, Univer } from '@univerjs/presets'
import { CommandType, ICommandService } from '@univerjs/presets'
import { createElement } from 'react'
import { appActions, onDocumentEvent } from '../app/documents'
import { type EmbeddedSnapshot, setBranchEmbedProvider } from '../io/branch-embed'
import { docKeyOf } from '../workbook/versions/feature'
import { setVersionBranchResolver } from '../workbook/versions/events'
import { setBranchChip, setBranchChipAction } from './current'
import { branchById, branchesOfSnapshot, MAIN, referencedVersions } from './model'
import { BranchStore } from './store'
import { BranchVersions } from './versions'

type Runtime = import('./runtime').BranchesRuntime
type Controller = import('./controller').BranchesController

export const BRANCH_COMMANDS = {
  new: 'branches.new',
  switch: 'branches.switch',
  compare: 'branches.compare',
  merge: 'branches.merge',
  manage: 'branches.manage',
} as const

const icon = (paths: string[]) => () =>
  createElement('svg', { viewBox: '0 0 16 16', width: '1em', height: '1em', fill: 'none', stroke: 'currentColor', strokeWidth: 1.2, strokeLinecap: 'round', strokeLinejoin: 'round', 'aria-hidden': true },
    ...paths.map((d, i) => createElement('path', { key: i, d })))

const ICONS: Record<string, () => ReturnType<typeof createElement>> = {
  'branches-new-icon': icon(['M4.5 2v12', 'M4.5 5.5a3 3 0 0 0 3 3h2', 'M12 6.5v5M9.5 9h5']),
  'branches-switch-icon': icon(['M4 2.5v11', 'M4 5.5c0 2.5 7.5 1.5 7.5 4.5v1', 'M9.5 9.5l2 2 2-2', 'M11.5 2.5a1.2 1.2 0 1 1 0 .1']),
  'branches-compare-icon': icon(['M2 2.5h5v11H2zM9 2.5h5v11H9z', 'M3.5 6h2M10.5 6h2M10.5 9h2']),
  'branches-merge-icon': icon(['M4.5 2v12', 'M11.5 2v3a4 4 0 0 1-4 4h-3', 'M6.5 7l-2 2 2 2']),
  'branches-manage-icon': icon(['M4.5 2v12', 'M4.5 6a3 3 0 0 0 3 3h1', 'M10 4.5h4M10 8.5h4M10 12.5h4']),
}

export function installBranches(engine: { univer: Univer; univerAPI: FUniver }): () => void {
  const { univerAPI } = engine
  const injector = engine.univer.__getInjector()
  const commands = injector.get(ICommandService)
  const store = new BranchStore(injector)
  const versions = new BranchVersions()
  const disposables: IDisposable[] = []
  let disposed = false
  let runtime: Runtime | null = null
  let loading: Promise<Runtime | null> | null = null
  const load = (): Promise<Controller | null> => {
    loading ??= import('./runtime').then((module) => {
      if (!disposed) runtime = module.startBranches(univerAPI, injector, store, versions)
      return runtime
    })
    return loading.then((r) => r?.controller ?? null)
  }
  const unitId = () => univerAPI.getActiveWorkbook()?.getId() ?? ''
  const docKey = () => docKeyOf(appActions()?.info().name ?? univerAPI.getActiveWorkbook()?.getWorkbook().name ?? 'Untitled')

  // Autosaves and other versions written while a branch is current belong to it.
  setVersionBranchResolver(() => {
    const state = store.get(unitId())
    const branch = state.current === MAIN ? null : branchById(state, state.current)
    return branch ? { id: branch.id, name: branch.name } : null
  })

  // Save embeds the snapshots the metadata names (bases, other lines' heads) when they total ≤ 20 MB.
  setBranchEmbedProvider(async (workbook) => {
    const state = branchesOfSnapshot(workbook as { resources?: Array<{ name?: string; data?: string }> })
    const out: EmbeddedSnapshot[] = []
    for (const id of referencedVersions(state)) {
      const record = await versions.record(id, docKey())
      if (record) out.push({ id, ...(record.branch ? { branch: record.branch, branchName: record.branchName ?? record.branch } : {}), savedAt: record.savedAt, data: record.data })
    }
    return out
  })

  // The chip beside the document name.
  const syncChip = () => {
    const state = store.get(unitId())
    setBranchChip(state.current === MAIN ? null : branchById(state, state.current)?.name ?? null)
  }
  disposables.push({ dispose: store.subscribe(() => syncChip()) })
  disposables.push(univerAPI.addEvent(univerAPI.Event.WorkbookCreated, () => queueMicrotask(syncChip)))
  setBranchChipAction(() => void commands.executeCommand(BRANCH_COMMANDS.manage))

  // A .sheet that carried branch snapshots: store the ones its metadata names in Version History.
  let lastDocKey = ''
  disposables.push({
    dispose: onDocumentEvent((event) => {
      if (event.type === 'saved') {
        // Saved under a new name: Version History keys versions by name, so the branch snapshots move along.
        const next = docKeyOf(event.name)
        const state = store.get(unitId())
        if (lastDocKey && lastDocKey !== next && state.branches.length) void versions.adopt(referencedVersions(state), lastDocKey, next).catch(() => 0)
        lastDocKey = next
        return
      }
      if (event.type !== 'loaded') return
      lastDocKey = docKeyOf(event.name)
      syncChip()
      const state = store.get(unitId())
      if (!state.branches.length) return
      const key = docKey()
      void (async () => {
        for (const id of referencedVersions(state)) await versions.load(id, key, 'any').catch(() => null)
      })()
    }),
  })

  for (const [name, component] of Object.entries(ICONS)) disposables.push(injector.get(IconManager).register(name, component))
  const register = (id: string, run: (controller: Controller) => unknown) => {
    disposables.push(commands.registerCommand({
      id,
      type: CommandType.COMMAND,
      handler: () => {
        void load().then((controller) => controller && run(controller))
        return true
      },
    }))
  }
  register(BRANCH_COMMANDS.new, (c) => c.open({ kind: 'new' }))
  register(BRANCH_COMMANDS.switch, (c) => c.open({ kind: 'manage' }))
  register(BRANCH_COMMANDS.manage, (c) => c.open({ kind: 'manage' }))
  register(BRANCH_COMMANDS.compare, (c) => {
    const state = c.branches()
    if (state.current !== MAIN) return c.compareWith(MAIN)
    if (state.branches.length === 1) return c.compareWith(state.branches[0].id)
    return c.open({ kind: 'manage' }, { kind: 'info', text: state.branches.length ? 'Choose the branch to compare with main.' : 'This workbook has no branches yet: create one with New Branch.' })
  })
  register(BRANCH_COMMANDS.merge, (c) => {
    const state = c.branches()
    if (state.current !== MAIN) return c.mergeIntoMain()
    if (state.branches.length === 1) return c.startMerge(state.branches[0].id)
    return c.open({ kind: 'manage' }, { kind: 'info', text: state.branches.length ? 'Choose the branch to merge into main.' : 'This workbook has no branches yet: create one with New Branch.' })
  })

  const button = (id: string, title: string, tooltip: string, iconName: string, order: number) => ({
    [id]: { order, menuItemFactory: () => ({ id, type: MenuItemType.BUTTON, icon: iconName, title, tooltip }) },
  })
  injector.get(IMenuManagerService).mergeMenu({
    ribbon: {
      'ribbon.review': {
        'ribbon.review.branches': {
          order: 7,
          title: 'Branches',
          ...button(BRANCH_COMMANDS.new, 'New Branch…', 'Start a branch from the current state: try changes on a copy of this workbook and merge them back later', 'branches-new-icon', 0),
          ...button(BRANCH_COMMANDS.switch, 'Switch Branch…', 'Switch this workbook to main or another branch (your work on the current one is kept)', 'branches-switch-icon', 1),
          ...button(BRANCH_COMMANDS.compare, 'Compare with Main', 'Compare this branch with main, cell by cell', 'branches-compare-icon', 2),
          ...button(BRANCH_COMMANDS.merge, 'Merge into Main…', 'Merge a branch into main: changes on one side apply, conflicts are listed for you to choose', 'branches-merge-icon', 3),
          ...button(BRANCH_COMMANDS.manage, 'Manage Branches…', 'Rename, delete, compare or merge branches', 'branches-manage-icon', 4),
        },
      },
    },
  })

  if (import.meta.env.DEV) {
    const lineId = (nameOrId: string) => {
      if (nameOrId === MAIN) return MAIN
      const state = store.get(unitId())
      return state.branches.find((b) => b.id === nameOrId || b.name === nameOrId)?.id ?? nameOrId
    }
    ;(window as unknown as { __branches?: unknown }).__branches = {
      state: () => store.get(unitId()),
      create: async (name: string) => (await load())?.create(name),
      switchTo: async (line: string) => (await load())?.switchTo(lineId(line)),
      merge: async (line: string) => (await load())?.startMerge(lineId(line)),
      result: async () => {
        const merge = (await load())?.state.merge
        return merge ? { changes: merge.result.changes, conflicts: merge.result.conflicts, unresolved: merge.result.unresolved, notes: merge.result.notes } : null
      },
      resolve: async (id: string, pick: 'ours' | 'theirs' | 'edit', text = '') => (await load())?.resolve(id, pick === 'edit' ? { pick, text } : { pick }),
      apply: async () => (await load())?.apply(),
      compare: async (line: string) => (await load())?.compareWith(lineId(line)),
      controller: () => load(),
    }
  }

  return () => {
    disposed = true
    setVersionBranchResolver(null)
    setBranchEmbedProvider(null)
    setBranchChipAction(null)
    setBranchChip(null)
    runtime?.dispose()
    runtime = null
    disposables.forEach((d) => d.dispose())
    store.dispose()
  }
}
