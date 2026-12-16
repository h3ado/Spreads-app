/**
 * Budget collection (Finance › Budget ▾): budget owners each fill in their own part of the budget
 * from a template file and send it back; the returned files are checked and merged, then approved
 * and locked. README.md in this folder.
 *
 * Eager (small): the `SHEET_FIN_BUDGETS_PLUGIN` store (the resource must exist when a workbook
 * loads), the commands and the ribbon. The service and the dialogs are a lazy chunk.
 *
 * @returns a function that removes everything this installed.
 */
import { IconManager, IMenuManagerService, MenuItemType } from '@univerjs/preset-sheets-core'
import type { FUniver, IDisposable, Univer } from '@univerjs/presets'
import { CommandType, ICommandService } from '@univerjs/presets'
import { createElement } from 'react'
import { testHooks } from '../../app/test-hooks'
import { createBudgetStore, followBudgetSections } from './store'

type Controller = import('./ui/BudgetDialogs').BudgetController

export const BUDGET_COMMANDS = {
  menu: 'finance.budget.menu',
  setup: 'finance.budget.setup',
  templates: 'finance.budget.templates',
  import: 'finance.budget.import',
  review: 'finance.budget.review',
} as const

const toBase64 = (bytes: Uint8Array) => {
  let text = ''
  for (let i = 0; i < bytes.length; i += 0x8000) text += String.fromCharCode(...bytes.subarray(i, i + 0x8000))
  return btoa(text)
}
const fromBase64 = (text: string) => Uint8Array.from(atob(text), (c) => c.charCodeAt(0))

export function installBudgets(engine: { univer: Univer; univerAPI: FUniver }): () => void {
  const { univerAPI } = engine
  const injector = engine.univer.__getInjector()
  const disposables: IDisposable[] = []
  const store = createBudgetStore(injector)
  disposables.push(followBudgetSections(injector, store))
  let disposed = false
  let controller: Controller | null = null
  let loading: Promise<Controller | null> | null = null
  const load = (): Promise<Controller | null> => {
    loading ??= import('./ui/BudgetDialogs').then((module) => {
      if (!disposed) controller = new module.BudgetController(univerAPI, store)
      return controller
    })
    return loading
  }
  const say = (error: unknown) => univerAPI.showMessage({ content: error instanceof Error ? error.message : String(error), type: 'error' as never, duration: 6000 })

  const commands = injector.get(ICommandService)
  const open = (kind: 'setup' | 'templates' | 'import' | 'review') => () => {
    void load().then((c) => c?.open(kind)).catch(say)
    return true
  }
  disposables.push(
    commands.registerCommand({ id: BUDGET_COMMANDS.setup, type: CommandType.COMMAND, handler: open('setup') }),
    commands.registerCommand({ id: BUDGET_COMMANDS.templates, type: CommandType.COMMAND, handler: open('templates') }),
    commands.registerCommand({ id: BUDGET_COMMANDS.import, type: CommandType.COMMAND, handler: open('import') }),
    commands.registerCommand({ id: BUDGET_COMMANDS.review, type: CommandType.COMMAND, handler: open('review') }),
  )

  const icons = injector.get(IconManager)
  disposables.push(icons.register('budget-icon', () => createElement('svg', { viewBox: '0 0 16 16', width: '1em', height: '1em', fill: 'none', stroke: 'currentColor', strokeWidth: 1.2, strokeLinecap: 'round', strokeLinejoin: 'round', 'aria-hidden': true },
    // A sheet handed out to three people, each with a tick.
    createElement('path', { key: 'a', d: 'M2.5 2.5h8v11h-8z' }),
    createElement('path', { key: 'b', d: 'M4.5 5.5h4M4.5 8h4M4.5 10.5h2.5' }),
    createElement('path', { key: 'c', d: 'M10.5 10.5l1.3 1.3 2.5-3' }),
  )))
  const button = (id: string, order: number, title: string, tooltip: string) => ({
    [id]: { order, menuItemFactory: () => ({ id, type: MenuItemType.BUTTON, title, tooltip }) },
  })
  injector.get(IMenuManagerService).mergeMenu({
    ribbon: {
      'ribbon.finance': {
        'ribbon.finance.planning': {
          order: 2.8,
          title: 'Planning',
          [BUDGET_COMMANDS.menu]: {
            order: 0,
            menuItemFactory: () => ({ id: BUDGET_COMMANDS.menu, type: MenuItemType.SUBITEMS, title: 'Budget', tooltip: 'Collect the budget from its owners: each gets a template file with only their part, you import what they send back, then approve and lock it', icon: 'budget-icon' }),
            ...button(BUDGET_COMMANDS.setup, 0, 'Set Up Budget…', 'Name the budget and define its sections: input rows under a timeline, each with an owner and an optional due date. Writes a Budget Status sheet.'),
            ...button(BUDGET_COMMANDS.templates, 1, 'Owner Templates…', 'One file per owner (.sheet, optionally .xlsx) with only their sections, the periods, reference rows and instructions; only their input cells can be edited'),
            ...button(BUDGET_COMMANDS.import, 2, 'Import Submissions…', 'Check the files owners sent back against their templates and merge them (one undo step per file), with a preview of every change'),
            ...button(BUDGET_COMMANDS.review, 3, 'Review Sections…', 'Approve, reject with a comment, lock (protect) or unlock each section'),
          },
        },
      },
    },
  })

  // Handles for tests and console use (no file dialogs): templates as base64 bytes, submissions from bytes.
  if (testHooks()) {
    ;(window as unknown as { __budgets?: unknown }).__budgets = {
      controller: load,
      service: async () => (await load())?.service,
      unitId: () => univerAPI.getActiveWorkbook()?.getId(),
      templates: async (format: 'sheet' | 'xlsx' = 'sheet') => {
        const c = (await load())!
        return Promise.all(c.files.map(async (file) => ({ owner: file.owner, token: file.token, name: `${file.baseName}.${format}`, base64: toBase64(await c.templateBytes(file, format)) })))
      },
      importBytes: async (files: Array<{ name: string; base64: string }>) => {
        const c = (await load())!
        c.open('import')
        await c.addFiles(files.map((f) => ({ name: f.name, bytes: fromBase64(f.base64) })))
        return c.imports.map((i) => ({ name: i.name, ok: !!i.check?.ok, refused: i.check?.refused ?? i.error ?? null, changes: i.check?.changes.length ?? 0, lockedEdits: i.check?.lockedEdits.length ?? 0 }))
      },
    }
  }

  return () => {
    disposed = true
    controller?.dispose()
    controller = null
    disposables.forEach((d) => d.dispose())
    store.dispose()
    if (testHooks()) delete (window as unknown as { __budgets?: unknown }).__budgets
  }
}
