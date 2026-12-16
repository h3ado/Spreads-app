import { IconManager, IMenuManagerService, MenuItemType } from '@univerjs/preset-sheets-core'
import type { FUniver, IDisposable, Univer } from '@univerjs/presets'
import { CommandType, ICommandService } from '@univerjs/presets'
import { createElement } from 'react'
import { createBankStore } from './store'
import { testHooks } from '../../app/test-hooks'

type Runtime = ReturnType<typeof import('./runtime').startBank>

export const BANK_COMMANDS = {
  import: 'bank.import',
  getData: 'bank.get-data',
  learn: 'bank.learn',
  reconcile: 'bank.reconcile',
  duplicates: 'bank.duplicates',
  rules: 'bank.rules',
} as const

/**
 * Bank and accounting import (Phase 6): Data › Get Data › Bank / Accounting File… and the
 * Finance tab's Bank group (Import, Learn Categories, Reconcile, Duplicates, Category Rules).
 * CSV exports of common banks, QuickBooks Online and Xero, and OFX/QFX statements become a data
 * table plus a query with visible clean-up steps (src/query), loaded as a table on a sheet.
 *
 * Eager: the resource store (it must exist before a workbook loads) and the ribbon. The parsing,
 * the service and the dialogs are a lazy chunk (`runtime.ts`).
 *
 * @returns a function that removes everything this installed.
 */
export function installBankImports(engine: { univer: Univer; univerAPI: FUniver }): () => void {
  const { univerAPI } = engine
  const injector = engine.univer.__getInjector()
  const disposables: IDisposable[] = []
  const store = createBankStore(injector)
  disposables.push({ dispose: () => store.dispose() })
  let disposed = false
  let runtime: Runtime | null = null
  let loading: Promise<Runtime | null> | null = null
  const load = () => {
    loading ??= import('./runtime').then((module) => {
      if (!disposed) runtime = module.startBank(univerAPI, store)
      return runtime
    })
    return loading
  }
  const fail = (error: unknown) => univerAPI.showMessage({ content: error instanceof Error ? error.message : String(error), type: 'error' as never })

  const icons = injector.get(IconManager)
  const svg = (...children: ReturnType<typeof createElement>[]) =>
    createElement('svg', { viewBox: '0 0 16 16', width: '1em', height: '1em', fill: 'none', stroke: 'currentColor', strokeWidth: 1.2, strokeLinecap: 'round', strokeLinejoin: 'round', 'aria-hidden': true }, ...children)
  disposables.push(
    icons.register('bank-icon-import', () => svg(
      createElement('path', { key: 'a', d: 'M2 6.5L8 3l6 3.5M3 6.5v5M6.3 6.5v5M9.7 6.5v5M13 6.5v5M2 13.5h12' }),
    )),
    icons.register('bank-icon-learn', () => svg(
      createElement('path', { key: 'a', d: 'M2 4h7M2 7.5h5M2 11h6' }),
      createElement('path', { key: 'b', d: 'M10.5 9.5l1.5 1.5 3-3.5' }),
    )),
    icons.register('bank-icon-reconcile', () => svg(
      createElement('path', { key: 'a', d: 'M2 4.5h5M2 8h5M2 11.5h5M9 4.5h5M9 8h5M9 11.5h5' }),
      createElement('path', { key: 'b', d: 'M7 4.5h2M7 8h2', strokeDasharray: '1 1' }),
    )),
    icons.register('bank-icon-duplicates', () => svg(
      createElement('rect', { key: 'a', x: 2, y: 2, width: 8, height: 8, rx: 1 }),
      createElement('rect', { key: 'b', x: 6, y: 6, width: 8, height: 8, rx: 1 }),
    )),
    icons.register('bank-icon-rules', () => svg(
      createElement('path', { key: 'a', d: 'M2.5 3.5h11v9h-11z' }),
      createElement('path', { key: 'b', d: 'M2.5 6.5h11M6.5 6.5v6' }),
    )),
  )

  const commands = injector.get(ICommandService)
  const register = (id: string, run: (r: Runtime) => unknown) => {
    disposables.push(commands.registerCommand({
      id,
      type: CommandType.COMMAND,
      handler: () => {
        void load().then((r) => r && Promise.resolve(run(r))).catch(fail)
        return true
      },
    }))
    return id
  }
  register(BANK_COMMANDS.import, (r) => r.host.show('import'))
  register(BANK_COMMANDS.getData, (r) => r.host.show('import'))
  register(BANK_COMMANDS.learn, (r) => r.host.show('learn'))
  register(BANK_COMMANDS.reconcile, (r) => r.host.show('reconcile'))
  register(BANK_COMMANDS.duplicates, (r) => r.host.show('duplicates'))
  register(BANK_COMMANDS.rules, (r) => {
    const unitId = univerAPI.getActiveWorkbook()?.getId()
    if (!unitId) return
    r.service.ensureRulesTable(unitId)
    const found = r.service.rulesTable(unitId)
    if (found) r.service.goTo(found.sheetId, found.area.row + 1, found.area.column)
  })

  const button = (id: string, order: number, title: string, tooltip: string, icon?: string) => ({
    [id]: { order, menuItemFactory: () => ({ id, type: MenuItemType.BUTTON, title, tooltip, icon }) },
  })
  const menus = injector.get(IMenuManagerService)
  menus.mergeMenu({
    'ribbon.data': {
      'ribbon.data.connections': {
        'connections.menu.get-data': {
          ...button(BANK_COMMANDS.getData, 4, 'Bank / Accounting File…', 'Import a bank statement (CSV, OFX, QFX) or a QuickBooks / Xero export as a query with clean-up steps; read on this computer, never uploaded', 'bank-icon-import'),
        },
      },
    },
  })
  menus.mergeMenu({
    ribbon: {
      'ribbon.finance': {
        'ribbon.finance.bank': {
          order: 2.5,
          title: 'Bank',
          ...button(BANK_COMMANDS.import, 0, 'Import Bank File…', 'Import a bank statement (CSV, OFX, QFX) or a QuickBooks / Xero export: dates, signed amounts, categories', 'bank-icon-import'),
          ...button(BANK_COMMANDS.learn, 1, 'Learn Categories…', 'Type categories for a few transactions and review the rules proposed from them', 'bank-icon-learn'),
          ...button(BANK_COMMANDS.reconcile, 2, 'Reconcile with Ledger…', 'Match bank transactions to ledger entries by amount, date and description; unmatched items on a Reconciliation sheet', 'bank-icon-reconcile'),
          ...button(BANK_COMMANDS.duplicates, 3, 'Duplicate Transactions', 'Review likely duplicate transactions across your imports', 'bank-icon-duplicates'),
          ...button(BANK_COMMANDS.rules, 4, 'Category Rules', 'Open (or add) the Category Rules table: match type, pattern, amount range, category, priority', 'bank-icon-rules'),
        },
      },
    },
  })

  // Handle for automated tests and console use in development builds, next to `window.__sheet`.
  if (testHooks()) {
    ;(window as unknown as { __bank?: unknown }).__bank = {
      store,
      ready: async () => (await load())?.service ?? null,
      host: async () => (await load())?.host ?? null,
    }
  }

  return () => {
    disposed = true
    runtime?.host.dispose()
    disposables.forEach((d) => d.dispose())
    if (testHooks()) delete (window as unknown as { __bank?: unknown }).__bank
  }
}
