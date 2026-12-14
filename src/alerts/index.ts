/**
 * Alerts (Data › Automate › Alerts…): rules on a cell, a defined name or a spreadsheet test
 * that fire once when their condition starts to hold. Called once on the UI thread after the
 * grid starts (after the checks feature).
 *
 * Eager (small): the `SHEET_ALERTS_PLUGIN` store, the service (rules are checked without the
 * dialog), the command and ribbon button. The dialog is a lazy chunk.
 *
 * `window.__alerts` (dev builds): `rules()`, `add(rule)`, `entries()`, `evaluate()`, `open(tab)`,
 * `service`.
 *
 * @returns a function that removes everything this installed.
 */
import { IconManager, IMenuManagerService, MenuItemType } from '@univerjs/preset-sheets-core'
import type { FUniver, IDisposable, Univer } from '@univerjs/presets'
import { CommandType, ICommandService } from '@univerjs/presets'
import { createElement } from 'react'
import { checksApi } from '../checks/current'
import { KeyedResourceStore } from '../util/keyed-resource'
import { followAlertTargets } from './follow'
import { ALERTS_RESOURCE, type AlertRule, readRule, ruleDefinition, SET_ALERT_MUTATION } from './model'
import { AlertsService } from './service'
import { type AlertsTab, onOpenAlertsDialog } from './status'

export const ALERTS_COMMAND = 'alerts.open'
const ICON = 'alerts-icon'

type Dialog = import('./ui/host').AlertsDialogHost

function AlertIcon() {
  return createElement('svg', { viewBox: '0 0 16 16', width: '1em', height: '1em', fill: 'none', stroke: 'currentColor', strokeWidth: 1.2, strokeLinecap: 'round', strokeLinejoin: 'round', 'aria-hidden': true },
    createElement('path', { key: 'a', d: 'M4 11.5V7.5a4 4 0 0 1 8 0v4l1.2 1.2H2.8z' }),
    createElement('path', { key: 'b', d: 'M6.6 14a1.5 1.5 0 0 0 2.8 0' }),
  )
}

export function installAlerts(engine: { univer: Univer; univerAPI: FUniver }): () => void {
  const { univerAPI } = engine
  const injector = engine.univer.__getInjector()
  const disposables: IDisposable[] = []
  let disposed = false
  const store = new KeyedResourceStore<AlertRule>(injector, {
    resource: ALERTS_RESOURCE,
    mutation: SET_ALERT_MUTATION,
    read: (raw, id) => readRule(raw, id),
    definition: ruleDefinition,
    max: 500,
  })
  const service = new AlertsService(univerAPI, store, { checks: () => checksApi() })
  // Cell targets follow inserted/deleted/moved rows, columns and cells, in the same undo step.
  disposables.push(followAlertTargets(injector, store))

  let dialog: Dialog | null = null
  let loading: Promise<Dialog | null> | null = null
  const load = (): Promise<Dialog | null> => {
    loading ??= import('./ui/host').then((module) => {
      if (!disposed) dialog = new module.AlertsDialogHost(univerAPI, service)
      return dialog
    })
    return loading
  }
  const open = (tab: AlertsTab = 'rules') => void load().then((loaded) => loaded?.show(tab))
  disposables.push({ dispose: onOpenAlertsDialog(open) })

  disposables.push(injector.get(IconManager).register(ICON, AlertIcon))
  disposables.push(injector.get(ICommandService).registerCommand({
    id: ALERTS_COMMAND,
    type: CommandType.COMMAND,
    handler: () => {
      open('rules')
      return true
    },
  }))
  injector.get(IMenuManagerService).mergeMenu({
    'ribbon.data': {
      'ribbon.data.automate': {
        order: 7.5,
        title: 'Automate',
        [ALERTS_COMMAND]: {
          order: 1,
          menuItemFactory: () => ({ id: ALERTS_COMMAND, type: MenuItemType.BUTTON, icon: ICON, title: 'Alerts…', tooltip: 'Tell me when a cell, a name or a spreadsheet test changes: goes above or below a number, becomes TRUE or FALSE, or turns into an error' }),
        },
      },
    },
  })

  if (import.meta.env.DEV) {
    ;(window as unknown as { __alerts?: unknown }).__alerts = {
      rules: () => service.rules(),
      add: (rule: Omit<AlertRule, 'id'> & { id?: string }) => service.save(rule),
      entries: () => service.entries(),
      evaluate: () => service.evaluate(),
      open: async (tab: AlertsTab = 'rules') => (await load())?.show(tab),
      service,
      store,
    }
  }

  return () => {
    disposed = true
    dialog?.dispose()
    service.dispose()
    disposables.forEach((d) => d.dispose())
    store.dispose()
    if (import.meta.env.DEV) delete (window as unknown as { __alerts?: unknown }).__alerts
  }
}
