/**
 * Scheduled refresh (Data › Automate › Schedules…): one scheduler for data connections,
 * queries and pivot tables. Called once on the UI thread after the grid starts, after the
 * connections, queries and data features.
 *
 * Eager (small): the `SHEET_SCHEDULES_PLUGIN` store (its resource must be in place before a
 * workbook loads), the service and engine (schedules run without the dialog), the command and
 * ribbon button. The dialog is a lazy chunk.
 *
 * `window.__schedules` (dev builds): `rows()`, `set(key, schedule)`, `runNow(key)`, `open()`,
 * `service`.
 *
 * @returns a function that removes everything this installed.
 */
import { IconManager, IMenuManagerService, MenuItemType } from '@univerjs/preset-sheets-core'
import type { FUniver, IDisposable, Univer } from '@univerjs/presets'
import { CommandType, ICommandService } from '@univerjs/presets'
import { createElement } from 'react'
import { connectionsController } from '../connections'
import { dataStore, loadDataController } from '../data'
import { getQueryController } from '../query/current'
import { connectionsOf, refreshOrder } from '../query/deps'
import { KeyedResourceStore } from '../util/keyed-resource'
import { readSchedule, type Schedule, scheduleDefinition, SCHEDULES_RESOURCE, SET_SCHEDULE_MUTATION } from './model'
import { type ConnectionsPort, type PivotsPort, type QueriesPort, ScheduleService } from './service'

export const SCHEDULES_COMMAND = 'schedules.open'
const ICON = 'schedules-icon'

type Dialog = import('./ui/host').SchedulesDialogHost

let current: ScheduleService | null = null
/** The running schedule service (null before install), for the alerts feature and tests. */
export function scheduleService(): ScheduleService | null {
  return current
}

function ScheduleIcon() {
  return createElement('svg', { viewBox: '0 0 16 16', width: '1em', height: '1em', fill: 'none', stroke: 'currentColor', strokeWidth: 1.2, strokeLinecap: 'round', strokeLinejoin: 'round', 'aria-hidden': true },
    createElement('circle', { key: 'a', cx: 8, cy: 8.5, r: 5.5 }),
    createElement('path', { key: 'b', d: 'M8 5.5v3l2 1.5' }),
    createElement('path', { key: 'c', d: 'M3 2.5l-1.5 1.5M13 2.5l1.5 1.5' }),
  )
}

function queriesPort(): QueriesPort | null {
  const controller = getQueryController()
  if (!controller) return null
  const list = (unitId: string) => controller.store.list(unitId)
  return {
    store: { list },
    refresh: (id, options) => controller.refresh(id, options),
    isRunning: (id) => controller.isRunning(id),
    subscribe: controller.subscribe,
    order: (unitId) => {
      const queries = list(unitId)
      return refreshOrder(queries, queries.map((q) => q.id)).order
    },
    dependentsOf: (unitId, { connections, queries: ids }) => {
      const queries = list(unitId)
      const start = connections.length
        ? queries.filter((q) => q.loadOptions?.refreshWithSource !== false && connectionsOf(queries, q).some((c) => connections.includes(c))).map((q) => q.id)
        : ids
      return refreshOrder(queries, start).order.filter((id) => !ids.includes(id))
    },
    readsConnections: (unitId, queryId, connectionIds) => {
      const queries = list(unitId)
      const query = queries.find((q) => q.id === queryId)
      return !!query && connectionIds.length > 0 && connectionsOf(queries, query).every((c) => connectionIds.includes(c)) && connectionsOf(queries, query).length > 0
    },
  }
}

function pivotsPort(): PivotsPort | null {
  const store = dataStore()
  if (!store) return null
  return {
    list: (unitId) => store.pivots(unitId).map((p) => ({ id: p.id, name: p.name })),
    refresh: async (id, options) => (await loadDataController()).pivots.refresh(id, options),
    subscribe: (listener) => store.subscribe(listener),
  }
}

export function installSchedules(engine: { univer: Univer; univerAPI: FUniver }): () => void {
  const { univerAPI } = engine
  const injector = engine.univer.__getInjector()
  const disposables: IDisposable[] = []
  let disposed = false
  const store = new KeyedResourceStore<Schedule>(injector, {
    resource: SCHEDULES_RESOURCE,
    mutation: SET_SCHEDULE_MUTATION,
    read: (raw) => readSchedule(raw),
    definition: scheduleDefinition,
    max: 2000,
  })

  let dialog: Dialog | null = null
  let loading: Promise<Dialog | null> | null = null
  const load = (): Promise<Dialog | null> => {
    loading ??= import('./ui/host').then((module) => {
      if (!disposed) dialog = new module.SchedulesDialogHost(service)
      return dialog
    })
    return loading
  }
  const open = () => void load().then((loaded) => loaded?.show())

  // Development builds: `__schedules.advance(ms)` moves the scheduler's clock forward, so tests
  // see a scheduled run without waiting for it.
  let offset = 0
  const devHost = import.meta.env.DEV ? { host: { now: () => Date.now() + offset } } : {}
  const service = new ScheduleService(univerAPI, store, {
    ...devHost,
    connections: () => connectionsController() as unknown as ConnectionsPort | null,
    queries: queriesPort,
    pivots: pivotsPort,
    openDialog: open,
  })
  current = service
  // Queries and pivots changing (added, renamed, removed) changes what the dialog lists and what runs.
  const follow = () => {
    for (const subscribe of [getQueryController()?.subscribe, dataStore() ? (l: () => void) => dataStore()!.subscribe(l) : null]) {
      if (subscribe) {
        let pending = false
        const stop = subscribe(() => {
          if (pending) return
          pending = true
          queueMicrotask(() => {
            pending = false
            if (!disposed) service.sync()
          })
        })
        disposables.push({ dispose: stop })
      }
    }
  }
  follow()
  service.sync()

  disposables.push(injector.get(IconManager).register(ICON, ScheduleIcon))
  disposables.push(injector.get(ICommandService).registerCommand({
    id: SCHEDULES_COMMAND,
    type: CommandType.COMMAND,
    handler: () => {
      open()
      return true
    },
  }))
  injector.get(IMenuManagerService).mergeMenu({
    'ribbon.data': {
      'ribbon.data.automate': {
        order: 7.5,
        title: 'Automate',
        [SCHEDULES_COMMAND]: {
          order: 0,
          menuItemFactory: () => ({ id: SCHEDULES_COMMAND, type: MenuItemType.BUTTON, icon: ICON, title: 'Schedules…', tooltip: 'Refresh connections, queries and pivot tables by themselves: every N minutes, daily, on weekdays or when the workbook opens' }),
        },
      },
    },
  })

  if (import.meta.env.DEV) {
    ;(window as unknown as { __schedules?: unknown }).__schedules = {
      rows: () => service.rows(),
      items: () => service.items(),
      set: (key: string, schedule: Schedule | null) => service.setSchedule(key, schedule),
      runNow: (key: string) => service.runNow(key),
      advance: async (ms: number) => {
        offset += ms
        service.engine.replan()
        await new Promise((resolve) => setTimeout(resolve, 0))
        await service.engine.idle()
        return service.rows()
      },
      now: () => Date.now() + offset,
      open: async () => (await load())?.show(),
      service,
      store,
    }
  }

  return () => {
    disposed = true
    dialog?.dispose()
    service.dispose()
    if (current === service) current = null
    disposables.forEach((d) => d.dispose())
    store.dispose()
    if (import.meta.env.DEV) delete (window as unknown as { __schedules?: unknown }).__schedules
  }
}
