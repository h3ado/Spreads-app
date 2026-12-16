/**
 * Timelines (Finance › Timeline › Insert Timeline… / Edit Timeline…): the period columns of a
 * financial model, a header block at an anchor cell, defined names over its rows, and the
 * PERIOD.* / FY / FQ functions that read the period of their own column.
 * Called once on the UI thread after the grid starts.
 *
 * Eager (small): the `SHEET_TIMELINE_PLUGIN` store and service (the resource must exist before a
 * workbook loads, and formulas read the timelines without the dialog), the copy posted to the
 * formula worker, the commands and ribbon buttons. The dialog is a lazy chunk (./ui/host.tsx).
 *
 * `window.__timeline` (dev builds): `list()`, `get(name?)`, `insert(input)`,
 * `update(nameOrId, input, options)`, `remove(nameOrId)`, `open('insert' | 'edit')`.
 *
 * @returns a function that removes everything this installed.
 */
import { IconManager, IMenuManagerService, MenuItemType } from '@univerjs/preset-sheets-core'
import type { FUniver, IDisposable, Univer } from '@univerjs/presets'
import { CommandType, ICommandService, IConfigService } from '@univerjs/presets'
import { createElement } from 'react'
import { getTimeline, setTimelineService, timelineService } from './api'
import { setTimelines, TIMELINE_CACHE_MESSAGE } from './functions'
import type { TimelineInput } from './model'
import { TimelineService, type UpdateOptions } from './service'
import { testHooks } from '../../app/test-hooks'

export const INSERT_TIMELINE_COMMAND = 'finance.timeline.insert'
export const EDIT_TIMELINE_COMMAND = 'finance.timeline.edit'
const INSERT_ICON = 'finance-icon-timeline'
const EDIT_ICON = 'finance-icon-timeline-edit'

type Dialog = import('./ui/host').TimelineDialogHost
export type TimelineDialogMode = 'insert' | 'edit'

const svg = (...children: ReturnType<typeof createElement>[]) =>
  createElement('svg', { viewBox: '0 0 16 16', width: '1em', height: '1em', fill: 'none', stroke: 'currentColor', strokeWidth: 1.2, strokeLinecap: 'round', strokeLinejoin: 'round', 'aria-hidden': true }, ...children)

function TimelineIcon() {
  return svg(
    createElement('path', { key: 'a', d: 'M1.5 4.5h13M1.5 4.5v8h13v-8' }),
    createElement('path', { key: 'b', d: 'M5 4.5v8M8.5 4.5v8M12 4.5v8' }),
    createElement('path', { key: 'c', d: 'M3 2v2.5M13 2v2.5' }),
  )
}

function TimelineEditIcon() {
  return svg(
    createElement('path', { key: 'a', d: 'M1.5 4.5h9M1.5 4.5v8h6M5 4.5v8' }),
    createElement('path', { key: 'b', d: 'M9.5 13.5l.5-2 4-4 1.5 1.5-4 4z' }),
  )
}

export function installTimeline(engine: { univer: Univer; univerAPI: FUniver }): () => void {
  const { univerAPI } = engine
  const injector = engine.univer.__getInjector()
  const disposables: IDisposable[] = []
  let disposed = false
  const service = new TimelineService(injector)
  setTimelineService(service)

  // ---- the copy in the formula worker (and on this thread), then a recalculation
  const worker = (injector.get(IConfigService).getConfig('rpc.main-thread.config') as { workerURL?: unknown } | undefined)?.workerURL
  let recalcTimer = 0
  let had = false
  const sync = () => {
    const units = service.all()
    setTimelines(units)
    if (typeof Worker !== 'undefined' && worker instanceof Worker) worker.postMessage({ type: TIMELINE_CACHE_MESSAGE, units })
    const any = Object.keys(units).length > 0
    // An ordinary workbook (no timelines, never had any) costs no recalculation.
    if (!any && !had) return
    had = any
    clearTimeout(recalcTimer)
    // Every PERIOD.*/FY/FQ formula recalculates: no cell they read has changed.
    recalcTimer = window.setTimeout(() => univerAPI.getFormula().executeCalculation(), 30)
  }
  disposables.push({ dispose: () => clearTimeout(recalcTimer) })
  disposables.push({ dispose: service.store.subscribe(sync) })

  // ---- the dialog (lazy)
  let dialog: Dialog | null = null
  let loading: Promise<Dialog | null> | null = null
  const load = (): Promise<Dialog | null> => {
    loading ??= import('./ui/host').then((module) => {
      if (!disposed) dialog = new module.TimelineDialogHost(univerAPI, service)
      return dialog
    })
    return loading
  }
  const open = (mode: TimelineDialogMode) => void load().then((loaded) => loaded?.show(mode))

  // ---- commands and ribbon
  const icons = injector.get(IconManager)
  disposables.push(icons.register(INSERT_ICON, TimelineIcon), icons.register(EDIT_ICON, TimelineEditIcon))
  const commands = injector.get(ICommandService)
  disposables.push(
    commands.registerCommand({ id: INSERT_TIMELINE_COMMAND, type: CommandType.COMMAND, handler: () => (open('insert'), true) }),
    commands.registerCommand({ id: EDIT_TIMELINE_COMMAND, type: CommandType.COMMAND, handler: () => (open('edit'), true) }),
  )
  injector.get(IMenuManagerService).mergeMenu({
    ribbon: {
      'ribbon.finance': {
        'ribbon.finance.timeline': {
          order: 1.5,
          title: 'Timeline',
          [INSERT_TIMELINE_COMMAND]: {
            order: 0,
            menuItemFactory: () => ({ id: INSERT_TIMELINE_COMMAND, type: MenuItemType.BUTTON, icon: INSERT_ICON, title: 'Insert Timeline…', tooltip: 'Insert period columns (months, quarters, half years or years on a fiscal calendar) with Start, End, Days, Fiscal year and Actual/Forecast rows, for PERIOD.*, FY and FQ formulas' }),
          },
          [EDIT_TIMELINE_COMMAND]: {
            order: 1,
            menuItemFactory: () => ({ id: EDIT_TIMELINE_COMMAND, type: MenuItemType.BUTTON, icon: EDIT_ICON, title: 'Edit Timeline…', tooltip: 'Change a timeline’s dates, periods or actuals cut-off; its header block is rewritten in place' }),
          },
        },
      },
    },
  })

  if (testHooks()) {
    const unit = () => {
      const id = univerAPI.getActiveWorkbook()?.getId()
      if (!id) throw new Error('No workbook is open.')
      return id
    }
    const idOf = (nameOrId: string) => {
      const found = service.find(unit(), nameOrId)
      if (!found) throw new Error(`There is no timeline called ${nameOrId}.`)
      return found.id
    }
    ;(window as unknown as { __timeline?: unknown }).__timeline = {
      list: () => service.list(unit()),
      get: (name?: string) => {
        const resolved = getTimeline(unit(), name)
        return resolved && { timeline: resolved.timeline, periods: resolved.periods, columns: resolved.columns }
      },
      insert: (input: TimelineInput) => service.insert(unit(), input),
      update: (nameOrId: string, input: Partial<TimelineInput>, options?: UpdateOptions) => service.update(unit(), idOf(nameOrId), input, options),
      remove: (nameOrId: string, clearHeader = false) => service.remove(unit(), idOf(nameOrId), { clearHeader }),
      open: async (mode: TimelineDialogMode = 'insert') => (await load())?.show(mode),
    }
  }

  return () => {
    disposed = true
    dialog?.dispose()
    disposables.forEach((d) => d.dispose())
    if (timelineService() === service) setTimelineService(null)
    service.dispose()
    if (testHooks()) delete (window as unknown as { __timeline?: unknown }).__timeline
  }
}
