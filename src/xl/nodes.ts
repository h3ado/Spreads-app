/**
 * Builders for ribbon menu nodes (Univer's menu schema): a button, and a dropdown whose entries
 * pass on to real commands. Shared by ./index.ts (Excel's own buttons) and
 * src/univer/ribbon-arrange.ts (Excel's arrangement of the existing ones).
 */
import { MenuItemType } from '@univerjs/preset-sheets-core'
import type { IDisposable } from '@univerjs/presets'
import { CommandType, type ICommandService, type IContextService } from '@univerjs/presets'

type Item = Record<string, unknown>

/** A dropdown entry: [key, name, command, its parameters]. */
export type Entry = [key: string, title: string, commandId: string, params?: object | (() => object)]

export interface RibbonNodes {
  button(id: string, title: string, icon: string, tooltip: string, commandId: string, order: number, extra?: Item): Record<string, unknown>
  /**
   * A dropdown. Univer runs a dropdown entry by its menu id (`commandId` only counts on buttons),
   * so each entry is a command of its own (`<id>.<key>`) that passes on to the real one.
   */
  menu(id: string, title: string, icon: string, tooltip: string, order: number, entries: Entry[], extra?: Item): Record<string, unknown>
}

export function ribbonNodes(deps: { commands: ICommandService; contexts: IContextService; disposables: IDisposable[]; target: () => object }): RibbonNodes {
  const { commands, contexts, disposables, target } = deps
  const button: RibbonNodes['button'] = (id, title, icon, tooltip, commandId, order, extra = {}) => ({
    [id]: { order, menuItemFactory: () => ({ id, commandId, type: MenuItemType.BUTTON, icon, title, tooltip, ...extra }) },
  })
  const menu: RibbonNodes['menu'] = (id, title, icon, tooltip, order, entries, extra = {}) => ({
    [id]: {
      order,
      menuItemFactory: () => ({ id, type: MenuItemType.SUBITEMS, icon, title, tooltip, ...extra }),
      ...Object.fromEntries(entries.map(([key, label, commandId, params], i) => {
        const entry = `${id}.${key}`
        // Run once the dropdown has gone: Univer's Find dialog closes itself when focus moves, and a
        // closing menu hands the focus back to its button. Find is also only ready once the grid has
        // settled, a few seconds after it appears (Univer's own button is disabled until then).
        const ready = () => commands.hasCommand(commandId) && (!commandId.startsWith('ui.operation.open-') || !!contexts.getContextValue('FIND_REPLACE_AVAILABLE'))
        const run = (tries = 0) => {
          if (tries < 120 && (document.querySelector('[role=menu]') || !ready())) return void setTimeout(() => run(tries + 1), 50)
          if (commands.hasCommand(commandId)) void commands.executeCommand(commandId, typeof params === 'function' ? params() : params ?? (commandId.startsWith('sheet.command.') ? target() : undefined))
        }
        disposables.push(commands.registerCommand({ id: entry, type: CommandType.COMMAND, handler: () => (setTimeout(run, 0), true) }))
        return [entry, { order: i, menuItemFactory: () => ({ id: entry, type: MenuItemType.BUTTON, title: label }) }]
      })),
    },
  })
  return { button, menu }
}
