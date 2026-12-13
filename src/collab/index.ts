/**
 * Live collaboration (Wave 6). Called once on the UI thread after the grid starts.
 *
 * Shared workbooks live on the local collaboration server (server/collab/);
 * the app bar's Share… / Open Shared… and Review → Share… / Open Shared… open
 * the dialogs (src/collab/ui). The sync protocol is in client.ts and
 * server/collab/hub.mjs, the transforms in ot/, the Univer binding in
 * replica.ts. docs/collaboration.md explains how it works and what syncs.
 *
 * `window.__collab` (dev builds): the controller (`state`, `share(name)`,
 * `open(id)`, `leave()`, `debug()`), plus `presence()` (the outline markup drawn
 * now) and `mentions` (the autocomplete).
 */
import { IconManager, IMenuManagerService, MenuItemType } from '@univerjs/preset-sheets-core'
import type { FUniver, IDisposable, Univer } from '@univerjs/presets'
import { CommandType, ICommandService } from '@univerjs/presets'
import { createElement } from 'react'
import { setCollab } from './current'
import { MentionAutocomplete } from './mentions'
import { PresenceLayer } from './presence'
import { CollabController } from './session'
import './ui/collab.css'

export const SHARE_COMMAND = 'collab.open-share'
export const OPEN_SHARED_COMMAND = 'collab.open-shared'
const ICON = 'collab-share-icon'

function ShareIcon() {
  return createElement('svg', { viewBox: '0 0 16 16', width: '1em', height: '1em', fill: 'none', stroke: 'currentColor', strokeWidth: 1.2, strokeLinecap: 'round', 'aria-hidden': true },
    createElement('circle', { key: 'a', cx: 5.5, cy: 6, r: 2.2 }),
    createElement('circle', { key: 'b', cx: 11.5, cy: 5, r: 1.8 }),
    createElement('path', { key: 'c', d: 'M1.8 13.5c.6-2.4 2-3.6 3.7-3.6s3.1 1.2 3.7 3.6M9.5 9.2c.6-.5 1.2-.7 2-.7 1.5 0 2.6 1 3 3' }),
  )
}

export function installCollab(engine: { univer: Univer; univerAPI: FUniver }): () => void {
  const injector = engine.univer.__getInjector()
  const controller = new CollabController(engine)
  const presence = new PresenceLayer(engine.univerAPI, controller)
  const mentions = new MentionAutocomplete(injector, controller)
  setCollab(controller)
  const disposables: IDisposable[] = []
  const commands = injector.get(ICommandService)
  disposables.push(injector.get(IconManager).register(ICON, ShareIcon))
  disposables.push(commands.registerCommand({ id: SHARE_COMMAND, type: CommandType.COMMAND, handler: () => { void controller.afterSignIn('share'); return true } }))
  disposables.push(commands.registerCommand({ id: OPEN_SHARED_COMMAND, type: CommandType.COMMAND, handler: () => { void controller.afterSignIn('open'); return true } }))
  injector.get(IMenuManagerService).mergeMenu({
    ribbon: {
      'ribbon.review': {
        'ribbon.review.collab': {
          order: 4,
          title: 'Collaborate',
          [SHARE_COMMAND]: {
            order: 0,
            menuItemFactory: () => ({ id: SHARE_COMMAND, type: MenuItemType.BUTTON, icon: ICON, title: 'Share…', tooltip: 'Share this workbook for live editing, manage share links, see who is connected' }),
          },
          [OPEN_SHARED_COMMAND]: {
            order: 1,
            menuItemFactory: () => ({ id: OPEN_SHARED_COMMAND, type: MenuItemType.BUTTON, icon: 'collab-open-shared-icon', title: 'Open Shared…', tooltip: 'Open a workbook shared on the collaboration server' }),
          },
        },
      },
    },
  })
  if (import.meta.env.DEV) {
    ;(window as unknown as { __collab?: unknown }).__collab = Object.assign(controller, { presence: () => presence.markup(), mentions })
  }
  return () => {
    setCollab(null)
    mentions.dispose()
    presence.dispose()
    disposables.forEach((d) => d.dispose())
    controller.dispose()
  }
}
