/**
 * Finance › Model › Model ▾ › Recognise Model Structure… (README.md in this folder).
 *
 * Eager (tiny): the command and the menu item. The detector, the review dialog and the writer are
 * a lazy chunk loaded when the command first runs.
 *
 * @returns a function that removes everything this installed.
 */
import { IMenuManagerService, MenuItemType } from '@univerjs/preset-sheets-core'
import type { FUniver, IDisposable, Univer } from '@univerjs/presets'
import { CommandType, ICommandService } from '@univerjs/presets'
import { testHooks } from '../../app/test-hooks'

export const RECOGNISE_COMMANDS = {
  menu: 'finance.menu.model',
  open: 'finance.recognise-model',
} as const

type Controller = import('./ui/RecogniseDialog').RecogniseController

export function installRecognise(engine: { univer: Univer; univerAPI: FUniver }): () => void {
  const { univerAPI } = engine
  const injector = engine.univer.__getInjector()
  const disposables: IDisposable[] = []
  let disposed = false
  let controller: Controller | null = null
  let loading: Promise<Controller | null> | null = null
  const load = (): Promise<Controller | null> => {
    loading ??= import('./ui/RecogniseDialog').then((module) => {
      if (!disposed) controller = new module.RecogniseController(univerAPI)
      return controller
    })
    return loading
  }
  const say = (error: unknown) => univerAPI.showMessage({ content: error instanceof Error ? error.message : String(error), type: 'error' as never, duration: 6000 })
  disposables.push(injector.get(ICommandService).registerCommand({ id: RECOGNISE_COMMANDS.open, type: CommandType.COMMAND, handler: () => (void load().then((c) => c?.open()).catch(say), true) }))
  injector.get(IMenuManagerService).mergeMenu({
    ribbon: {
      'ribbon.finance': {
        'ribbon.finance.audit': {
          [RECOGNISE_COMMANDS.menu]: {
            order: 2,
            menuItemFactory: () => ({ id: RECOGNISE_COMMANDS.menu, type: MenuItemType.SUBITEMS, title: 'Model', tooltip: 'Work with a model built elsewhere (opened from Excel)', icon: 'finance-icon-build' }),
            [RECOGNISE_COMMANDS.open]: {
              order: 0,
              menuItemFactory: () => ({ id: RECOGNISE_COMMANDS.open, type: MenuItemType.BUTTON, title: 'Recognise Model Structure…', tooltip: 'Find the timeline, inputs, statement blocks and outputs of a model opened from Excel, review them, and register them (names MDL_…) so Check Model, scenarios and variance work on it' }),
            },
          },
        },
      },
    },
  })
  if (testHooks()) {
    ;(window as unknown as { __recognise?: unknown }).__recognise = { controller: load }
  }
  return () => {
    disposed = true
    controller?.dispose()
    controller = null
    disposables.forEach((d) => d.dispose())
    if (testHooks()) delete (window as unknown as { __recognise?: unknown }).__recognise
  }
}
