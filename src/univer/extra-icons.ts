/**
 * The app's own ribbon icon keys (the data-sheet buttons, Print to PDF, Suggestions, the
 * dashboard's Unmark Input, Report a Problem and Error Log, the Review comment and cell-lock
 * buttons, Data Selector, Totals Row, Open Shared…) are drawn by the icon kit (src/icons,
 * art-tabs-b.ts), as are Univer's own keys. Menu items name these keys; Univer's IconManager
 * answers with the kit's drawing.
 *
 * Installed once from setup.ts.
 */
import type { FUniver, Univer } from '@univerjs/presets'
import { IconManager } from '@univerjs/preset-sheets-core'
import { installIconKit } from '../icons'

export function installExtraIcons({ univer }: { univer: Univer; univerAPI: FUniver }): () => void {
  // The icon kit (src/icons) answers first for every key it draws, Univer's own included.
  return installIconKit(univer.__getInjector().get(IconManager))
}
