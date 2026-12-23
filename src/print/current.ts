/**
 * What the app shell (File menu, Export menu) can ask of the Print feature.
 * Set by `installPrint` while the grid runs; the shell reads it at click time.
 */
import type { PrintSettings } from './model'
import type { SheetViews } from './views'

export type PrintScope = 'sheet' | 'selection' | 'workbook'

export interface PrintActions {
  /** Opens Print Preview / Page Setup. `pdf` makes "Export PDF" the main button. */
  open(mode?: 'print' | 'pdf', tab?: PageSetupTab): void
  /** A sheet's print settings (an empty object when it has none). */
  settings?(unitId: string, sheetId: string): PrintSettings
  /** The sheets' views: Normal, Page Break Preview, Page Layout, and its ruler. */
  views: SheetViews
}

export type PageSetupTab = 'page' | 'margins' | 'headerFooter' | 'sheet'

let current: PrintActions | null = null

export function getPrintActions(): PrintActions | null {
  return current
}

export function setPrintActions(actions: PrintActions | null): void {
  current = actions
}
