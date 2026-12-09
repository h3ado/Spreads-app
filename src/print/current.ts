/**
 * What the app shell (File menu, Export menu) can ask of the Print feature.
 * Set by `installPrint` while the grid runs; the shell reads it at click time.
 */
export type PrintScope = 'sheet' | 'selection' | 'workbook'

export interface PrintActions {
  /** Opens Print Preview / Page Setup. `pdf` makes "Export PDF" the main button. */
  open(mode?: 'print' | 'pdf', tab?: PageSetupTab): void
}

export type PageSetupTab = 'page' | 'margins' | 'headerFooter' | 'sheet'

let current: PrintActions | null = null

export function getPrintActions(): PrintActions | null {
  return current
}

export function setPrintActions(actions: PrintActions | null): void {
  current = actions
}
