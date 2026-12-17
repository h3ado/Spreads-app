/**
 * What the app shell (app bar, desktop menu) can ask of the workbook-management feature. Set by
 * `installWorkbook` while the grid runs; kept apart from `./index` so the shell does not load the
 * feature's code before the grid starts.
 */
import type { PaletteItem } from './palette'

export interface WorkbookActions {
  openTemplates(): void
  openVersions(): void
  openPalette(): void
  /** Help › Keyboard Shortcuts (the desktop shell's Help menu sends 'shortcuts'). */
  openShortcuts(): void
  /** The command palette's list (the desktop shell builds its menu bar from it). */
  paletteItems(): PaletteItem[]
}

let current: WorkbookActions | null = null

/** What the app bar can ask of this feature (null before the grid starts). */
export function getWorkbookActions(): WorkbookActions | null {
  return current
}

export function setWorkbookActions(actions: WorkbookActions | null): void {
  current = actions
}
