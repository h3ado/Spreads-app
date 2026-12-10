/** Everything the workbook dialogs work with; built once by installWorkbook. */
import type { WorkbookController } from './controller'
import type { PaletteItem } from './palette'
import type { ProtectionFeature } from './protection/feature'
import type { ShortcutEntry, ShortcutStatus } from './shortcuts'
import type { CellStylesFeature } from './styles/feature'
import type { ThemeFeature } from './themes/feature'
import type { VersionsFeature } from './versions/feature'
import type { CustomViewsFeature } from './views/feature'

export interface WorkbookServices {
  controller: WorkbookController
  styles: CellStylesFeature
  themes: ThemeFeature
  protection: ProtectionFeature
  views: CustomViewsFeature
  versions: VersionsFeature
  /** Applies a named style to the selection (one undo step, checked by sheet protection). */
  applyStyle(name: string): void
  /** All palette entries for the current state. */
  paletteItems(): PaletteItem[]
  /** The shortcut table with each key's status. */
  shortcutRows(): Array<ShortcutEntry & { status: ShortcutStatus }>
  /** Recently opened documents with saved versions. */
  recentDocuments(): Promise<Array<{ name: string; savedAt: number; id: string }>>
}
