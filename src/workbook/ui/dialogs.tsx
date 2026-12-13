/**
 * The workbook dialogs, one per kind (a separate chunk, loaded the first time a dialog opens).
 */
import type { WorkbookServices } from '../services'
import { PaletteDialog, ShortcutsDialog } from './PaletteDialog'
import { AllowEditRangesDialog, PasswordDialog, ProtectSheetDialog, ProtectWorkbookDialog } from './ProtectionDialogs'
import { CellStylesDialog, NewCellStyleDialog, ThemesDialog } from './StylesDialogs'
import { CustomViewsDialog, SaveTemplateDialog, TemplatesDialog } from './TemplatesDialog'
import { RecoveryDialog, VersionsDialog } from './VersionsDialog'

export default function OpenDialog({ services }: { services: WorkbookServices }) {
  const { controller } = services
  const dialog = controller.dialog
  if (!dialog) return null
  // A new key per opening resets each dialog's state.
  const key = `${dialog.kind}-${controller.getVersion()}`
  switch (dialog.kind) {
    case 'cellStyles': return <CellStylesDialog key={key} services={services} />
    case 'newCellStyle': return <NewCellStyleDialog key={key} services={services} />
    case 'themes': return <ThemesDialog key={key} services={services} />
    case 'protectSheet': return <ProtectSheetDialog key={key} services={services} />
    case 'protectWorkbook': return <ProtectWorkbookDialog key={key} services={services} />
    case 'allowEditRanges': return <AllowEditRangesDialog key={key} services={services} />
    case 'password': return <PasswordDialog key={key} services={services} title={dialog.title} message={dialog.message} submit={dialog.submit} />
    case 'versions': return <VersionsDialog key={key} services={services} />
    case 'templates': return <TemplatesDialog key={key} services={services} />
    case 'saveTemplate': return <SaveTemplateDialog key={key} services={services} />
    case 'customViews': return <CustomViewsDialog key={key} services={services} />
    case 'palette': return <PaletteDialog key={key} services={services} />
    case 'shortcuts': return <ShortcutsDialog key={key} services={services} />
    case 'recovery': return <RecoveryDialog key={key} services={services} savedAt={dialog.savedAt} name={dialog.name} restore={dialog.restore} discard={dialog.discard} />
  }
}
