import type { FUniver, IDisposable, Univer } from '@univerjs/presets'
import { IResourceManagerService, UniverInstanceType } from '@univerjs/presets'
import { EXTRAS_RESOURCE } from './xlsx/extras'

/**
 * Keeps the Excel settings this app has no feature for (protection hashes, kept
 * filter criteria, view and calculation flags...) inside the workbook snapshot, so
 * they survive Save/Open as .sheet and reach the next .xlsx export.
 *
 * Univer drops resources no plugin claims, so each one needs a hook, even one that
 * only stores the JSON as it came. Nothing here interprets the settings; the xlsx
 * converter (src/io/xlsx/extras.ts) reads and writes them.
 *
 * Print settings (SHEET_PRINT_SETTINGS_PLUGIN) used to be kept here too; they are
 * now owned and edited by the Print feature (src/print/store.ts).
 *
 * These settings are not edited in the app, so they never mark a document unsaved.
 */
export function installPrintSettings(engine: { univer: Univer; univerAPI: FUniver }): () => void {
  const resources = engine.univer.__getInjector().get(IResourceManagerService)
  const disposables: IDisposable[] = ([EXTRAS_RESOURCE] as const).map((pluginName) => {
    const store = new Map<string, unknown>()
    return resources.registerPluginResource<unknown>({
      pluginName,
      businesses: [UniverInstanceType.UNIVER_SHEET],
      toJson: (unitId) => (store.has(unitId) ? JSON.stringify(store.get(unitId)) : ''),
      parseJson: (json) => {
        try {
          return json ? JSON.parse(json) : null
        } catch {
          // A damaged entry loses only these settings, never the workbook.
          return null
        }
      },
      onLoad: (unitId, value) => {
        if (value !== null && value !== undefined) store.set(unitId, value)
      },
      onUnLoad: (unitId) => {
        store.delete(unitId)
      },
    })
  })
  return () => disposables.forEach((disposable) => disposable.dispose())
}
