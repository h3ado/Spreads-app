/**
 * Applies the Customise panel's layout switches (src/app/ui-settings.ts) to Univer, live:
 * the formula bar and the footer's sheet tabs and status bar through the sheets UI config
 * (Univer's footer and formula bar components read it on every render), and the compact
 * ribbon through the UI config's ribbon type ('collapsed' instead of 'classic').
 */
import type { IDisposable, Injector } from '@univerjs/presets'
import { IConfigService } from '@univerjs/presets'
import { getUiSettings, onUiSettings, type UiSettings } from '../app/ui-settings'

const SHEETS_UI_CONFIG = 'sheets-ui.config'
const UI_CONFIG = 'ui.config'

/** The sheets UI config for these settings (new objects, merged over the current config). */
export function sheetsUiConfig(current: Record<string, unknown> | undefined, settings: Pick<UiSettings, 'formulaBar' | 'sheetTabs' | 'statusBar'>): Record<string, unknown> {
  const footer = current?.footer && typeof current.footer === 'object' ? (current.footer as Record<string, unknown>) : {}
  return {
    ...current,
    formulaBar: settings.formulaBar,
    footer: { ...footer, sheetBar: settings.sheetTabs, statisticBar: settings.statusBar, menus: settings.statusBar, zoomSlider: settings.statusBar },
  }
}

export function installUiPrefs(injector: Injector): IDisposable {
  const config = injector.get(IConfigService)
  let last: string | null = null
  const apply = (settings: UiSettings) => {
    const key = JSON.stringify([settings.formulaBar, settings.sheetTabs, settings.statusBar, settings.compactRibbon])
    if (key === last) return
    // At start-up with the defaults there is nothing to change: leave Univer's config as it set it.
    const isDefault = last === null && settings.formulaBar && settings.sheetTabs && settings.statusBar && !settings.compactRibbon
    last = key
    if (isDefault) return
    config.setConfig(SHEETS_UI_CONFIG, sheetsUiConfig(config.getConfig(SHEETS_UI_CONFIG), settings))
    const ui = config.getConfig<Record<string, unknown>>(UI_CONFIG) ?? {}
    config.setConfig(UI_CONFIG, { ...ui, ribbonType: settings.compactRibbon ? 'collapsed' : 'classic' })
  }
  apply(getUiSettings())
  return { dispose: onUiSettings((next) => apply(next)) }
}
