/**
 * Applies the Customise panel's layout switches (src/app/ui-settings.ts) to Univer, live:
 * the formula bar and the footer's sheet tabs and status bar through the sheets UI config
 * (Univer's footer and formula bar components read it on every render), and the ribbon style
 * through the UI config's ribbon type plus, for the Excel style, the menu overrides that lay
 * out its large and small buttons (src/univer/ribbon-layout.ts).
 */
import type { IDisposable, Injector } from '@univerjs/presets'
import { IConfigService } from '@univerjs/presets'
import { IMenuManagerService } from '@univerjs/preset-sheets-core'
import { getUiSettings, onUiSettings, type RibbonStyle, type UiSettings } from '../app/ui-settings'
import { dynamicRibbonVersion, excelMenuConfig, type MenuItemOverride, onDynamicRibbonChange, ribbonTabs } from '../univer/ribbon-layout'
import { installRibbonLayoutCss } from '../univer/ribbon-style'
import { installRibbonFit } from '../univer/ribbon-fit-dom'

const SHEETS_UI_CONFIG = 'sheets-ui.config'
const UI_CONFIG = 'ui.config'
const MENU_CONFIG = 'menu'

/** Univer's ribbon type for each style. */
export function ribbonTypeFor(style: RibbonStyle): 'grid' | 'classic' | 'collapsed' {
  return style === 'excel' ? 'grid' : style === 'compact' ? 'collapsed' : 'classic'
}

let excelConfig: { version: number; config: Record<string, MenuItemOverride> } | null = null
/** Every key the Excel overrides ever had (groups added at run time come and go). */
const excelKeys = new Set<string>()
/** The menu overrides a style needs (only the Excel style has any), including groups added at run time (plugins). */
export function menuConfigFor(style: RibbonStyle): Record<string, MenuItemOverride> {
  if (style !== 'excel') return {}
  if (excelConfig?.version !== dynamicRibbonVersion()) {
    excelConfig = { version: dynamicRibbonVersion(), config: excelMenuConfig(ribbonTabs()) }
    for (const key of Object.keys(excelConfig.config)) excelKeys.add(key)
  }
  return excelConfig.config
}

/** The menu config with the Excel overrides swapped in or out; anything else in it is kept. */
export function menuConfigWith(current: Record<string, unknown> | undefined, style: RibbonStyle): Record<string, unknown> {
  menuConfigFor('excel')
  const base = Object.fromEntries(Object.entries(current ?? {}).filter(([key]) => !excelKeys.has(key)))
  return { ...base, ...menuConfigFor(style) }
}

/** The sheets UI config for these settings (new objects, merged over the current config). */
export function sheetsUiConfig(current: Record<string, unknown> | undefined, settings: Pick<UiSettings, 'formulaBar' | 'sheetTabs' | 'statusBar'>): Record<string, unknown> {
  const footer = current?.footer && typeof current.footer === 'object' ? (current.footer as Record<string, unknown>) : {}
  return {
    ...current,
    formulaBar: settings.formulaBar,
    footer: { ...footer, sheetBar: settings.sheetTabs, statisticBar: settings.statusBar, menus: settings.statusBar, zoomSlider: settings.statusBar },
  }
}

/** Marks the page with the ribbon style, for CSS that differs between them (ribbon-excel.css). */
function markStyle(style: RibbonStyle): void {
  if (typeof document !== 'undefined') document.documentElement.dataset.ribbon = style
}

export function installUiPrefs(injector: Injector): IDisposable {
  const config = injector.get(IConfigService)
  const menus = injector.get(IMenuManagerService)
  const removeLayoutCss = installRibbonLayoutCss()
  // Excel style: groups that do not fit shrink and collapse (src/univer/ribbon-fit.ts).
  const removeFit = installRibbonFit()
  let lastFrame: string | null = null
  const apply = (settings: UiSettings) => {
    const frame = JSON.stringify([settings.formulaBar, settings.sheetTabs, settings.statusBar])
    if (frame !== lastFrame) {
      // At start-up with the defaults there is nothing to change: leave Univer's config as it set it.
      const isDefault = lastFrame === null && settings.formulaBar && settings.sheetTabs && settings.statusBar
      lastFrame = frame
      if (!isDefault) config.setConfig(SHEETS_UI_CONFIG, sheetsUiConfig(config.getConfig(SHEETS_UI_CONFIG), settings))
    }

    // The ribbon style: src/univer/setup.ts already creates Univer with the stored style, so at
    // start-up this changes nothing; afterwards it swaps the menu overrides and the ribbon type.
    const style = settings.ribbonStyle
    markStyle(style)
    const currentMenu = config.getConfig<Record<string, unknown>>(MENU_CONFIG)
    const nextMenu = menuConfigWith(currentMenu, style)
    if (JSON.stringify(nextMenu) !== JSON.stringify(currentMenu ?? {})) {
      config.setConfig(MENU_CONFIG, nextMenu)
      // An empty merge: Univer rebuilds the ribbon from the new overrides.
      menus.updateMenuConfig({})
    }
    const ui = config.getConfig<Record<string, unknown>>(UI_CONFIG) ?? {}
    const type = ribbonTypeFor(style)
    if ((ui.ribbonType ?? 'classic') !== type) config.setConfig(UI_CONFIG, { ...ui, ribbonType: type })
  }
  apply(getUiSettings())
  const off = onUiSettings((next) => apply(next))
  // Plugins add and remove ribbon groups while the app runs: their buttons need overrides too.
  const offDynamic = onDynamicRibbonChange(() => apply(getUiSettings()))
  return {
    dispose: () => {
      off()
      offDynamic()
      removeLayoutCss()
      removeFit()
    },
  }
}
