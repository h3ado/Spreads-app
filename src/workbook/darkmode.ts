/**
 * Applies the app's colour scheme (src/app/theme.ts) to everything that draws:
 * the page's CSS variables, Univer's own UI and grid chrome (its dark mode
 * keeps cell fill colours as authored), and the charts.
 */
import type { FUniver, IDisposable } from '@univerjs/presets'
import { applyDocumentScheme, onColorSchemeChange } from '../app/theme'
import { getController as getChartController } from '../charts/current'

export function installColorScheme(api: FUniver): IDisposable {
  const apply = () => {
    const scheme = applyDocumentScheme()
    try {
      if (api.isDarkMode() !== (scheme === 'dark')) api.toggleDarkMode(scheme === 'dark')
    } catch {
      // A grid being torn down: nothing to switch.
    }
    getChartController()?.setTheme(scheme)
  }
  apply()
  return { dispose: onColorSchemeChange(apply) }
}
