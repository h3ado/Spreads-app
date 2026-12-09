/** Chart theme settings: light (default), dark, or following the operating system. */
import type { ChartTheme } from './options/common'

export type ChartThemeSetting = ChartTheme | 'system'

/** The mode for a theme setting, given whether the OS asks for dark (`prefers-color-scheme`). */
export function resolveTheme(setting: ChartThemeSetting, osDark: boolean): ChartTheme {
  return setting === 'system' ? (osDark ? 'dark' : 'light') : setting
}
