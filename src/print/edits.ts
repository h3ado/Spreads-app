/** Settings changes behind the ribbon's Breaks and Scale to Fit menus. Pure. */
import type { PrintSettings } from './model'

/** Excel's Insert Page Break: above the active cell and left of it (only one of them in row 1 or column A). */
export function insertBreak(settings: PrintSettings, row: number, column: number): PrintSettings {
  const next = { ...settings }
  if (row > 0) next.rowBreaks = [...(settings.rowBreaks ?? []), row]
  if (column > 0) next.colBreaks = [...(settings.colBreaks ?? []), column]
  return next
}

/** Excel's Remove Page Break: the breaks along the active cell's top and left edges. */
export function removeBreak(settings: PrintSettings, row: number, column: number): PrintSettings {
  return {
    ...settings,
    rowBreaks: (settings.rowBreaks ?? []).filter((id) => id !== row),
    colBreaks: (settings.colBreaks ?? []).filter((id) => id !== column),
  }
}

/** Ribbon Width/Height: both Automatic turns "Fit to" off. */
export function fitTo(settings: PrintSettings, key: 'fitToWidth' | 'fitToHeight', pages: number): PrintSettings {
  const width = key === 'fitToWidth' ? pages : settings.fitToPage ? settings.fitToWidth ?? 1 : 0
  const height = key === 'fitToHeight' ? pages : settings.fitToPage ? settings.fitToHeight ?? 1 : 0
  if (!width && !height) return { ...settings, fitToPage: false, fitToWidth: undefined, fitToHeight: undefined }
  return { ...settings, fitToPage: true, fitToWidth: width, fitToHeight: height, scale: undefined }
}
