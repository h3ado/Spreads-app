import type { FUniver, Univer } from '@univerjs/presets'

/**
 * Extension point for charts. Called once on the UI thread after the grid starts.
 * Workbooks are replaced when the user opens a file or starts a new one, so
 * anything installed here must follow the active workbook rather than capture it.
 *
 * @returns a function that removes everything this installed.
 */
export function installCharts(_engine: { univer: Univer; univerAPI: FUniver }): () => void {
  return () => {}
}
