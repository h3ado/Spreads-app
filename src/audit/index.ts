import type { FUniver, Univer } from '@univerjs/presets'

/**
 * Formula auditing: trace precedents and dependents, Evaluate Formula, Watch Window,
 * error checking, Show Formulas, Name Manager and calculation options.
 * Called once on the UI thread after the grid starts. Workbooks are replaced when the
 * user opens a file or starts a new one, so anything installed here must follow the
 * active workbook rather than capture it.
 *
 * @returns a function that removes everything this installed.
 */
export function installAudit(_engine: { univer: Univer; univerAPI: FUniver }): () => void {
  return () => {}
}
