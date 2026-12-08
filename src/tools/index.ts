import type { FUniver, Univer } from '@univerjs/presets'

/**
 * Data tools: Remove Duplicates, Text to Columns, Flash Fill, grouping and outline, Subtotals, Advanced Filter, Consolidate, extra sorting.
 * Called once on the UI thread after the grid starts. Workbooks are replaced when the
 * user opens a file or starts a new one, so anything installed here must follow the
 * active workbook rather than capture it.
 *
 * @returns a function that removes everything this installed.
 */
export function installDataTools(_engine: { univer: Univer; univerAPI: FUniver }): () => void {
  return () => {}
}
