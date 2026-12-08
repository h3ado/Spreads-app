import type { FUniver, Univer } from '@univerjs/presets'

/**
 * Big data and pivot tables: DuckDB-backed data tables, the pivot builder, slicers and =SQL().
 * Called once on the UI thread after the grid starts. Workbooks are replaced when the
 * user opens a file or starts a new one, so anything installed here must follow the
 * active workbook rather than capture it.
 *
 * @returns a function that removes everything this installed.
 */
export function installData(_engine: { univer: Univer; univerAPI: FUniver }): () => void {
  return () => {}
}
