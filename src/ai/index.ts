import type { FUniver, Univer } from '@univerjs/presets'

/**
 * AI assistant: a Claude side panel that reads and edits the workbook with the
 * user's approval, plus the =AI() cell function's UI-thread side.
 * Called once on the UI thread after the grid starts. Workbooks are replaced when the
 * user opens a file or starts a new one, so anything installed here must follow the
 * active workbook rather than capture it.
 *
 * @returns a function that removes everything this installed.
 */
export function installAi(_engine: { univer: Univer; univerAPI: FUniver }): () => void {
  return () => {}
}
