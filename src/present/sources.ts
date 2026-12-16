/**
 * What presentation output can export besides the selection: notebooks, which
 * live in their own lazy chunk. `installNotebook` registers this while the grid
 * runs; Export › PowerPoint/Word lists them and asks for a snapshot on demand.
 */
import type { NotebookSnapshot } from '../notebook/export'

export interface NotebookSource {
  list(): Array<{ id: string; title: string }>
  /** Current values of a notebook (loads the notebook chunk if needed). */
  snapshot(notebookId: string): Promise<NotebookSnapshot | null>
}

let notebooks: NotebookSource | null = null

export function setNotebookSource(source: NotebookSource | null): void {
  notebooks = source
}

export function getNotebookSource(): NotebookSource | null {
  return notebooks
}

/** What other parts of the app (app bar Export menu, chart menu, notebook export) can ask of presentation output. */
export interface PresentActions {
  openExport(kind: 'pptx' | 'docx', initial?: { type: 'chart' | 'notebook'; id: string }): void
  copyChartPicture(chartId: string): Promise<void>
  exportNotebook(kind: 'pptx' | 'docx', snapshot: () => Promise<NotebookSnapshot | null>): Promise<string | null>
  openBoardPack(format: 'pdf' | 'docx', snapshot: () => Promise<NotebookSnapshot | null>, defaults: { title: string; company: string }): void
}

let actions: PresentActions | null = null

export function setPresentActions(value: PresentActions | null): void {
  actions = value
}

export function getPresentActions(): PresentActions | null {
  return actions
}
