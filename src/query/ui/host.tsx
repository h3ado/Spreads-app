/**
 * Mounts the Query Editor over the app (its own React root, like the compare
 * dialog). Loaded on first use.
 */
import { createRoot, type Root } from 'react-dom/client'
import type { QueryController } from '../controller'
import { QueryEditor } from '../editor'
import type { Query, StepType } from '../model'
import { CombineDialog } from './CombineDialog'
import { QueryEditorView } from './QueryEditor'
import './query.css'

let root: Root | null = null
let element: HTMLElement | null = null
let current: QueryEditor | null = null

function ensureRoot(): Root {
  if (!root) {
    element = document.createElement('div')
    element.className = 'qe-host'
    document.body.appendChild(element)
    root = createRoot(element)
  }
  return root
}

/** Opens the editor on a draft; with `form`, that step's settings form opens over it at once. */
export function openEditor(controller: QueryController, draft: Query, isNew: boolean, form?: StepType): QueryEditor {
  if (current && !current.closed) {
    if (current.canUndo() && !window.confirm(`Discard the unsaved changes to "${current.state.draft.name}"?`)) return current
    current.closed = true
  }
  const root = ensureRoot()
  const editor = new QueryEditor(controller, draft, isNew, () => {
    if (current === editor) {
      current = null
      root?.render(null)
    }
  })
  current = editor
  if (form) editor.openForm({ type: form })
  root.render(<QueryEditorView key={draft.id + Date.now()} editor={editor} />)
  return editor
}

/** Data › Get Data › Merge Queries… / Append Queries…: pick the first table (the editor opens next). */
export function openCombine(controller: QueryController, kind: 'merge' | 'append'): void {
  if (current && !current.closed) return
  const root = ensureRoot()
  root.render(<CombineDialog key={Date.now()} controller={controller} kind={kind} onClose={() => {
    if (!current || current.closed) root.render(null)
  }} />)
}

/** The open editor, for tests and the console. */
export function currentEditor(): QueryEditor | null {
  return current
}

export function disposeEditorHost(): void {
  current?.close()
  root?.unmount()
  element?.remove()
  root = null
  element = null
}
