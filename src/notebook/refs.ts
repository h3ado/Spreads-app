/**
 * Notebook references follow the workbook's structure: the references a notebook keeps as
 * typed text (range and chart block references, formula blocks, and the `{{…}}` live values
 * in text and callout blocks) are rewritten by the reference mover (src/refs/mover.ts) when
 * rows or columns are inserted, removed or moved, cells are moved, a sheet is renamed or
 * deleted, or a table or table column is renamed. The store (store.ts) applies the result
 * in the same undo step as the change. Pure.
 *
 * Unqualified references mean the workbook's first sheet (resolve.ts), so the mover's
 * context is built with that sheet as home. A number format after ` | ` in a live value
 * is never touched (`h:mm` must not be read as rows).
 */
import { moveFormulaAll, type MoverContext, type RefChange } from '../refs/mover'
import { parseRef, splitFormat } from './markdown'
import { type Block, type Notebook, readBlock } from './model'

/** Every `{{…}}` live value in Markdown text after the changes. */
export function moveNotebookText(text: string, changes: readonly RefChange[], ctx: MoverContext): string {
  if (!text || !text.includes('{{')) return text
  return text.replace(/\{\{([\s\S]*?)\}\}/g, (whole, inner: string) => {
    if (parseRef(inner).formula === null) return whole
    const [body] = splitFormat(inner)
    const at = inner.indexOf(body)
    if (!body || at < 0) return whole
    const moved = moveFormulaAll(body, changes, ctx)
    return moved === body ? whole : `{{${inner.slice(0, at)}${moved}${inner.slice(at + body.length)}}}`
  })
}

/** One block after the changes (the same object when nothing in it moves). */
export function moveBlockRefs(block: Block, changes: readonly RefChange[], ctx: MoverContext): Block {
  const move = (text: string) => moveFormulaAll(text, changes, ctx)
  let patch: Partial<Block> | null = null
  switch (block.type) {
    case 'text':
    case 'callout': {
      const text = moveNotebookText(block.text, changes, ctx)
      if (text !== block.text) patch = { text }
      break
    }
    case 'formula': {
      const formula = move(block.formula)
      if (formula !== block.formula) patch = { formula }
      break
    }
    case 'range':
    case 'chart': {
      const ref = move(block.ref)
      if (ref !== block.ref) patch = { ref }
      break
    }
    default:
      break
  }
  return patch ? readBlock({ ...block, ...patch }) ?? block : block
}

/** A notebook after the changes (the same object when nothing in it moves). */
export function moveNotebookRefs(notebook: Notebook, changes: readonly RefChange[], ctx: MoverContext): Notebook {
  let changed = false
  const blocks = notebook.blocks.map((block) => {
    const next = moveBlockRefs(block, changes, ctx)
    if (next !== block) changed = true
    return next
  })
  return changed ? { ...notebook, blocks } : notebook
}
