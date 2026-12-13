/**
 * Accessible names for the few Univer controls that render without one (Univer's
 * React UI is not ours to edit), and the grid's role and name.
 *
 * The grid is a canvas; keyboard focus sits on Univer's hidden content-editable
 * (`__editor___INTERNAL_EDITOR__DOCS_NORMAL`) that receives typing. That element
 * gets role="application" with a name and a description of the keys: a grid role
 * would promise rows and cells the canvas does not have (VoiceOver would announce
 * "table, 0 rows"), while an application lets every key through to the grid and
 * is announced once by name. The cell under the cursor is spoken through the live
 * region (live.ts) instead.
 *
 * Runs on DOM changes, at most once per animation frame.
 */

const GRID_EDITOR_ID = '__editor___INTERNAL_EDITOR__DOCS_NORMAL'
export const GRID_HINT_ID = 'sa-grid-keys-hint'
const GRID_HINT = 'Arrow keys move between cells; type to replace a cell, F2 to edit it, Enter to confirm. F6 moves between the ribbon, formula bar, grid, sheet tabs and open panels. Ctrl+Shift+P opens the command palette.'

/** Fixed names, by a selector for the unnamed elements and their position among its matches. */
const NAMES: Array<[string, string[]]> = [
  ['[data-u-comp=defined-name] input', ['Name Box']],
  // The sheet bar's "+" and the list of all sheets.
  ['button[data-u-comp=sheet-bar-append-button]', ['Add sheet', 'All sheets']],
]

function hasName(el: Element): boolean {
  if (el.getAttribute('aria-label')?.trim() || el.getAttribute('aria-labelledby')) return true
  if ((el as HTMLInputElement).labels?.length) return true
  if (el.tagName === 'INPUT' || el.tagName === 'SELECT' || el.tagName === 'TEXTAREA') return false
  return !!el.textContent?.trim()
}

/** One labelling pass over the document (exported for tests). */
export function labelDocument(doc: Document): void {
  for (const [selector, names] of NAMES) {
    doc.querySelectorAll(selector).forEach((el, i) => {
      const name = names[Math.min(i, names.length - 1)]
      if (!hasName(el)) el.setAttribute('aria-label', name)
    })
  }
  // Any other button left without a name gets its tooltip text, which Univer puts in `title` on some.
  for (const el of doc.querySelectorAll('button:not([aria-label]), [role=button]:not([aria-label])')) {
    if (hasName(el)) continue
    const title = el.getAttribute('title') ?? el.closest('[title]')?.getAttribute('title')
    if (title) el.setAttribute('aria-label', title)
  }
  const editor = doc.getElementById(GRID_EDITOR_ID)
  if (editor && editor.getAttribute('role') !== 'application') {
    editor.setAttribute('role', 'application')
    editor.setAttribute('aria-label', 'Sheet grid')
    editor.setAttribute('aria-describedby', GRID_HINT_ID)
  }
  if (!doc.getElementById(GRID_HINT_ID)) {
    const hint = doc.createElement('div')
    hint.id = GRID_HINT_ID
    hint.className = 'sa-visually-hidden'
    hint.textContent = GRID_HINT
    doc.body.appendChild(hint)
  }
}

export function installLabels(doc: Document = document): () => void {
  let frame = 0
  const run = () => {
    frame = 0
    labelDocument(doc)
  }
  const observer = new MutationObserver(() => {
    if (!frame) frame = requestAnimationFrame(run)
  })
  observer.observe(doc.body, { childList: true, subtree: true })
  run()
  return () => {
    observer.disconnect()
    if (frame) cancelAnimationFrame(frame)
    doc.getElementById(GRID_HINT_ID)?.remove()
  }
}
