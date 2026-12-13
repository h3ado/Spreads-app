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
 * It also repairs Univer markup that breaks ARIA rules (axe-core, tests/e2e/flows/axe.spec.ts):
 * an invalid role on its slider track, `aria-expanded` on Radix triggers rendered as plain
 * div/a wrappers, and ribbon controls whose aria-label (Univer copies the tooltip) does not
 * contain their visible text. Every fix is a no-op once applied.
 *
 * Runs on DOM changes (and on aria-label / aria-expanded changes, which React re-applies),
 * at most once per animation frame.
 */

const GRID_EDITOR_ID = '__editor___INTERNAL_EDITOR__DOCS_NORMAL'
export const GRID_HINT_ID = 'sa-grid-keys-hint'
const GRID_HINT = 'Arrow keys move between cells; type to replace a cell, F2 to edit it, Enter to confirm. F6 moves between the ribbon, formula bar, grid, sheet tabs and open panels. Ctrl+Shift+P opens the command palette.'

/** Fixed names, by a selector for the unnamed elements and their position among its matches. */
const NAMES: Array<[string, string[]]> = [
  ['[data-u-comp=defined-name] input', ['Name Box']],
  // The sheet bar's "+" and the list of all sheets.
  ['button[data-u-comp=sheet-bar-append-button]', ['Add sheet', 'All sheets']],
  // The Name Box's arrow that lists defined names (an <a> without href; made a button below).
  ['[data-u-comp=defined-name] > a[data-slot=popover-trigger]', ['Defined names']],
]

function hasName(el: Element): boolean {
  if (el.getAttribute('aria-label')?.trim() || el.getAttribute('aria-labelledby')) return true
  if ((el as HTMLInputElement).labels?.length) return true
  if (el.tagName === 'INPUT' || el.tagName === 'SELECT' || el.tagName === 'TEXTAREA') return false
  return !!el.textContent?.trim()
}

const squash = (text: string) => text.replace(/\s+/g, ' ').trim()

/** Enter or Space on a trigger made keyboard-reachable here opens it, as on a real button. */
function activateOnKey(event: KeyboardEvent): void {
  if (event.key !== 'Enter' && event.key !== ' ') return
  event.preventDefault()
  ;(event.currentTarget as HTMLElement).click()
}

/** Fixes Univer markup that breaks ARIA rules; each fix is a no-op once applied. */
function repairUniver(doc: Document): void {
  // Univer's slider (zoom in the status bar) gives its track role="track", which is not an ARIA role.
  for (const el of doc.querySelectorAll('[role=track]')) el.removeAttribute('role')

  // Radix menu/popover triggers rendered onto a plain div or a (asChild) carry aria-expanded and
  // aria-haspopup, which an element without a role may not have. Move them onto the real button
  // inside (font, font size, number format, borders, all sheets); a trigger with nothing inside
  // (the Name Box arrow) becomes a keyboard-reachable button itself.
  for (const el of doc.querySelectorAll<HTMLElement>('[data-slot$=-trigger][aria-expanded]:not([role]):not(button)')) {
    const inner = el.querySelector('button, [role=button]')
    if (inner) {
      inner.setAttribute('aria-haspopup', el.getAttribute('aria-haspopup') || 'true')
      inner.setAttribute('aria-expanded', el.getAttribute('aria-expanded') ?? 'false')
      el.removeAttribute('aria-expanded')
      el.removeAttribute('aria-haspopup')
    } else {
      el.setAttribute('role', 'button')
      if (!el.hasAttribute('tabindex')) {
        el.tabIndex = 0
        el.addEventListener('keydown', activateOnKey)
      }
    }
  }

  // Univer labels ribbon controls with their tooltip, which often leaves out the visible text
  // ("Get Data" announced as "Load data from a web page…"), so speech control cannot find them
  // (WCAG 2.5.3). Put the visible text first and keep the tooltip after it.
  for (const el of doc.querySelectorAll('[data-u-command][aria-label], [data-u-command] > button[aria-label]')) {
    const visible = squash(el.textContent ?? '')
    if (!visible) continue
    const label = el.getAttribute('aria-label') ?? ''
    if (squash(label).toLowerCase().includes(visible.toLowerCase())) continue
    el.setAttribute('aria-label', label ? `${visible}, ${label}` : visible)
  }
}

/** One labelling pass over the document (exported for tests). */
export function labelDocument(doc: Document): void {
  repairUniver(doc)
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
  // aria-label / aria-expanded too: React re-applies Univer's own values when a tooltip changes
  // or a menu opens, and repairUniver() fixes them again (a no-op when nothing needs fixing).
  observer.observe(doc.body, { childList: true, subtree: true, attributes: true, attributeFilter: ['aria-label', 'aria-expanded'] })
  run()
  return () => {
    observer.disconnect()
    if (frame) cancelAnimationFrame(frame)
    doc.getElementById(GRID_HINT_ID)?.remove()
  }
}
