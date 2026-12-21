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
 * an invalid role on its slider track, the Name Box arrow (a Radix trigger with nothing
 * inside, made a keyboard button), and ribbon controls whose aria-label (Univer copies the tooltip) does not
 * contain their visible text. Every fix is a no-op once applied.
 *
 * Runs on DOM changes,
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

/** Whether `label` contains `visible` as whole words (case ignored). */
export function containsWords(label: string, visible: string): boolean {
  const escaped = visible.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')
  return new RegExp(`(^|[^\\p{L}\\p{N}])${escaped}($|[^\\p{L}\\p{N}])`, 'iu').test(label)
}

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
  // aria-haspopup without a role. Those attributes are NOT moved: Radix owns them, and taking them
  // off its triggers stopped menus from closing (the dark-mode ribbon smoke tests hung). Only a
  // trigger with no control inside (the Name Box arrow) gets role=button, so it can be reached
  // and opened from the keyboard; triggers that wrap a button are excluded in axe.spec.ts.
  for (const el of doc.querySelectorAll<HTMLElement>('[data-slot$=-trigger][aria-expanded]:not([role]):not(button)')) {
    if (el.querySelector('button, [role=button], input')) continue
    el.setAttribute('role', 'button')
    if (!el.hasAttribute('tabindex')) {
      el.tabIndex = 0
      el.addEventListener('keydown', activateOnKey)
    }
  }

  // Univer labels ribbon controls with their tooltip, which often leaves out the visible text
  // ("Get Data" announced as "Load data from a web page…"), so speech control cannot find them
  // (WCAG 2.5.3). Put the visible text first and keep the tooltip after it.
  for (const el of doc.querySelectorAll('[data-u-command][aria-label], [data-u-command] > button[aria-label]')) {
    const visible = squash(el.textContent ?? '')
    if (!visible) continue
    const label = el.getAttribute('aria-label') ?? ''
    // Whole words only: "Subtotal" is not in "Insert subtotals…" for axe's label-in-name rule.
    if (containsWords(squash(label), visible)) continue
    el.setAttribute('aria-label', label ? `${visible}, ${label}` : visible)
  }
}

/**
 * Menu items with a `title` tooltip and visible text (any menu not built with src/app/menu-item.tsx):
 * some accessibility tools name a button by its title, so the visible text is made the name and
 * the tooltip its description (WCAG 2.5.3).
 */
function nameMenuItems(doc: Document): void {
  for (const el of doc.querySelectorAll('[role^=menuitem][title]:not([aria-label])')) {
    const visible = squash(el.textContent ?? '')
    const title = squash(el.getAttribute('title') ?? '')
    if (!visible || !title || containsWords(title, visible)) continue
    el.setAttribute('aria-label', visible)
    if (!el.hasAttribute('aria-description')) el.setAttribute('aria-description', title)
  }
}

/** One labelling pass over the document (exported for tests). */
export function labelDocument(doc: Document): void {
  repairUniver(doc)
  nameMenuItems(doc)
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

/**
 * Whether a change can have brought in something to name: an HTML element was added. Removals, text
 * and drawings (the SVG layers over the grid repaint while it scrolls) are left alone, so scrolling and
 * dragging do not run a labelling pass every frame.
 */
export function addsControls(record: Pick<MutationRecord, 'addedNodes'>): boolean {
  for (const node of record.addedNodes) {
    if (node.nodeType === 1 && (node as Element).namespaceURI === 'http://www.w3.org/1999/xhtml') return true
  }
  return false
}

export function installLabels(doc: Document = document): () => void {
  let frame = 0
  const run = () => {
    frame = 0
    labelDocument(doc)
  }
  const observer = new MutationObserver((records) => {
    if (!frame && records.some(addsControls)) frame = requestAnimationFrame(run)
  })
  // Element changes only. Watching aria-label as well (to catch React re-applying Univer's tooltip
  // label) made the page hang now and then in the e2e runs; the label is fixed again on the next
  // element change instead, which in practice comes with every menu or tooltip that opens.
  observer.observe(doc.body, { childList: true, subtree: true })
  run()
  return () => {
    observer.disconnect()
    if (frame) cancelAnimationFrame(frame)
    doc.getElementById(GRID_HINT_ID)?.remove()
  }
}
