/**
 * Collapsing ribbon groups on the page (Excel ribbon style only; the decision and the CSS are
 * pure, in src/univer/ribbon-fit.ts).
 *
 * How it stays out of Univer's way: every state is CSS keyed by group key in one style element,
 * never classes on Univer's elements, because Univer's grid ribbon re-creates all its group
 * elements whenever the number it shows changes (it measures them in a layout effect right
 * then): the new elements must already have the chosen widths, or the two measurements would
 * chase each other. A collapsed group's own buttons are never moved or copied: its grid of
 * buttons is hidden in place, and when the group's button is pressed the same grid is shown as a
 * fixed-position popover under it, so Univer's handlers, dropdowns and re-renders keep working.
 * The group button is a plain element of ours, put back whenever Univer re-creates the group.
 *
 * Re-checked on toolbar resizes (ResizeObserver, one per animation frame), on changes inside the
 * ribbon (tab switch, run-time groups, buttons shown or hidden), and on theme, zoom or font
 * changes (which clear the width cache). Widths are measured once per state per group and cached
 * (by density bucket), and verified against what the page shows on each check; while every
 * group fits whole nothing is measured at all. `VITE_RIBBON_FIT=off` turns it off.
 */
import { FIT_HYSTERESIS, FIT_STATES, type FitDecision, type FitGroup, type FitOpen, type FitState, FitWidthCache, TAB_PRIORITIES, decideFit, fitCss, measureGroupWidths, shrinkOrder } from './ribbon-fit'
import { onDynamicRibbonChange, type RibbonGroupSpec, ribbonTabs } from './ribbon-layout'
import { iconDom } from '../icons'

const STYLE_ID = 'sa-ribbon-fit'
const TOOLBAR = '[data-u-comp=ribbon-grid-toolbar]'
const GROUP = '[data-u-comp=ribbon-grid-group][data-group-key]'
const GRID = '[data-testid=ribbon-grid-group-grid]'
const BUTTON_CLASS = 'sa-fit-button'

export interface RibbonFitInfo {
  tab: string | null
  available: number
  states: Record<string, FitState>
  steps: number
  fits: boolean
  open: string | null
  measurements: number
}

let current: RibbonFitController | null = null

/** For tests and the console (`window.__ribbonFit` in dev builds). */
export function ribbonFitInfo(): RibbonFitInfo | null {
  return current?.info() ?? null
}

class RibbonFitController {
  private readonly doc: Document
  private readonly style: HTMLStyleElement
  private readonly cache = new FitWidthCache()
  private css = ''
  private frame = 0
  private toolbar: HTMLElement | null = null
  private observed: Element | null = null
  private readonly resize: ResizeObserver
  private readonly mutations: MutationObserver
  private readonly rootAttrs: MutationObserver
  private bodyWatch: MutationObserver | null = null
  private tab: string | null = null
  private keys = ''
  private decision: FitDecision | null = null
  private available = 0
  private measurements = 0
  private openState: FitOpen | null = null
  private readonly buttons = new Map<string, HTMLButtonElement>()
  private readonly disposers: Array<() => void> = []

  constructor(doc: Document) {
    this.doc = doc
    this.style = doc.createElement('style')
    this.style.id = STYLE_ID
    doc.head.appendChild(this.style)
    this.resize = new ResizeObserver(() => this.schedule())
    // A tab switch is fitted at once (before the frame is drawn), other changes on the next frame.
    this.mutations = new MutationObserver(() => {
      const toolbar = this.toolbar
      // Univer builds a new toolbar element for every tab: when the one we knew is gone and its
      // successor is in the page, fit that one now. Waiting a frame showed the tab unfitted first
      // (every group at full width, then a jump as groups collapsed).
      const replaced = !toolbar?.isConnected && !!this.doc.querySelector(TOOLBAR)
      if (replaced || (toolbar?.isConnected && this.keys && groupKeys(toolbar) !== this.keys)) this.update()
      else this.schedule()
    })
    // Theme, accent, variant or ribbon style: widths may change.
    this.rootAttrs = new MutationObserver(() => {
      this.cache.clear()
      this.schedule()
    })
    this.rootAttrs.observe(doc.documentElement, { attributes: true, attributeFilter: ['data-theme', 'data-variant', 'data-ribbon', 'data-layout', 'style'] })
    const fonts = (doc as Document & { fonts?: FontFaceSet }).fonts
    const onFonts = () => {
      this.cache.clear()
      this.schedule()
    }
    fonts?.addEventListener?.('loadingdone', onFonts)
    this.disposers.push(() => fonts?.removeEventListener?.('loadingdone', onFonts))
    this.disposers.push(onDynamicRibbonChange(() => this.schedule()))
    const view = doc.defaultView
    if (view) {
      // Page zoom changes devicePixelRatio (and with it text widths).
      let media: MediaQueryList | null = null
      const watchZoom = () => {
        media?.removeEventListener('change', onZoom)
        media = view.matchMedia(`(resolution: ${view.devicePixelRatio}dppx)`)
        media.addEventListener('change', onZoom)
      }
      const onZoom = () => {
        this.cache.clear()
        watchZoom()
        this.schedule()
      }
      watchZoom()
      this.disposers.push(() => media?.removeEventListener('change', onZoom))
    }
    this.onPointerDown = this.onPointerDown.bind(this)
    this.onDocClick = this.onDocClick.bind(this)
    this.onDocKey = this.onDocKey.bind(this)
    doc.addEventListener('pointerdown', this.onPointerDown, true)
    doc.addEventListener('click', this.onDocClick, true)
    doc.addEventListener('keydown', this.onDocKey, true)
    this.schedule()
  }

  dispose(): void {
    cancelAnimationFrame(this.frame)
    this.resize.disconnect()
    this.mutations.disconnect()
    this.rootAttrs.disconnect()
    this.bodyWatch?.disconnect()
    this.listenTo(null)
    this.disposers.forEach((d) => d())
    this.doc.removeEventListener('pointerdown', this.onPointerDown, true)
    this.doc.removeEventListener('click', this.onDocClick, true)
    this.doc.removeEventListener('keydown', this.onDocKey, true)
    for (const button of this.buttons.values()) button.remove()
    this.buttons.clear()
    for (const el of this.doc.querySelectorAll(`${GROUP}[data-sa-fit]`)) el.removeAttribute('data-sa-fit')
    this.style.remove()
  }

  info(): RibbonFitInfo {
    return {
      tab: this.tab,
      available: this.available,
      states: { ...(this.decision?.states ?? {}) },
      steps: this.decision?.steps ?? 0,
      fits: this.decision?.fits ?? true,
      open: this.openState?.key ?? null,
      measurements: this.measurements,
    }
  }

  schedule(): void {
    if (this.frame) return
    this.frame = requestAnimationFrame(() => {
      this.frame = 0
      this.update()
    })
  }

  private setCss(css: string): void {
    if (css === this.css) return
    this.css = css
    this.style.textContent = css
  }

  /** Finds the grid toolbar and watches the ribbon around it (re-found when Univer replaces it). */
  private attach(): HTMLElement | null {
    if (this.toolbar?.isConnected) return this.toolbar
    const toolbar = this.doc.querySelector<HTMLElement>(TOOLBAR)
    this.toolbar = toolbar
    this.resize.disconnect()
    this.mutations.disconnect()
    this.observed = null
    if (!toolbar) {
      // Not drawn yet (or another ribbon style): wait for it.
      if (!this.bodyWatch) {
        this.bodyWatch = new MutationObserver(() => this.schedule())
        this.bodyWatch.observe(this.doc.body, { childList: true, subtree: true })
      }
      return null
    }
    this.bodyWatch?.disconnect()
    this.bodyWatch = null
    this.resize.observe(toolbar)
    // Keys inside the open popover (Escape closes it, arrows move between its buttons), focus
    // leaving it, and commands run from it: one set of listeners on the toolbar.
    this.listenTo(toolbar)
    // The header holds the tabs and the toolbar; watching it sees tab switches and re-created groups.
    this.observed = toolbar.closest('[data-u-comp=headerbar]') ?? toolbar.parentElement ?? toolbar
    this.mutations.observe(this.observed, { childList: true, subtree: true })
    // If the header itself is replaced (ribbon style switched), look again from the body.
    this.bodyWatch = new MutationObserver(() => {
      if (!this.toolbar?.isConnected) this.schedule()
    })
    this.bodyWatch.observe(this.doc.body, { childList: true })
    return toolbar
  }

  private listening: HTMLElement | null = null
  private readonly onToolbarKey = (event: KeyboardEvent) => {
    const key = this.openState?.key
    if (key && this.group(key)?.contains(event.target as Node)) this.onGroupKey(key, event)
  }
  private readonly onToolbarFocusOut = (event: FocusEvent) => {
    const key = this.openState?.key
    if (key && this.group(key)?.contains(event.target as Node)) this.onGroupFocusOut(key, event)
  }
  private readonly onToolbarClick = (event: MouseEvent) => {
    const key = this.openState?.key
    if (key && this.group(key)?.contains(event.target as Node)) this.onGroupClick(key, event)
  }

  private listenTo(toolbar: HTMLElement | null): void {
    if (this.listening === toolbar) return
    if (this.listening) {
      this.listening.removeEventListener('keydown', this.onToolbarKey)
      this.listening.removeEventListener('focusout', this.onToolbarFocusOut)
      this.listening.removeEventListener('click', this.onToolbarClick)
    }
    this.listening = toolbar
    if (toolbar) {
      toolbar.addEventListener('keydown', this.onToolbarKey)
      toolbar.addEventListener('focusout', this.onToolbarFocusOut)
      toolbar.addEventListener('click', this.onToolbarClick)
    }
  }

  private reset(): void {
    this.close(false)
    this.setCss('')
    this.decision = null
    this.tab = null
    this.keys = ''
    for (const button of this.buttons.values()) button.remove()
    this.buttons.clear()
  }

  update(): void {
    const root = this.doc.documentElement
    if (root.dataset.ribbon && root.dataset.ribbon !== 'excel') {
      // Classic and Compact are left alone; switching back is seen on <html data-ribbon>.
      this.bodyWatch?.disconnect()
      this.bodyWatch = null
      this.toolbar = null
      this.resize.disconnect()
      this.mutations.disconnect()
      this.listenTo(null)
      return this.reset()
    }
    const toolbar = this.attach()
    if (!toolbar) return this.reset()
    const style = getComputedStyle(toolbar)
    const available = toolbar.getBoundingClientRect().width - parseFloat(style.paddingLeft) - parseFloat(style.paddingRight) - parseFloat(style.borderLeftWidth) - parseFloat(style.borderRightWidth)
    // Hidden (phone layout, dashboard mode): nothing to fit.
    if (!(available > 0)) return
    const elements = new Map<string, HTMLElement>()
    for (const el of toolbar.querySelectorAll<HTMLElement>(GROUP)) elements.set(el.dataset.groupKey!, el)
    if (!elements.size) return this.reset()

    const specs = groupSpecs()
    const keys = [...elements.keys()]
    const keyList = keys.join('|')
    const tabKey = tabOf(keys[0])
    if (keyList !== this.keys) {
      // Another tab (or groups added/removed): start from the full ribbon.
      this.close(false)
      this.keys = keyList
      this.tab = tabKey
      this.decision = null
    }
    this.available = available
    const bucket = toolbar.style.getPropertyValue('--ribbon-grid-density').trim() || '0'
    this.cache.setEnvironment(`${root.dataset.theme}|${root.dataset.variant}|${this.doc.defaultView?.devicePixelRatio}`)

    // Everything whole and it fits (the usual case on a wide window): nothing to measure.
    if (!this.decision || this.decision.steps === 0) {
      let total = 0
      for (const el of elements.values()) total += el.getBoundingClientRect().width
      if (total <= available - 0.5) {
        this.decision = { states: Object.fromEntries(keys.map((k) => [k, 'full' as FitState])), steps: 0, width: total, fits: true }
        if (this.openState) this.close(false)
        this.setCss('')
        this.decorate(elements, specs)
        return
      }
    }
    // Verify the cache against what is on the page now (a hidden button, a theme with other fonts…).
    if (this.decision) {
      for (const [key, el] of elements) {
        const state = this.decision.states[key] ?? 'full'
        if (!this.cache.verify(key, bucket, state, el.getBoundingClientRect().width)) break
      }
    }
    const missing = new Map([...elements].filter(([key]) => !this.cache.get(key, bucket)))
    if (missing.size) {
      this.measurements++
      const measured = measureGroupWidths(missing, specs, (css) => {
        this.style.textContent = css
      }, this.css)
      for (const [key, widths] of measured) this.cache.set(key, bucket, widths)
    }

    const groups: FitGroup[] = keys.map((key) => ({ key, widths: this.cache.get(key, bucket)! }))
    const order = shrinkOrder(keys, TAB_PRIORITIES[tabKey ?? ''] ?? {})
    // A half pixel spare: Univer adds up its own measurements of the same elements.
    const decision = decideFit(groups, available - 0.5, { order, previousSteps: this.decision?.steps, hysteresis: FIT_HYSTERESIS })
    this.decision = decision

    if (this.openState && decision.states[this.openState.key] !== 'collapsed') this.close(false)
    this.setCss(fitCss(decision.states, specs, this.openState))
    this.decorate(elements, specs)
    if (this.openState) this.position()
  }

  /** Marks the groups with their state (for tests and styling) and puts the collapsed groups' buttons in. */
  private decorate(elements: Map<string, HTMLElement>, specs: Map<string, RibbonGroupSpec>): void {
    const states = this.decision?.states ?? {}
    for (const [key, el] of elements) {
      const state = states[key] ?? 'full'
      if (el.getAttribute('data-sa-fit') !== state) el.setAttribute('data-sa-fit', state)
      const existing = this.buttons.get(key)
      if (state !== 'collapsed') {
        if (existing) {
          existing.remove()
          this.buttons.delete(key)
        }
        continue
      }
      let button = existing
      if (!button) {
        button = this.makeButton(key, el, specs.get(key))
        this.buttons.set(key, button)
      }
      if (button.parentElement !== el || el.firstChild !== button) el.insertBefore(button, el.firstChild)
      const grid = el.querySelector<HTMLElement>(`:scope > ${GRID}`)
      if (grid) {
        const id = `sa-fit-popover-${cssId(key)}`
        if (grid.id !== id) grid.id = id
        if (button.getAttribute('aria-controls') !== id) button.setAttribute('aria-controls', id)
        const open = this.openState?.key === key
        if (open) {
          if (grid.getAttribute('role') !== 'group') grid.setAttribute('role', 'group')
          if (grid.getAttribute('aria-label') !== button.dataset.caption) grid.setAttribute('aria-label', button.dataset.caption ?? '')
        } else if (grid.hasAttribute('role')) {
          grid.removeAttribute('role')
          grid.removeAttribute('aria-label')
        }
      }
      // An icon copied before the group's buttons were drawn: try again.
      if (!button.querySelector('.sa-fit-button__icon svg')) setIcon(button, el, specs.get(key))
    }
    for (const [key, button] of this.buttons) {
      if (!elements.has(key)) {
        button.remove()
        this.buttons.delete(key)
      }
    }
  }

  private makeButton(key: string, el: HTMLElement, spec: RibbonGroupSpec | undefined): HTMLButtonElement {
    const doc = this.doc
    const caption = spec?.caption ?? (getComputedStyle(el).getPropertyValue('--sa-group-caption').trim().replace(/^["']|["']$/g, '') || key.split('.').pop() || key)
    const button = doc.createElement('button')
    button.type = 'button'
    button.className = BUTTON_CLASS
    button.dataset.saFitButton = key
    button.dataset.caption = caption
    button.setAttribute('aria-haspopup', 'true')
    button.setAttribute('aria-expanded', 'false')
    const icon = doc.createElement('span')
    icon.className = 'sa-fit-button__icon'
    icon.setAttribute('aria-hidden', 'true')
    const label = doc.createElement('span')
    label.className = 'sa-fit-button__label'
    label.textContent = caption
    const caret = doc.createElement('span')
    caret.className = 'sa-fit-button__caret'
    caret.setAttribute('aria-hidden', 'true')
    caret.textContent = ' ▾'
    label.appendChild(caret)
    button.append(icon, label)
    setIcon(button, el, spec)
    button.addEventListener('click', (event) => {
      // detail 0: Enter or Space.
      this.toggle(key, event.detail === 0)
    })
    button.addEventListener('keydown', (event) => {
      if (event.key === 'ArrowDown' && !event.altKey && !event.ctrlKey && !event.metaKey) {
        event.preventDefault()
        if (this.openState?.key !== key) this.open(key, true)
        else this.focusables(key)[0]?.focus()
      }
    })
    return button
  }

  // ---------------------------------------------------------------- the popover

  private group(key: string): HTMLElement | null {
    return this.toolbar?.querySelector<HTMLElement>(`${GROUP}[data-group-key="${CSS.escape(key)}"]`) ?? null
  }

  private grid(key: string): HTMLElement | null {
    return this.group(key)?.querySelector<HTMLElement>(`:scope > ${GRID}`) ?? null
  }

  private toggle(key: string, keyboard: boolean): void {
    if (this.openState?.key === key) this.close(true)
    else this.open(key, keyboard)
  }

  open(key: string, focusFirst = false): void {
    if (this.decision?.states[key] !== 'collapsed') return
    if (this.openState) this.close(false)
    this.openState = { key, x: 0, y: 0 }
    this.buttons.get(key)?.setAttribute('aria-expanded', 'true')
    this.position()
    const group = this.group(key)
    if (group) this.decorate(new Map([[key, group]]), groupSpecs())
    if (focusFirst) this.focusables(key)[0]?.focus()
  }

  /** Puts the open popover under its button, inside the window. */
  private position(): void {
    const open = this.openState
    const button = open && this.buttons.get(open.key)
    if (!open || !button?.isConnected) return
    const box = button.getBoundingClientRect()
    open.x = box.left
    open.y = box.bottom + 2
    this.setCss(fitCss(this.decision?.states ?? {}, groupSpecs(), open))
    const grid = this.grid(open.key)
    const width = grid?.getBoundingClientRect().width ?? 0
    const viewport = this.doc.documentElement.clientWidth
    if (open.x + width > viewport - 8) {
      open.x = Math.max(8, viewport - 8 - width)
      this.setCss(fitCss(this.decision?.states ?? {}, groupSpecs(), open))
    }
  }

  close(restoreFocus: boolean): void {
    const open = this.openState
    if (!open) return
    const grid = this.grid(open.key)
    const hadFocus = !!grid && grid.contains(this.doc.activeElement)
    this.openState = null
    const button = this.buttons.get(open.key)
    button?.setAttribute('aria-expanded', 'false')
    if (grid?.hasAttribute('role')) {
      grid.removeAttribute('role')
      grid.removeAttribute('aria-label')
    }
    this.setCss(fitCss(this.decision?.states ?? {}, groupSpecs(), null))
    // Focus left inside the hidden popover would be lost: give it to the group's button.
    if ((restoreFocus || hadFocus) && button?.isConnected) button.focus()
  }

  private focusables(key: string): HTMLElement[] {
    const grid = this.grid(key)
    if (!grid) return []
    return [...grid.querySelectorAll<HTMLElement>('button, [role=button], input, [tabindex]')].filter((el) => {
      if (el.tabIndex < 0 || (el as HTMLButtonElement).disabled || el.getAttribute('aria-disabled') === 'true') return false
      const box = el.getBoundingClientRect()
      return box.width > 0 && box.height > 0
    })
  }

  private onGroupKey(key: string, event: KeyboardEvent): void {
    if (this.openState?.key !== key) return
    const grid = this.grid(key)
    const target = event.target as HTMLElement
    if (event.key === 'Escape') {
      event.preventDefault()
      event.stopPropagation()
      this.close(true)
      return
    }
    if (!grid?.contains(target) || target.closest('input, textarea, [contenteditable=true]')) return
    const step = { ArrowRight: 1, ArrowDown: 1, ArrowLeft: -1, ArrowUp: -1 }[event.key]
    if (step === undefined && event.key !== 'Home' && event.key !== 'End') return
    const items = this.focusables(key)
    if (!items.length) return
    const at = items.findIndex((el) => el === target || el.contains(target))
    let next: number
    if (event.key === 'Home') next = 0
    else if (event.key === 'End') next = items.length - 1
    else next = at < 0 ? 0 : (at + step! + items.length) % items.length
    event.preventDefault()
    event.stopPropagation()
    items[next].focus()
  }

  private onGroupFocusOut(key: string, event: FocusEvent): void {
    if (this.openState?.key !== key) return
    const to = event.relatedTarget as Node | null
    // Focus going nowhere (a click on the page) is handled by pointerdown; into a menu Univer opened from the popover is fine.
    if (!to || this.group(key)?.contains(to) || inPortal(to)) return
    this.close(false)
  }

  private onGroupClick(key: string, event: MouseEvent): void {
    if (this.openState?.key !== key) return
    const grid = this.grid(key)
    const target = event.target as HTMLElement
    if (!grid?.contains(target)) return
    const control = target.closest<HTMLElement>('button, [role=button]')
    if (!control || control.closest('[aria-haspopup]') || control.querySelector('input')) return
    // A command ran: the popover closes, as Excel's does (after the command's own handler).
    setTimeout(() => this.close(false), 0)
  }

  private onPointerDown(event: PointerEvent): void {
    const open = this.openState
    if (!open) return
    const target = event.target as Node
    if (this.group(open.key)?.contains(target) || inPortal(target)) return
    this.close(false)
  }

  /** A choice in a dropdown opened from the popover closes the popover too. */
  private onDocClick(event: MouseEvent): void {
    if (!this.openState) return
    const item = (event.target as Element | null)?.closest?.('[role^=menuitem], [role=option]')
    if (item && !item.hasAttribute('aria-haspopup') && inPortal(item)) setTimeout(() => this.close(false), 0)
  }

  private onDocKey(event: KeyboardEvent): void {
    if (!this.openState || (event.key !== 'Enter' && event.key !== ' ')) return
    const item = (event.target as Element | null)?.closest?.('[role^=menuitem], [role=option]')
    if (item && !item.hasAttribute('aria-haspopup') && inPortal(item)) setTimeout(() => this.close(false), 0)
  }
}

function groupKeys(toolbar: Element): string {
  return [...toolbar.querySelectorAll<HTMLElement>(GROUP)].map((el) => el.dataset.groupKey).join('|')
}

/** Every group in the table (and the run-time groups), by key. */
function groupSpecs(): Map<string, RibbonGroupSpec> {
  return new Map(ribbonTabs().flatMap((tab) => tab.groups.map((g) => [g.key, g] as [string, RibbonGroupSpec])))
}

function tabOf(groupKey: string | undefined): string | null {
  if (!groupKey) return null
  for (const tab of ribbonTabs()) if (tab.groups.some((g) => g.key === groupKey)) return tab.key
  return groupKey.split('.').slice(0, 2).join('.')
}

function cssId(key: string): string {
  return key.replace(/[^a-zA-Z0-9_-]/g, '-')
}

/** Inside a menu, popover or dialog Univer (Radix) draws outside the ribbon. */
function inPortal(node: Node): boolean {
  const el = node instanceof Element ? node : node.parentElement
  return !!el?.closest('[data-radix-popper-content-wrapper], [role=menu], [role=listbox], [role=dialog]')
}

/** The group's icon: its first large button's (as in Excel), else its first button's. */
function setIcon(button: HTMLButtonElement, group: HTMLElement, spec: RibbonGroupSpec | undefined): void {
  const holder = button.querySelector('.sa-fit-button__icon')
  if (!holder) return
  // A group the icon kit draws has a 32 px icon of its own.
  const kit = spec?.icon ? iconDom(spec.icon, 32, button.ownerDocument) : null
  if (kit) {
    holder.replaceChildren(kit)
    return
  }
  const cells = spec ? (spec.rows ? spec.rows.flat() : (spec.columns ?? []).flatMap((c) => (Array.isArray(c) ? c : [c]))) : []
  const ids = [...cells.filter((c) => c.size === 'L'), ...cells].map((c) => c.id)
  let svg: SVGElement | null = null
  for (const id of ids) {
    svg = group.querySelector<SVGElement>(`[data-u-command="${CSS.escape(id)}"] svg:not(.univerjs-icon-more-down-icon)`)
    if (svg) break
  }
  svg ??= group.querySelector<SVGElement>(`${GRID} svg:not(.univerjs-icon-more-down-icon)`)
  if (!svg) return
  const copy = svg.cloneNode(true) as SVGElement
  copy.removeAttribute('style')
  copy.setAttribute('aria-hidden', 'true')
  copy.setAttribute('focusable', 'false')
  holder.replaceChildren(copy)
}

/** Starts fitting the Excel ribbon's groups to its width; returns the stop function. */
export function installRibbonFit(doc: Document | undefined = typeof document === 'undefined' ? undefined : document): () => void {
  // VITE_RIBBON_FIT=off leaves the overflow to Univer's More menu, as before.
  if (!doc || import.meta.env?.VITE_RIBBON_FIT === 'off' || typeof ResizeObserver === 'undefined' || typeof MutationObserver === 'undefined') return () => {}
  current?.dispose()
  const controller = new RibbonFitController(doc)
  current = controller
  if (import.meta.env?.DEV) (doc.defaultView as unknown as { __ribbonFit?: unknown }).__ribbonFit = { info: ribbonFitInfo, open: (key: string) => controller.open(key, true), close: () => controller.close(true), states: FIT_STATES }
  return () => {
    controller.dispose()
    if (current === controller) current = null
  }
}
